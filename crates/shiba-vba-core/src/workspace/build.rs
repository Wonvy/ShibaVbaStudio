use crate::error::{Result, ShibaError};
use crate::model::{BuildReport, ComponentKind, ProjectManifest, UserFormLayout};
use crate::ooxml;
use crate::ovba::charset::{lossy_chars, lossy_warning, make_code_page_safe};
use crate::ovba::codec::{compile_vba_project_bin, CompileComponentInput};
use crate::ribbon;
use crate::widgets;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::time::Instant;
use walkdir::WalkDir;

/// Compiles a modular Git workspace directory (`shiba.project.json` + `src/` + `ribbon/`)
/// into `.pptm` and/or `.ppam` packages completely offline without Office COM!
/// Identical output on Windows, macOS, and Linux CI.
pub fn build_workspace(workspace_dir: &Path, target_filter: Option<&str>) -> Result<BuildReport> {
    let start = Instant::now();
    let manifest_path = workspace_dir.join("shiba.project.json");
    if !manifest_path.exists() {
        return Err(ShibaError::NotFound(format!(
            "Missing shiba.project.json in {}",
            workspace_dir.display()
        )));
    }
    let manifest: ProjectManifest = serde_json::from_str(&std::fs::read_to_string(&manifest_path)?)?;

    let mut components: Vec<CompileComponentInput> = Vec::new();
    let mut seen_names: HashSet<String> = HashSet::new();
    let mut warnings: Vec<String> = Vec::new();

    // Report characters the target code page cannot hold instead of silently altering them
    let warn_lossy = |name: &str, code: &str, warnings: &mut Vec<String>| {
        let (_, lossy) = make_code_page_safe(&code.replace("\r\n", "\n"), manifest.target_code_page);
        warnings.extend(lossy_warning(name, manifest.target_code_page, &lossy));
    };

    // Track required Shiba cross-platform runtime features across all forms & code
    let mut need_ui = false;
    let mut need_compat = manifest.shiba_runtime.mac_compat;
    let mut need_slider = false;
    let mut need_listview = false;
    let mut need_progressbar = false;
    let mut need_switch = false;

    // 1. Collect Standard Modules from `src/modules/**` (supports both `mod.bas` and partial-module directories `mod/*.part.bas`)
    let modules_root = workspace_dir.join("src").join("modules");
    if modules_root.exists() {
        let mut partial_groups: BTreeMap<String, Vec<(String, PathBuf)>> = BTreeMap::new();
        let mut standalone_files: Vec<PathBuf> = Vec::new();

        for entry in WalkDir::new(&modules_root).into_iter().filter_map(|e| e.ok()) {
            if !entry.file_type().is_file() {
                continue;
            }
            let p = entry.path();
            let fname = p.file_name().and_then(|s| s.to_str()).unwrap_or("");
            if fname.ends_with(".part.bas") {
                if let Some(parent_name) = p.parent().and_then(|d| d.file_name()).and_then(|s| s.to_str()) {
                    partial_groups
                        .entry(parent_name.to_string())
                        .or_default()
                        .push((fname.to_string(), p.to_path_buf()));
                }
            } else if fname.ends_with(".bas") {
                standalone_files.push(p.to_path_buf());
            }
        }

        standalone_files.sort();
        for p in standalone_files {
            let name = p
                .file_stem()
                .and_then(|s| s.to_str())
                .unwrap_or("Module1")
                .to_string();
            let code = std::fs::read_to_string(&p)?;
            warn_lossy(&format!("{}.bas", name), &code, &mut warnings);
            if code.contains("Shiba_") {
                need_compat = true;
            }
            if code.contains("ShibaUI_") {
                need_ui = true;
            }
            seen_names.insert(name.to_ascii_lowercase());
            components.push(CompileComponentInput {
                name,
                kind: ComponentKind::Module,
                code,
                attribute_header: None,
                form_layout: None,
                form_assets: HashMap::new(),
            });
        }

        // Merge partial modules deterministically
        for (mod_name, mut parts) in partial_groups {
            parts.sort_by(|a, b| a.0.cmp(&b.0));
            let mut merged = String::new();
            for (idx, (part_file, p)) in parts.iter().enumerate() {
                let txt = std::fs::read_to_string(p)?;
                if idx > 0 {
                    // Strip duplicate Option Explicit in subsequent parts
                    let cleaned: String = txt
                        .lines()
                        .filter(|l| !l.trim().eq_ignore_ascii_case("Option Explicit"))
                        .collect::<Vec<_>>()
                        .join("\n");
                    merged.push_str(&format!("\n' ---- [part: {}] ----\n{}\n", part_file, cleaned));
                } else {
                    merged.push_str(&format!("' ---- [part: {}] ----\n{}\n", part_file, txt));
                }
            }
            warn_lossy(&format!("{}（*.part.bas 合并后）", mod_name), &merged, &mut warnings);
            seen_names.insert(mod_name.to_ascii_lowercase());
            components.push(CompileComponentInput {
                name: mod_name,
                kind: ComponentKind::Module,
                code: merged,
                attribute_header: None,
                form_layout: None,
                form_assets: HashMap::new(),
            });
        }
    }

    // 2. Collect Class Modules from `src/classes/**`
    let classes_root = workspace_dir.join("src").join("classes");
    if classes_root.exists() {
        let mut cls_files: Vec<PathBuf> = WalkDir::new(&classes_root)
            .into_iter()
            .filter_map(|e| e.ok())
            .filter(|e| e.file_type().is_file() && e.path().extension().and_then(|s| s.to_str()) == Some("cls"))
            .map(|e| e.path().to_path_buf())
            .collect();
        cls_files.sort();

        for p in cls_files {
            let name = p
                .file_stem()
                .and_then(|s| s.to_str())
                .unwrap_or("Class1")
                .to_string();
            let code = std::fs::read_to_string(&p)?;
            warn_lossy(&format!("{}.cls", name), &code, &mut warnings);
            seen_names.insert(name.to_ascii_lowercase());
            components.push(CompileComponentInput {
                name,
                kind: ComponentKind::Class,
                code,
                attribute_header: None,
                form_layout: None,
                form_assets: HashMap::new(),
            });
        }
    }

    // 3. Collect UserForms from `src/forms/<FormName>/`
    let forms_root = workspace_dir.join("src").join("forms");
    if forms_root.exists() {
        let mut form_dirs: Vec<PathBuf> = std::fs::read_dir(&forms_root)?
            .filter_map(|e| e.ok())
            .map(|e| e.path())
            .filter(|p| p.is_dir())
            .collect();
        form_dirs.sort();

        for fdir in form_dirs {
            let form_name = fdir
                .file_name()
                .and_then(|s| s.to_str())
                .unwrap_or("UserForm1")
                .to_string();
            let json_path = fdir.join(format!("{}.form.json", form_name));
            let vba_path = fdir.join(format!("{}.vba", form_name));

            let mut layout: UserFormLayout = if json_path.exists() {
                serde_json::from_str(&std::fs::read_to_string(&json_path)?)?
            } else {
                UserFormLayout {
                    name: form_name.clone(),
                    caption: form_name.clone(),
                    width: 320.0,
                    height: 240.0,
                    back_color: "#F0F0F0".into(),
                    fore_color: "#000000".into(),
                    font_name: "Microsoft YaHei UI".into(),
                    font_size: 9.0,
                    source: "source".into(),
                    warning: String::new(),
                    controls: Vec::new(),
                }
            };
            layout.name = form_name.clone();

            // Check for unmigrated ActiveX controls
            let ax = widgets::scan_activex_in_form(&layout);
            if !ax.is_empty() {
                warnings.push(format!(
                    "窗体 {} 仍包含 {} 个未迁移的 Windows ActiveX 控件（建议执行「ActiveX 一键重绘迁移」）",
                    form_name,
                    ax.len()
                ));
            }

            let raw_code = if vba_path.exists() {
                std::fs::read_to_string(&vba_path)?
            } else {
                "Option Explicit\n".into()
            };

            // Analyze Shiba self-drawn widgets & weave WithEvents / UserForm_Initialize bindings automatically!
            let usage = widgets::analyze_form_widgets(&layout, &manifest.shiba_runtime);
            need_ui |= usage.need_ui;
            need_slider |= usage.need_slider;
            need_listview |= usage.need_listview;
            need_progressbar |= usage.need_progressbar;
            need_switch |= usage.need_switch;

            // The VBFrame stream has no escape syntax, so an unmappable caption character is lost
            warn_lossy(&format!("{}.vba", form_name), &raw_code, &mut warnings);
            warnings.extend(lossy_warning(
                &format!("{} 窗体标题", form_name),
                manifest.target_code_page,
                &lossy_chars(&layout.caption, manifest.target_code_page),
            ));

            let woven_code = widgets::weave_form_widget_bindings(&raw_code, &usage);

            // Load image assets from `<FormDir>/assets/`
            let mut assets = HashMap::new();
            let assets_dir = fdir.join("assets");
            if assets_dir.exists() {
                for entry in std::fs::read_dir(&assets_dir)?.filter_map(|e| e.ok()) {
                    if entry.path().is_file() {
                        if let Some(fname) = entry.file_name().to_str() {
                            if let Ok(bytes) = std::fs::read(entry.path()) {
                                assets.insert(fname.to_string(), bytes);
                            }
                        }
                    }
                }
            }

            seen_names.insert(form_name.to_ascii_lowercase());
            components.push(CompileComponentInput {
                name: form_name,
                kind: ComponentKind::Form,
                code: woven_code,
                attribute_header: None,
                form_layout: Some(layout),
                form_assets: assets,
            });
        }
    }

    // 4. Tree-Shake & Inject missing Shiba pure-MSForms runtime modules/classes!
    let mut injected_runtime_components = Vec::new();
    let runtime_bundle = widgets::runtime::select_required_runtime_assets(
        need_ui,
        need_compat,
        need_slider,
        need_listview,
        need_progressbar,
        need_switch,
        &manifest.shiba_runtime.theme,
    );
    for (rname, rkind, rsrc) in runtime_bundle {
        if !seen_names.contains(&rname.to_ascii_lowercase()) {
            let (_, body) = crate::ovba::codec::split_attribute_header(&rsrc);
            components.push(CompileComponentInput {
                name: rname.clone(),
                kind: rkind,
                code: body,
                attribute_header: None,
                form_layout: None,
                form_assets: HashMap::new(),
            });
            seen_names.insert(rname.to_ascii_lowercase());
            injected_runtime_components.push(rname);
        }
    }

    let module_count = components.iter().filter(|c| c.kind == ComponentKind::Module).count();
    let class_count = components.iter().filter(|c| c.kind == ComponentKind::Class).count();
    let form_count = components.iter().filter(|c| c.kind == ComponentKind::Form).count();

    // 5. Compile pure binary `vbaProject.bin` (MS-CFB + MS-OVBA + MS-OFORMS)
    let vba_bytes = compile_vba_project_bin(
        &manifest.vba_project_name,
        manifest.host,
        manifest.target_code_page,
        &manifest.references,
        None,
        &components,
    )?;

    // 6. Prepare customUI XML
    let custom_ui_xml: Option<String> = if let Some(ref rc) = manifest.ribbon {
        let p = workspace_dir.join(&rc.xml);
        if p.exists() {
            Some(std::fs::read_to_string(p)?)
        } else {
            warnings.push(format!("未找到 Ribbon XML 文件: {}", rc.xml));
            None
        }
    } else {
        None
    };

    let host_template_path = manifest
        .host_template
        .as_ref()
        .map(|rel| workspace_dir.join(rel))
        .filter(|p| p.exists());

    // 7. Build each configured target into `dist/`
    let out_dir = workspace_dir.join(&manifest.build.out_dir);
    std::fs::create_dir_all(&out_dir)?;

    let mut outputs = Vec::new();
    let mut rendered_icons = 0usize;

    for target in &manifest.build.targets {
        if let Some(flt) = target_filter {
            if !target.id.eq_ignore_ascii_case(flt) {
                continue;
            }
        }

        let mut ribbon_images: BTreeMap<String, Vec<u8>> = BTreeMap::new();
        if let Some(ref rc) = manifest.ribbon {
            if let Some(ref svg_rel) = rc.icons_svg {
                let svg_path = workspace_dir.join(svg_rel);
                let map_path = rc.icon_map.as_ref().map(|m| workspace_dir.join(m));
                if svg_path.exists() {
                    let imgs = ribbon::render_ribbon_icons_from_svg(
                        &svg_path,
                        map_path.as_deref(),
                        &target.icon_theme,
                        target.line_color.as_deref(),
                        target.accent_color.as_deref(),
                    )?;
                    rendered_icons = rendered_icons.max(imgs.len());
                    ribbon_images.extend(imgs);
                }
            }
            if ribbon_images.is_empty() {
                if let Some(ref img_rel) = rc.images_dir {
                    let img_dir = workspace_dir.join(img_rel);
                    if img_dir.exists() {
                        for entry in std::fs::read_dir(&img_dir)?.filter_map(|e| e.ok()) {
                            if entry.path().is_file() {
                                if let Some(fname) = entry.file_name().to_str() {
                                    if let Ok(bytes) = std::fs::read(entry.path()) {
                                        ribbon_images.insert(fname.to_string(), bytes);
                                    }
                                }
                            }
                        }
                        rendered_icons = rendered_icons.max(ribbon_images.len());
                    }
                }
            }
        }

        let is_addin = target.format.eq_ignore_ascii_case("ppam")
            || target.format.eq_ignore_ascii_case("xlam");
        let out_file = out_dir.join(&target.file_name);

        ooxml::write_compiled_package(
            &out_file,
            manifest.host,
            is_addin,
            &vba_bytes,
            custom_ui_xml.as_deref(),
            &ribbon_images,
            host_template_path.as_deref(),
        )?;
        outputs.push(out_file.to_string_lossy().to_string());
    }

    Ok(BuildReport {
        success: true,
        duration_ms: start.elapsed().as_millis(),
        outputs,
        module_count,
        class_count,
        form_count,
        injected_runtime_components,
        rendered_icons,
        warnings,
    })
}
