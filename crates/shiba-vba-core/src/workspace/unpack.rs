use crate::error::{Result, ShibaError};
use crate::model::{
    BuildConfig, BuildTarget, ComponentKind, FormControl, ProjectManifest, RibbonConfig,
    ShibaRuntimeConfig, UnpackReport,
};
use crate::ooxml;
use crate::ovba;
use crate::widgets;
use base64::Engine;
use std::path::Path;

#[derive(Debug, Clone, Default)]
pub struct UnpackOptions {
    /// If true, automatically replaces detected ActiveX controls (Slider/ListView/ProgressBar)
    /// with Shiba cross-platform self-drawn widgets during unpack.
    pub auto_migrate_activex: bool,
    /// If true, extracts embedded customUI/images/*.png into `ribbon/images/`.
    pub extract_ribbon_images: bool,
}

/// Unpacks an existing `.pptm` / `.ppam` / `.xlsm` / `.xlam` / `.docm` binary package into a clean,
/// Git-friendly modular UTF-8 source repository!
pub fn unpack_package_to_workspace(
    package_path: &Path,
    output_dir: &Path,
    opts: &UnpackOptions,
) -> Result<UnpackReport> {
    let inspection = ooxml::inspect_package(package_path)?;
    let vba_bytes = inspection
        .vba_project_bytes
        .as_deref()
        .ok_or_else(|| ShibaError::InvalidFormat("Package contains no vbaProject.bin".into()))?;

    let project = ovba::codec::read_vba_project(
        vba_bytes,
        inspection.host,
        inspection.has_custom_ui,
        inspection.has_digital_signature,
    )?;

    if project.is_password_protected {
        return Err(ShibaError::PasswordProtected(
            "该 VBA 工程设置了密码保护，请先解锁后再解包。".into(),
        ));
    }

    std::fs::create_dir_all(output_dir)?;
    let modules_dir = output_dir.join("src").join("modules");
    let classes_dir = output_dir.join("src").join("classes");
    let forms_dir = output_dir.join("src").join("forms");
    std::fs::create_dir_all(&modules_dir)?;
    std::fs::create_dir_all(&classes_dir)?;
    std::fs::create_dir_all(&forms_dir)?;

    let mut modules_written = 0usize;
    let mut classes_written = 0usize;
    let mut forms_written = 0usize;
    let mut activex_detected = Vec::new();
    let mut activex_migrated = 0usize;

    // Detect if project already embeds Shiba runtime modules/classes (if so we still unpack them cleanly)
    for comp in &project.components {
        let safe_name = sanitize_filename(&comp.name);
        match comp.kind {
            ComponentKind::Module => {
                // Smart folder grouping by naming prefix (e.g. rbn_* -> ribbon/, mod_Shiba* -> shiba/)
                let subdir = categorize_module_folder(&comp.name);
                let target_dir = if let Some(sub) = subdir {
                    let d = modules_dir.join(sub);
                    std::fs::create_dir_all(&d)?;
                    d
                } else {
                    modules_dir.clone()
                };
                let content = normalize_lf(&comp.code);
                std::fs::write(target_dir.join(format!("{}.bas", safe_name)), content)?;
                modules_written += 1;
            }
            ComponentKind::Class | ComponentKind::Document => {
                let subdir = categorize_class_folder(&comp.name);
                let target_dir = if let Some(sub) = subdir {
                    let d = classes_dir.join(sub);
                    std::fs::create_dir_all(&d)?;
                    d
                } else {
                    classes_dir.clone()
                };
                let content = normalize_lf(&comp.code);
                std::fs::write(target_dir.join(format!("{}.cls", safe_name)), content)?;
                classes_written += 1;
            }
            ComponentKind::Form => {
                let form_dir = forms_dir.join(&safe_name);
                std::fs::create_dir_all(&form_dir)?;

                // Write clean UTF-8 VBA code-behind
                let code_content = normalize_lf(&comp.code);
                std::fs::write(form_dir.join(format!("{}.vba", safe_name)), code_content)?;

                // Write declarative Git-friendly .form.json (extracting any inline base64 pictures to assets/)
                if let Some(mut layout) = comp.form_layout.clone() {
                    let found = widgets::scan_activex_in_form(&layout);
                    activex_detected.extend(found);

                    if opts.auto_migrate_activex {
                        activex_migrated += widgets::migrate_activex_in_form(&mut layout);
                    }

                    extract_form_picture_assets(&mut layout.controls, &form_dir)?;
                    layout.source = "source".into();
                    let json = serde_json::to_string_pretty(&layout)?;
                    std::fs::write(form_dir.join(format!("{}.form.json", safe_name)), json + "\n")?;
                }
                forms_written += 1;
            }
        }
    }

    // Extract customUI XML and optional images
    let mut ribbon_cfg = None;
    let mut ribbon_extracted = false;
    let mut images_extracted = 0usize;

    if let Some(ref xml) = inspection.custom_ui_xml {
        let ribbon_dir = output_dir.join("ribbon");
        std::fs::create_dir_all(&ribbon_dir)?;
        std::fs::write(ribbon_dir.join("customUI14.xml"), normalize_lf(xml))?;
        ribbon_extracted = true;

        let mut images_rel = None;
        if opts.extract_ribbon_images && !inspection.custom_ui_images.is_empty() {
            let img_dir = ribbon_dir.join("images");
            std::fs::create_dir_all(&img_dir)?;
            for (fname, bytes) in &inspection.custom_ui_images {
                std::fs::write(img_dir.join(fname), bytes)?;
                images_extracted += 1;
            }
            images_rel = Some("ribbon/images".into());
        }

        ribbon_cfg = Some(RibbonConfig {
            xml: "ribbon/customUI14.xml".into(),
            icons_svg: None,
            icon_map: None,
            images_dir: images_rel,
            small_icon_stroke_compensation: 1.35,
        });
    }

    // Filter out Windows-only references from manifest
    let mut clean_refs: Vec<String> = project
        .references
        .iter()
        .filter(|r| !r.is_windows_only && !r.name.is_empty())
        .map(|r| r.name.clone())
        .collect();
    if clean_refs.is_empty() {
        clean_refs = vec![
            "stdole".into(),
            "Office".into(),
            "MSForms".into(),
            "PowerPoint".into(),
        ];
    }

    let stem = package_path
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("ShibaPlugin")
        .to_string();

    let manifest = ProjectManifest {
        schema_version: 1,
        name: stem.clone(),
        version: "1.0.0".into(),
        host: inspection.host,
        vba_project_name: project.project_name.clone(),
        target_code_page: project.code_page,
        references: clean_refs,
        shiba_runtime: ShibaRuntimeConfig {
            theme: "light".into(),
            flat_ui: true,
            mac_compat: true,
            tree_shake: true,
            convert_command_buttons: false,
            before_attach: None,
        },
        ribbon: ribbon_cfg,
        host_template: None,
        build: BuildConfig {
            out_dir: "dist".into(),
            targets: vec![
                BuildTarget {
                    id: "dev".into(),
                    format: "pptm".into(),
                    file_name: format!("{}_dev.pptm", stem),
                    icon_theme: "neutral".into(),
                    line_color: None,
                    accent_color: None,
                },
                BuildTarget {
                    id: "addin".into(),
                    format: "ppam".into(),
                    file_name: format!("{}_WinMac.ppam", stem),
                    icon_theme: "neutral".into(),
                    line_color: None,
                    accent_color: None,
                },
            ],
        },
    };

    let manifest_json = serde_json::to_string_pretty(&manifest)?;
    std::fs::write(output_dir.join("shiba.project.json"), manifest_json + "\n")?;

    // Write Git-friendly .gitignore so compiled .pptm/.ppam NEVER bloat Git history
    let gitignore = "# Compiled Office macro packages (build artifacts — do not commit!)\ndist/\n.shiba-cache/\n*.pptm\n*.ppam\n*.xlsm\n*.xlam\n*.docm\n.DS_Store\nThumbs.db\n";
    let gi_path = output_dir.join(".gitignore");
    if !gi_path.exists() {
        std::fs::write(gi_path, gitignore)?;
    }

    Ok(UnpackReport {
        output_dir: output_dir.to_string_lossy().to_string(),
        modules_written,
        classes_written,
        forms_written,
        activex_detected,
        activex_migrated,
        ribbon_extracted,
        images_extracted,
    })
}

fn extract_form_picture_assets(controls: &mut [FormControl], form_dir: &Path) -> Result<()> {
    for c in controls.iter_mut() {
        if !c.picture_data_url.is_empty() {
            if let Some((meta, b64)) = c.picture_data_url.split_once(',') {
                if let Ok(bytes) = base64::engine::general_purpose::STANDARD.decode(b64) {
                    let ext = if meta.contains("image/png") {
                        "png"
                    } else if meta.contains("image/jpeg") {
                        "jpg"
                    } else if meta.contains("image/gif") {
                        "gif"
                    } else {
                        "bmp"
                    };
                    let assets_dir = form_dir.join("assets");
                    std::fs::create_dir_all(&assets_dir)?;
                    let asset_name = format!("{}.{}", sanitize_filename(&c.name), ext);
                    std::fs::write(assets_dir.join(&asset_name), bytes)?;
                    c.picture_asset = asset_name;
                    c.picture_data_url.clear();
                }
            }
        }
        extract_form_picture_assets(&mut c.children, form_dir)?;
    }
    Ok(())
}

fn categorize_module_folder(name: &str) -> Option<&'static str> {
    let lower = name.to_ascii_lowercase();
    if lower.starts_with("rbn") || lower.contains("ribbon") {
        Some("ribbon")
    } else if lower.starts_with("mod_shiba") {
        Some("shiba")
    } else if lower.starts_with("app_") || lower.starts_with("global") {
        Some("core")
    } else {
        None
    }
}

fn categorize_class_folder(name: &str) -> Option<&'static str> {
    let lower = name.to_ascii_lowercase();
    if lower.starts_with("cls_shiba") {
        Some("shiba")
    } else {
        None
    }
}

pub fn sanitize_filename(name: &str) -> String {
    name.chars()
        .map(|c| match c {
            '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*' => '_',
            _ => c,
        })
        .collect()
}

pub fn normalize_lf(s: &str) -> String {
    let mut out = s.replace("\r\n", "\n").replace('\r', "\n");
    if !out.ends_with('\n') {
        out.push('\n');
    }
    out
}
