use crate::error::{Result, ShibaError};
use crate::linter;
use crate::model::{
    ActiveXFinding, ComponentKind, DiagnosticItem, HostApp, ProjectManifest, UserFormLayout,
    VbaComponent,
};
use crate::ooxml;
use crate::ovba;
use crate::widgets;
use crate::workspace::unpack::{normalize_lf, sanitize_filename};
use serde::{Deserialize, Serialize};
use std::path::{Path, PathBuf};
use walkdir::WalkDir;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkspaceState {
    pub root_dir: String,
    pub manifest: ProjectManifest,
    pub components: Vec<VbaComponent>,
    pub custom_ui_xml: Option<String>,
    pub activex_findings: Vec<ActiveXFinding>,
    pub diagnostics: Vec<DiagnosticItem>,
}

/// Initializes a brand-new, Git-ready modular VBA project with a sample UserForm + ShibaSlider + Module.
pub fn init_new_workspace(dir: &Path, project_name: &str, host: HostApp) -> Result<WorkspaceState> {
    std::fs::create_dir_all(dir.join("src").join("modules"))?;
    std::fs::create_dir_all(dir.join("src").join("classes"))?;
    std::fs::create_dir_all(dir.join("src").join("forms").join("frm_Demo"))?;
    std::fs::create_dir_all(dir.join("ribbon"))?;

    let manifest = ProjectManifest {
        schema_version: 1,
        name: project_name.to_string(),
        version: "1.0.0".into(),
        host,
        vba_project_name: "VBAProject".into(),
        target_code_page: 936,
        references: vec![
            "stdole".into(),
            "Office".into(),
            "MSForms".into(),
            match host {
                HostApp::PowerPoint => "PowerPoint".into(),
                HostApp::Excel => "Excel".into(),
                HostApp::Word => "Word".into(),
            },
        ],
        shiba_runtime: Default::default(),
        ribbon: Some(crate::model::RibbonConfig {
            xml: "ribbon/customUI14.xml".into(),
            icons_svg: None,
            icon_map: None,
            images_dir: None,
            small_icon_stroke_compensation: 1.35,
        }),
        host_template: None,
        build: Default::default(),
    };
    std::fs::write(
        dir.join("shiba.project.json"),
        serde_json::to_string_pretty(&manifest)? + "\n",
    )?;

    std::fs::write(
        dir.join(".gitignore"),
        "dist/\n.shiba-cache/\n*.pptm\n*.ppam\n*.xlsm\n*.xlam\n*.docm\n.DS_Store\nThumbs.db\n",
    )?;

    let sample_mod = r#"Option Explicit

Public Sub ShowDemoDialog()
    frm_Demo.Show vbModeless
End Sub

Public Sub OnRibbonOpenDemo(ByVal control As IRibbonControl)
    ShowDemoDialog
End Sub
"#;
    std::fs::write(dir.join("src").join("modules").join("mod_Main.bas"), sample_mod)?;

    let sample_form_vba = r#"Option Explicit

Private Sub sdrOpacity_Scroll()
    lblOpacityVal.Caption = CStr(sdrOpacity.Value) & "%"
End Sub

Private Sub btnApply_Click()
    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        Dim shp As Shape
        For Each shp In ActiveWindow.Selection.ShapeRange
            shp.Fill.Transparency = 1 - (sdrOpacity.Value / 100#)
        Next shp
    Else
        MsgBox "请先选中至少一个图形（透明度：" & sdrOpacity.Value & "%）", vbInformation, "ShibaVBA"
    End If
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
"#;
    std::fs::write(
        dir.join("src").join("forms").join("frm_Demo").join("frm_Demo.vba"),
        sample_form_vba,
    )?;

    let mut slider_props = std::collections::BTreeMap::new();
    slider_props.insert("min".into(), serde_json::json!(0));
    slider_props.insert("max".into(), serde_json::json!(100));
    slider_props.insert("value".into(), serde_json::json!(80));
    slider_props.insert("smallChange".into(), serde_json::json!(5));
    slider_props.insert("largeChange".into(), serde_json::json!(20));

    let mut sw_props = std::collections::BTreeMap::new();
    sw_props.insert("value".into(), serde_json::json!(true));

    let mut primary_btn_props = std::collections::BTreeMap::new();
    primary_btn_props.insert("role".into(), serde_json::json!("primary"));

    let demo_layout = UserFormLayout {
        name: "frm_Demo".into(),
        caption: "ShibaVBA 跨平台窗体示例 (Win & Mac)".into(),
        width: 380.0,
        height: 230.0,
        back_color: "#F4F4F6".into(),
        fore_color: "#27272A".into(),
        font_name: "Microsoft YaHei UI".into(),
        font_size: 9.0,
        source: "source".into(),
        warning: String::new(),
        controls: vec![
            make_ctrl("lblTitle", "Label", 18.0, 16.0, 220.0, 20.0, "图形不透明度（纯 MSForms 自绘滑块）：", Default::default()),
            make_ctrl("lblOpacityVal", "Label", 300.0, 16.0, 56.0, 20.0, "80%", Default::default()),
            make_ctrl("sdrOpacity", "ShibaSlider", 18.0, 44.0, 340.0, 24.0, "", slider_props),
            make_ctrl("swApplyShadow", "ShibaSwitch", 18.0, 84.0, 200.0, 22.0, "同步应用阴影效果", sw_props),
            make_ctrl("btnApply", "ShibaFlatButton", 176.0, 174.0, 88.0, 32.0, "应用效果", primary_btn_props),
            make_ctrl("btnClose", "ShibaFlatButton", 274.0, 174.0, 84.0, 32.0, "关闭", Default::default()),
        ],
    };
    std::fs::write(
        dir.join("src").join("forms").join("frm_Demo").join("frm_Demo.form.json"),
        serde_json::to_string_pretty(&demo_layout)? + "\n",
    )?;

    let custom_ui = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabShibaDemo" label="ShibaVBA">
        <group id="grpMain" label="跨平台工具">
          <button id="btnOpenDemo" label="打开示例窗体" size="large" imageMso="HappyFace" onAction="OnRibbonOpenDemo"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"#;
    std::fs::write(dir.join("ribbon").join("customUI14.xml"), custom_ui)?;

    load_workspace(dir)
}

fn make_ctrl(
    name: &str,
    ctrl_type: &str,
    left: f64,
    top: f64,
    width: f64,
    height: f64,
    caption: &str,
    widget_props: std::collections::BTreeMap<String, serde_json::Value>,
) -> crate::model::FormControl {
    crate::model::FormControl {
        name: name.into(),
        control_type: ctrl_type.into(),
        id: 0,
        left,
        top,
        width,
        height,
        caption: caption.into(),
        value: String::new(),
        back_color: String::new(),
        fore_color: String::new(),
        border_color: String::new(),
        back_style: if ctrl_type == "Label" { 0 } else { 1 },
        border_style: 0,
        special_effect: 0,
        text_align: if ctrl_type == "ShibaFlatButton" { "center".into() } else { "left".into() },
        multi_line: false,
        word_wrap: true,
        password_char: String::new(),
        enabled: true,
        visible: true,
        tab_index: 0,
        tag: String::new(),
        control_tip_text: String::new(),
        group_name: String::new(),
        orientation: -1,
        font_name: String::new(),
        font_size: 0.0,
        font_bold: false,
        font_italic: false,
        font_underline: false,
        picture_data_url: String::new(),
        picture_asset: String::new(),
        tab_captions: Vec::new(),
        active_tab_index: 0,
        widget_props,
        activex_info: None,
        children: Vec::new(),
    }
}

/// Loads a modular Git workspace directory into structured IDE state + runs ActiveX & Mac Compat diagnostics.
pub fn load_workspace(workspace_dir: &Path) -> Result<WorkspaceState> {
    let manifest_path = workspace_dir.join("shiba.project.json");
    if !manifest_path.exists() {
        return Err(ShibaError::NotFound(format!(
            "目录中未找到 shiba.project.json: {}",
            workspace_dir.display()
        )));
    }
    let manifest: ProjectManifest = serde_json::from_str(&std::fs::read_to_string(&manifest_path)?)?;

    let mut components = Vec::new();
    let mut activex_findings = Vec::new();
    let mut diagnostics = Vec::new();

    // 1. Modules
    let modules_root = workspace_dir.join("src").join("modules");
    if modules_root.exists() {
        let mut files: Vec<PathBuf> = WalkDir::new(&modules_root)
            .into_iter()
            .filter_map(|e| e.ok())
            .filter(|e| e.file_type().is_file() && e.path().extension().and_then(|s| s.to_str()) == Some("bas"))
            .map(|e| e.path().to_path_buf())
            .collect();
        files.sort();
        for p in files {
            let rel = path_rel(workspace_dir, &p);
            let name = p.file_stem().and_then(|s| s.to_str()).unwrap_or("Module").to_string();
            let code = std::fs::read_to_string(&p)?;
            diagnostics.extend(linter::lint_vba_code(&name, &rel, &code));
            let subs = ovba::codec::extract_sub_names(&code);
            components.push(VbaComponent {
                stream_name: name.clone(),
                name,
                kind: ComponentKind::Module,
                attribute_header: String::new(),
                code,
                subs,
                relative_path: Some(rel),
                form_layout: None,
            });
        }
    }

    // 2. Classes
    let classes_root = workspace_dir.join("src").join("classes");
    if classes_root.exists() {
        let mut files: Vec<PathBuf> = WalkDir::new(&classes_root)
            .into_iter()
            .filter_map(|e| e.ok())
            .filter(|e| e.file_type().is_file() && e.path().extension().and_then(|s| s.to_str()) == Some("cls"))
            .map(|e| e.path().to_path_buf())
            .collect();
        files.sort();
        for p in files {
            let rel = path_rel(workspace_dir, &p);
            let name = p.file_stem().and_then(|s| s.to_str()).unwrap_or("Class").to_string();
            let code = std::fs::read_to_string(&p)?;
            diagnostics.extend(linter::lint_vba_code(&name, &rel, &code));
            components.push(VbaComponent {
                stream_name: name.clone(),
                name,
                kind: ComponentKind::Class,
                attribute_header: String::new(),
                code,
                subs: Vec::new(),
                relative_path: Some(rel),
                form_layout: None,
            });
        }
    }

    // 3. Forms
    let forms_root = workspace_dir.join("src").join("forms");
    if forms_root.exists() {
        let mut dirs: Vec<PathBuf> = std::fs::read_dir(&forms_root)?
            .filter_map(|e| e.ok())
            .map(|e| e.path())
            .filter(|p| p.is_dir())
            .collect();
        dirs.sort();
        for d in dirs {
            let name = d.file_name().and_then(|s| s.to_str()).unwrap_or("UserForm").to_string();
            let vba_path = d.join(format!("{}.vba", name));
            let json_path = d.join(format!("{}.form.json", name));
            let rel = path_rel(workspace_dir, &vba_path);

            let code = if vba_path.exists() {
                std::fs::read_to_string(&vba_path)?
            } else {
                String::new()
            };
            diagnostics.extend(linter::lint_vba_code(&name, &rel, &code));

            let layout: Option<UserFormLayout> = if json_path.exists() {
                let mut l: UserFormLayout = serde_json::from_str(&std::fs::read_to_string(&json_path)?)?;
                // Inline picture assets as data URLs for canvas preview while keeping `.form.json` clean on disk
                hydrate_asset_data_urls(&mut l.controls, &d);
                activex_findings.extend(widgets::scan_activex_in_form(&l));
                Some(l)
            } else {
                None
            };

            components.push(VbaComponent {
                stream_name: name.clone(),
                name,
                kind: ComponentKind::Form,
                attribute_header: String::new(),
                code,
                subs: Vec::new(),
                relative_path: Some(rel),
                form_layout: layout,
            });
        }
    }

    let custom_ui_xml = manifest.ribbon.as_ref().and_then(|rc| {
        let p = workspace_dir.join(&rc.xml);
        std::fs::read_to_string(p).ok()
    });

    Ok(WorkspaceState {
        root_dir: workspace_dir.to_string_lossy().to_string(),
        manifest,
        components,
        custom_ui_xml,
        activex_findings,
        diagnostics,
    })
}

/// Saves a single component's VBA code back to its small UTF-8 file in the modular workspace.
pub fn save_workspace_code(workspace_dir: &Path, relative_path: &str, code: &str) -> Result<()> {
    let target = workspace_dir.join(relative_path);
    if let Some(parent) = target.parent() {
        std::fs::create_dir_all(parent)?;
    }
    std::fs::write(target, normalize_lf(code))?;
    Ok(())
}

/// Saves a UserForm's `.form.json` layout cleanly back to disk (stripping transient inline data URLs when `pictureAsset` is set).
pub fn save_workspace_form_layout(
    workspace_dir: &Path,
    form_name: &str,
    layout: &UserFormLayout,
) -> Result<()> {
    let safe = sanitize_filename(form_name);
    let form_dir = workspace_dir.join("src").join("forms").join(&safe);
    std::fs::create_dir_all(&form_dir)?;
    let mut clean = layout.clone();
    strip_transient_data_urls(&mut clean.controls);
    clean.source = "source".into();
    let json = serde_json::to_string_pretty(&clean)?;
    std::fs::write(form_dir.join(format!("{}.form.json", safe)), json + "\n")?;
    Ok(())
}

/// Creates a brand-new module, class, or UserForm inside the modular workspace!
pub fn create_workspace_component(
    workspace_dir: &Path,
    name: &str,
    kind: ComponentKind,
    subfolder: Option<&str>,
) -> Result<String> {
    let safe = sanitize_filename(name.trim());
    if safe.is_empty() {
        return Err(ShibaError::Validation("组件名称不能为空".into()));
    }
    match kind {
        ComponentKind::Module => {
            let mut dir = workspace_dir.join("src").join("modules");
            if let Some(sub) = subfolder.filter(|s| !s.trim().is_empty()) {
                dir = dir.join(sub.trim());
            }
            std::fs::create_dir_all(&dir)?;
            let file = dir.join(format!("{}.bas", safe));
            if file.exists() {
                return Err(ShibaError::Validation(format!("模块 {} 已存在", safe)));
            }
            std::fs::write(
                &file,
                format!("Option Explicit\n\nPublic Sub Run_{}()\n    ' TODO\nEnd Sub\n", safe),
            )?;
            Ok(path_rel(workspace_dir, &file))
        }
        ComponentKind::Class | ComponentKind::Document => {
            let mut dir = workspace_dir.join("src").join("classes");
            if let Some(sub) = subfolder.filter(|s| !s.trim().is_empty()) {
                dir = dir.join(sub.trim());
            }
            std::fs::create_dir_all(&dir)?;
            let file = dir.join(format!("{}.cls", safe));
            if file.exists() {
                return Err(ShibaError::Validation(format!("类 {} 已存在", safe)));
            }
            std::fs::write(
                &file,
                "Option Explicit\n\nPrivate Sub Class_Initialize()\nEnd Sub\n",
            )?;
            Ok(path_rel(workspace_dir, &file))
        }
        ComponentKind::Form => {
            let dir = workspace_dir.join("src").join("forms").join(&safe);
            if dir.exists() {
                return Err(ShibaError::Validation(format!("窗体 {} 已存在", safe)));
            }
            std::fs::create_dir_all(&dir)?;
            let vba_file = dir.join(format!("{}.vba", safe));
            std::fs::write(
                &vba_file,
                "Option Explicit\n\nPrivate Sub UserForm_Initialize()\n    ' 窗体初始化\nEnd Sub\n",
            )?;
            let layout = UserFormLayout {
                name: safe.clone(),
                caption: safe.clone(),
                width: 360.0,
                height: 240.0,
                back_color: "#F4F4F6".into(),
                fore_color: "#27272A".into(),
                font_name: "Microsoft YaHei UI".into(),
                font_size: 9.0,
                source: "source".into(),
                warning: String::new(),
                controls: Vec::new(),
            };
            std::fs::write(
                dir.join(format!("{}.form.json", safe)),
                serde_json::to_string_pretty(&layout)? + "\n",
            )?;
            Ok(path_rel(workspace_dir, &vba_file))
        }
    }
}

/// Runs one-click ActiveX -> pure MSForms ShibaWidget migration across EVERY form in a modular workspace!
pub fn migrate_all_activex_in_workspace(workspace_dir: &Path) -> Result<usize> {
    let forms_root = workspace_dir.join("src").join("forms");
    if !forms_root.exists() {
        return Ok(0);
    }
    let mut total = 0usize;
    for entry in std::fs::read_dir(&forms_root)?.filter_map(|e| e.ok()) {
        let dir = entry.path();
        if !dir.is_dir() {
            continue;
        }
        let name = dir.file_name().and_then(|s| s.to_str()).unwrap_or("");
        let json_path = dir.join(format!("{}.form.json", name));
        if !json_path.exists() {
            continue;
        }
        let mut layout: UserFormLayout = serde_json::from_str(&std::fs::read_to_string(&json_path)?)?;
        let migrated = widgets::migrate_activex_in_form(&mut layout);
        if migrated > 0 {
            std::fs::write(&json_path, serde_json::to_string_pretty(&layout)? + "\n")?;
            total += migrated;
        }
    }
    Ok(total)
}

/// Runs one-click Mac compatibility autofixes across all `.bas`/`.cls`/`.vba` files in a workspace.
pub fn autofix_all_mac_compat_in_workspace(workspace_dir: &Path) -> Result<usize> {
    let src_dir = workspace_dir.join("src");
    if !src_dir.exists() {
        return Ok(0);
    }
    let mut total = 0usize;
    for entry in WalkDir::new(&src_dir).into_iter().filter_map(|e| e.ok()) {
        if !entry.file_type().is_file() {
            continue;
        }
        let ext = entry.path().extension().and_then(|s| s.to_str()).unwrap_or("");
        if !matches!(ext, "bas" | "cls" | "vba") {
            continue;
        }
        let orig = std::fs::read_to_string(entry.path())?;
        let (fixed, cnt) = linter::autofix_vba_code(&orig);
        if cnt > 0 {
            std::fs::write(entry.path(), normalize_lf(&fixed))?;
            total += cnt;
        }
    }
    Ok(total)
}

/// Backports VBA code edits made inside PowerPoint VBE on a `.pptm`/`.ppam` back into the modular Git workspace!
pub fn sync_from_package(package_path: &Path, workspace_dir: &Path) -> Result<Vec<String>> {
    let inspection = ooxml::inspect_package(package_path)?;
    let vba_bytes = inspection
        .vba_project_bytes
        .as_deref()
        .ok_or_else(|| ShibaError::InvalidFormat("Package missing vbaProject.bin".into()))?;
    let pkg = ovba::codec::read_vba_project(vba_bytes, inspection.host, inspection.has_custom_ui, false)?;
    let ws = load_workspace(workspace_dir)?;

    let mut updated_files = Vec::new();
    for comp in &pkg.components {
        if let Some(existing) = ws
            .components
            .iter()
            .find(|c| c.name.eq_ignore_ascii_case(&comp.name))
        {
            if let Some(ref rel) = existing.relative_path {
                let new_norm = normalize_lf(&comp.code);
                let old_norm = normalize_lf(&existing.code);
                if new_norm != old_norm {
                    save_workspace_code(workspace_dir, rel, &new_norm)?;
                    updated_files.push(rel.clone());
                }
            }
        }
    }
    Ok(updated_files)
}

fn hydrate_asset_data_urls(controls: &mut [crate::model::FormControl], form_dir: &Path) {
    use base64::Engine;
    for c in controls.iter_mut() {
        if c.picture_data_url.is_empty() && !c.picture_asset.is_empty() {
            let p = form_dir.join("assets").join(&c.picture_asset);
            if let Ok(bytes) = std::fs::read(&p) {
                if let Some(mime) = crate::oforms::reader::detect_image_mime(&bytes) {
                    let b64 = base64::engine::general_purpose::STANDARD.encode(&bytes);
                    c.picture_data_url = format!("data:{};base64,{}", mime, b64);
                }
            }
        }
        hydrate_asset_data_urls(&mut c.children, form_dir);
    }
}

fn strip_transient_data_urls(controls: &mut [crate::model::FormControl]) {
    for c in controls.iter_mut() {
        if !c.picture_asset.is_empty() {
            c.picture_data_url.clear();
        }
        strip_transient_data_urls(&mut c.children);
    }
}

fn path_rel(base: &Path, full: &Path) -> String {
    full.strip_prefix(base)
        .unwrap_or(full)
        .to_string_lossy()
        .replace('\\', "/")
}
