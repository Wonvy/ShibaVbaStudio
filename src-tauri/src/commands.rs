use crate::runner::{current_platform_info, reveal_path, run_workspace_entry_in_office, PlatformInfo, RunResult};
use serde::Serialize;
use shiba_vba_core::linter;
use shiba_vba_core::model::{BuildReport, ComponentKind, DiagnosticItem, HostApp, ProjectManifest, UnpackReport, UserFormLayout};
use shiba_vba_core::widgets::modernize::{modernize_form_layout, ModernizeOptions, ModernizeReport};
use shiba_vba_core::workspace;
use shiba_vba_core::workspace::sync::WorkspaceState;
use std::path::Path;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ModernizePreviewResult {
    pub layout: UserFormLayout,
    pub report: ModernizeReport,
}

#[tauri::command]
pub fn get_platform_info() -> PlatformInfo {
    current_platform_info()
}

#[tauri::command]
pub fn load_workspace(dir: String) -> Result<WorkspaceState, String> {
    workspace::sync::load_workspace(Path::new(&dir)).map_err(|e| e.to_string())
}

#[tauri::command]
pub fn init_new_workspace(dir: String, name: String, host: HostApp) -> Result<WorkspaceState, String> {
    workspace::sync::init_new_workspace(Path::new(&dir), &name, host).map_err(|e| e.to_string())
}

#[tauri::command]
pub fn open_or_init_official_showcase(app: tauri::AppHandle) -> Result<WorkspaceState, String> {
    use tauri::Manager;
    let base_dir = app
        .path()
        .document_dir()
        .or_else(|_| app.path().app_local_data_dir())
        .map_err(|e| e.to_string())?;
    let showcase_dir = base_dir.join("ShibaVBAStudio").join("OfficialShowcase");
    if showcase_dir.join("shiba.project.json").exists() {
        workspace::sync::load_workspace(&showcase_dir).map_err(|e| e.to_string())
    } else {
        workspace::sync::init_new_workspace(&showcase_dir, "ShibaOfficialShowcase", HostApp::PowerPoint)
            .map_err(|e| e.to_string())
    }
}

#[tauri::command]
pub fn unpack_package(
    package_path: String,
    output_dir: String,
    auto_migrate_activex: bool,
    extract_ribbon_images: bool,
) -> Result<UnpackReport, String> {
    let opts = workspace::unpack::UnpackOptions {
        auto_migrate_activex,
        extract_ribbon_images,
    };
    workspace::unpack::unpack_package_to_workspace(Path::new(&package_path), Path::new(&output_dir), &opts)
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn save_workspace_code(
    workspace_dir: String,
    relative_path: String,
    code: String,
) -> Result<Vec<DiagnosticItem>, String> {
    workspace::sync::save_workspace_code(Path::new(&workspace_dir), &relative_path, &code)
        .map_err(|e| e.to_string())?;
    let comp_name = Path::new(&relative_path)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Module");
    Ok(linter::lint_vba_code(comp_name, &relative_path, &code))
}

#[tauri::command]
pub fn save_workspace_form_layout(
    workspace_dir: String,
    form_name: String,
    layout: UserFormLayout,
) -> Result<(), String> {
    workspace::sync::save_workspace_form_layout(Path::new(&workspace_dir), &form_name, &layout)
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn save_custom_ui_xml(workspace_dir: String, xml: String) -> Result<(), String> {
    let ws = workspace::sync::load_workspace(Path::new(&workspace_dir)).map_err(|e| e.to_string())?;
    let rel = ws
        .manifest
        .ribbon
        .as_ref()
        .map(|r| r.xml.as_str())
        .unwrap_or("ribbon/customUI14.xml");
    workspace::sync::save_workspace_code(Path::new(&workspace_dir), rel, &xml)
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn create_workspace_component(
    workspace_dir: String,
    name: String,
    kind: ComponentKind,
    subfolder: Option<String>,
) -> Result<String, String> {
    workspace::sync::create_workspace_component(
        Path::new(&workspace_dir),
        &name,
        kind,
        subfolder.as_deref(),
    )
    .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn build_workspace(workspace_dir: String, target: Option<String>) -> Result<BuildReport, String> {
    workspace::build::build_workspace(Path::new(&workspace_dir), target.as_deref())
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn migrate_all_activex(workspace_dir: String) -> Result<usize, String> {
    workspace::sync::migrate_all_activex_in_workspace(Path::new(&workspace_dir))
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn autofix_all_mac_compat(workspace_dir: String) -> Result<usize, String> {
    workspace::sync::autofix_all_mac_compat_in_workspace(Path::new(&workspace_dir))
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn modernize_form_layout_preview(
    mut layout: UserFormLayout,
    options: ModernizeOptions,
) -> Result<ModernizePreviewResult, String> {
    let report = modernize_form_layout(&mut layout, &options);
    Ok(ModernizePreviewResult { layout, report })
}

#[tauri::command]
pub fn modernize_workspace_forms(
    workspace_dir: String,
    form_name: Option<String>,
    options: ModernizeOptions,
) -> Result<ModernizeReport, String> {
    workspace::sync::modernize_workspace_forms(
        Path::new(&workspace_dir),
        form_name.as_deref(),
        &options,
    )
    .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn set_workspace_runtime_theme(workspace_dir: String, theme: String) -> Result<String, String> {
    let mode = match theme.to_ascii_lowercase().as_str() {
        "dark" => "dark".to_string(),
        "light" => "light".to_string(),
        _ => "auto".to_string(),
    };
    let manifest_path = Path::new(&workspace_dir).join("shiba.project.json");
    if !manifest_path.exists() {
        return Err("未找到 shiba.project.json".into());
    }
    let raw = std::fs::read_to_string(&manifest_path).map_err(|e| e.to_string())?;
    let mut manifest: ProjectManifest = serde_json::from_str(&raw).map_err(|e| e.to_string())?;
    manifest.shiba_runtime.theme = mode.clone();
    let next = serde_json::to_string_pretty(&manifest).map_err(|e| e.to_string())? + "\n";
    std::fs::write(&manifest_path, next).map_err(|e| e.to_string())?;
    Ok(mode)
}

#[tauri::command]
pub fn lint_code_snippet(component: String, file_path: String, code: String) -> Vec<DiagnosticItem> {
    linter::lint_vba_code(&component, &file_path, &code)
}

#[tauri::command]
pub async fn run_in_native_office(
    workspace_dir: String,
    entry_kind: String,
    target_name: String,
    sub_name: Option<String>,
    code_snippet: Option<String>,
) -> Result<RunResult, String> {
    tauri::async_runtime::spawn_blocking(move || {
        run_workspace_entry_in_office(
            Path::new(&workspace_dir),
            &entry_kind,
            &target_name,
            sub_name.as_deref(),
            code_snippet.as_deref(),
        )
    })
    .await
    .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn sync_from_package(package_path: String, workspace_dir: String) -> Result<Vec<String>, String> {
    workspace::sync::sync_from_package(Path::new(&package_path), Path::new(&workspace_dir))
        .map_err(|e| e.to_string())
}

#[tauri::command]
pub fn reveal_in_file_manager(path: String) -> Result<(), String> {
    reveal_path(&path)
}
