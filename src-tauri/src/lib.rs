mod commands;
mod runner;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .plugin(tauri_plugin_shell::init())
        .invoke_handler(tauri::generate_handler![
            commands::get_platform_info,
            commands::load_workspace,
            commands::init_new_workspace,
            commands::unpack_package,
            commands::save_workspace_code,
            commands::save_workspace_form_layout,
            commands::save_custom_ui_xml,
            commands::create_workspace_component,
            commands::build_workspace,
            commands::migrate_all_activex,
            commands::autofix_all_mac_compat,
            commands::lint_code_snippet,
            commands::run_in_native_office,
            commands::sync_from_package,
            commands::reveal_in_file_manager,
        ])
        .run(tauri::generate_context!())
        .expect("error while running ShibaVBA Studio");
}
