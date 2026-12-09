mod commands;
mod lang_packs;
mod runner;
mod updater;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    // Isolate WebView2 user data folder in dev builds so `pnpm tauri dev` never conflicts
    // with an installed release instance (avoids WebView2 HRESULT 0x800700AA ERROR_BUSY).
    #[cfg(all(target_os = "windows", debug_assertions))]
    if std::env::var_os("WEBVIEW2_USER_DATA_FOLDER").is_none() {
        if let Ok(local) = std::env::var("LOCALAPPDATA") {
            let dev_dir = std::path::PathBuf::from(local).join("com.shibappt.vba-studio-dev");
            // SAFETY: invoked at process startup before spawning threads / WebView2.
            unsafe {
                std::env::set_var("WEBVIEW2_USER_DATA_FOLDER", dev_dir);
            }
        }
    }

    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_fs::init())
        .plugin(tauri_plugin_shell::init())
        .invoke_handler(tauri::generate_handler![
            commands::get_platform_info,
            commands::load_workspace,
            commands::init_new_workspace,
            commands::open_or_init_official_showcase,
            commands::unpack_package,
            commands::save_workspace_code,
            commands::save_workspace_form_layout,
            commands::save_custom_ui_xml,
            commands::create_workspace_component,
            commands::build_workspace,
            commands::migrate_all_activex,
            commands::autofix_all_mac_compat,
            commands::modernize_form_layout_preview,
            commands::modernize_workspace_forms,
            commands::set_workspace_runtime_theme,
            commands::lint_code_snippet,
            commands::run_in_native_office,
            commands::sync_from_package,
            commands::reveal_in_file_manager,
            commands::get_app_version,
            commands::check_for_updates,
            commands::download_and_install_update,
            commands::open_external_url,
            commands::list_language_packs,
            commands::import_language_pack_file,
            commands::save_language_pack_raw,
            commands::delete_language_pack,
            commands::export_text_file,
        ])
        .run(tauri::generate_context!())
        .expect("error while running ShibaVBA Studio");
}
