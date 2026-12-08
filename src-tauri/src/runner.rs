use serde::Serialize;
use shiba_vba_core::model::ComponentKind;
use shiba_vba_core::ooxml;
use shiba_vba_core::ovba::codec::{compile_vba_project_bin, CompileComponentInput};
use shiba_vba_core::workspace::sync::load_workspace;
use std::collections::{BTreeMap, HashMap};
use std::path::{Path, PathBuf};
use std::process::Command;
use std::time::Instant;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RunResult {
    pub success: bool,
    pub platform: String,
    pub duration_ms: u128,
    pub message: String,
    pub stdout: String,
    pub error: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PlatformInfo {
    pub os: String,
    pub arch: String,
    pub can_run_native_office: bool,
    pub runner_description: String,
}

pub fn current_platform_info() -> PlatformInfo {
    let os = std::env::consts::OS.to_string();
    let arch = std::env::consts::ARCH.to_string();
    let (can_run, desc) = match os.as_str() {
        "windows" => (
            true,
            "Windows COM 实机运行器就绪（支持 PowerPoint/Excel 静默暂存运行）",
        ),
        "macos" => (
            true,
            "macOS 实机桥接就绪（PowerPoint customUI onLoad 自动拉起 / Excel AppleScript）",
        ),
        _ => (false, "离线纯二进制编译模式（Linux/CI）"),
    };
    PlatformInfo {
        os,
        arch,
        can_run_native_office: can_run,
        runner_description: desc.to_string(),
    }
}

/// Builds a temporary staging `.pptm` with a launcher stub (`mod_ShibaIdeRun`) and executes it
/// inside real Microsoft Office on Windows (via COM) or macOS (via customUI `onLoad` / AppleScript)!
pub fn run_workspace_entry_in_office(
    workspace_dir: &Path,
    entry_kind: &str,
    target_name: &str,
    sub_name: Option<&str>,
) -> RunResult {
    let start = Instant::now();
    let os = std::env::consts::OS.to_string();

    let stage_res = build_staging_package(workspace_dir, entry_kind, target_name, sub_name);
    let (stage_path, result_log_path) = match stage_res {
        Ok(paths) => paths,
        Err(e) => {
            return RunResult {
                success: false,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: "构建暂存预览包失败".into(),
                stdout: String::new(),
                error: Some(e),
            };
        }
    };

    #[cfg(target_os = "windows")]
    {
        let code_page = load_workspace(workspace_dir)
            .map(|w| w.manifest.target_code_page)
            .unwrap_or(936);
        let out = run_on_windows_com(&stage_path, &result_log_path, entry_kind == "form", code_page);
        let _ = std::fs::remove_file(&stage_path);
        let _ = std::fs::remove_file(&result_log_path);
        return match out {
            Ok(stdout) => RunResult {
                success: true,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: format!("已在 Windows PowerPoint 中完成运行: {}", target_name),
                stdout,
                error: None,
            },
            Err(err) => RunResult {
                success: false,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: "Windows PowerPoint 运行出错".into(),
                stdout: String::new(),
                error: Some(err),
            },
        };
    }

    #[cfg(target_os = "macos")]
    {
        let out = run_on_macos_office(&stage_path, &result_log_path);
        return match out {
            Ok(stdout) => RunResult {
                success: true,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: format!(
                    "已在 macOS PowerPoint 中拉起暂存预览包 ({})",
                    stage_path.display()
                ),
                stdout,
                error: None,
            },
            Err(err) => RunResult {
                success: false,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: "macOS PowerPoint 拉起失败".into(),
                stdout: String::new(),
                error: Some(err),
            },
        };
    }

    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    {
        RunResult {
            success: true,
            platform: os,
            duration_ms: start.elapsed().as_millis(),
            message: format!("已生成暂存测试包: {}", stage_path.display()),
            stdout: "当前系统无原生 Microsoft Office，仅完成纯二进制编译验证。".into(),
            error: None,
        }
    }
}

fn build_staging_package(
    workspace_dir: &Path,
    entry_kind: &str,
    target_name: &str,
    sub_name: Option<&str>,
) -> Result<(PathBuf, PathBuf), String> {
    let ws = load_workspace(workspace_dir).map_err(|e| e.to_string())?;
    let temp_dir = std::env::temp_dir().join("ShibaVbaStudioStage");
    std::fs::create_dir_all(&temp_dir).map_err(|e| e.to_string())?;
    let id = uuid::Uuid::new_v4().simple().to_string();
    let stage_path = temp_dir.join(format!("shiba_run_{}.pptm", &id[..8]));
    let log_path = temp_dir.join(format!("shiba_run_{}.log", &id[..8]));

    let invoke_stmt = if entry_kind == "form" {
        format!("{}.Show vbModal", target_name)
    } else if let Some(s) = sub_name.filter(|s| !s.trim().is_empty()) {
        format!("{}.{}", target_name, s.trim())
    } else {
        target_name.to_string()
    };

    let escaped_log = log_path.to_string_lossy().replace('"', "\"\"");
    let launcher_code = format!(
        r#"Option Explicit
Private mShibaRanOnce As Boolean

Public Sub ShibaIde_OnRibbonLoad(ByVal ribbon As IRibbonUI)
    If mShibaRanOnce Then Exit Sub
    mShibaRanOnce = True
    ShibaIde_RunEntry
End Sub

Public Sub ShibaIde_RunEntry()
    On Error GoTo ErrH
    {}
    ShibaIde_WriteResult "OK"
    Exit Sub
ErrH:
    ShibaIde_WriteResult "ERR #" & Err.Number & ": " & Err.Description
End Sub

Private Sub ShibaIde_WriteResult(ByVal msg As String)
    On Error Resume Next
    Dim fn As Integer
    fn = FreeFile
    Open "{}" For Output As #fn
    Print #fn, msg
    Close #fn
End Sub
"#,
        invoke_stmt, escaped_log
    );

    let mut components: Vec<CompileComponentInput> = Vec::new();
    let mut need_ui = false;
    let mut need_compat = ws.manifest.shiba_runtime.mac_compat;
    let mut need_slider = false;
    let mut need_listview = false;
    let mut need_pb = false;
    let mut need_sw = false;
    let mut seen = std::collections::HashSet::new();

    for c in &ws.components {
        seen.insert(c.name.to_ascii_lowercase());
        if c.code.contains("Shiba_") {
            need_compat = true;
        }
        let mut code = c.code.clone();
        let mut form_assets = HashMap::new();
        if c.kind == ComponentKind::Form {
            let assets_dir = workspace_dir
                .join("src")
                .join("forms")
                .join(&c.name)
                .join("assets");
            if assets_dir.exists() {
                if let Ok(rd) = std::fs::read_dir(&assets_dir) {
                    for entry in rd.filter_map(|e| e.ok()) {
                        if entry.path().is_file() {
                            if let Some(fname) = entry.file_name().to_str() {
                                if let Ok(bytes) = std::fs::read(entry.path()) {
                                    form_assets.insert(fname.to_string(), bytes);
                                }
                            }
                        }
                    }
                }
            }
            if let Some(ref l) = c.form_layout {
                let u = shiba_vba_core::widgets::analyze_form_widgets(l, &ws.manifest.shiba_runtime);
                need_ui |= u.need_ui;
                need_slider |= u.need_slider;
                need_listview |= u.need_listview;
                need_pb |= u.need_progressbar;
                need_sw |= u.need_switch;
                code = shiba_vba_core::widgets::weave_form_widget_bindings(&code, &u);
            }
        }
        components.push(CompileComponentInput {
            name: c.name.clone(),
            kind: c.kind,
            code,
            attribute_header: None,
            form_layout: c.form_layout.clone(),
            form_assets,
        });
    }

    // Tree-shake runtime assets
    let rt = shiba_vba_core::widgets::runtime::select_required_runtime_assets(
        need_ui,
        need_compat,
        need_slider,
        need_listview,
        need_pb,
        need_sw,
        &ws.manifest.shiba_runtime.theme,
    );
    for (rname, rkind, rsrc) in rt {
        if !seen.contains(&rname.to_ascii_lowercase()) {
            let (_, body) = shiba_vba_core::ovba::codec::split_attribute_header(&rsrc);
            components.push(CompileComponentInput {
                name: rname,
                kind: rkind,
                code: body,
                attribute_header: None,
                form_layout: None,
                form_assets: HashMap::new(),
            });
        }
    }

    components.push(CompileComponentInput {
        name: "mod_ShibaIdeRun".into(),
        kind: ComponentKind::Module,
        code: launcher_code,
        attribute_header: None,
        form_layout: None,
        form_assets: HashMap::new(),
    });

    let vba_bytes = compile_vba_project_bin(
        &ws.manifest.vba_project_name,
        ws.manifest.host,
        ws.manifest.target_code_page,
        &ws.manifest.references,
        None,
        &components,
    )
    .map_err(|e| e.to_string())?;

    // Inject customUI14.xml onLoad hook ONLY on macOS (where COM does not exist).
    // On Windows, COM invokes `mod_ShibaIdeRun.ShibaIde_RunEntry` directly, avoiding double-firing!
    let stage_ribbon: Option<&str> = if cfg!(target_os = "macos") {
        Some(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="ShibaIde_OnRibbonLoad">
  <ribbon startFromScratch="false"/>
</customUI>"#,
        )
    } else {
        None
    };

    ooxml::write_compiled_package(
        &stage_path,
        ws.manifest.host,
        false,
        &vba_bytes,
        stage_ribbon,
        &BTreeMap::new(),
        None,
    )
    .map_err(|e| e.to_string())?;

    Ok((stage_path, log_path))
}

#[cfg(target_os = "windows")]
fn run_on_windows_com(
    stage_path: &Path,
    log_path: &Path,
    is_form: bool,
    code_page: u16,
) -> Result<String, String> {
    use std::os::windows::process::CommandExt;
    const CREATE_NO_WINDOW: u32 = 0x0800_0000;

    let stage_str = stage_path.to_string_lossy().replace('\'', "''");
    let want_visible = if is_form { "$true" } else { "$false" };
    let script = format!(
        r#"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$created = $false
try {{
    $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
}} catch {{
    $ppt = New-Object -ComObject PowerPoint.Application
    $created = $true
}}
$prevAlerts = $ppt.DisplayAlerts
$prevSec = $null
try {{ $prevSec = $ppt.AutomationSecurity; $ppt.AutomationSecurity = 1 }} catch {{}}
$ppt.DisplayAlerts = 1
$pres = $null
try {{
    $hadOpenPres = ($ppt.Presentations.Count -gt 0)
    $openWithWindow = if (-not $hadOpenPres -and {want_visible}) {{ -1 }} else {{ 0 }}
    if ({want_visible}) {{
        try {{ $ppt.Visible = -1 }} catch {{}}
    }}
    $pres = $ppt.Presentations.Open('{stage}', 0, 0, $openWithWindow)
    $macroName = "$($pres.Name)!mod_ShibaIdeRun.ShibaIde_RunEntry"
    $emptyArgs = [object[]]@()
    $null = $ppt.GetType().InvokeMember(
        'Run',
        [System.Reflection.BindingFlags]::InvokeMethod,
        $null,
        $ppt,
        [object[]]@($macroName, $emptyArgs)
    )
    Write-Output "Run completed."
}} finally {{
    if ($pres -ne $null) {{
        try {{ $pres.Saved = -1 }} catch {{}}
        try {{ $pres.Close() }} catch {{}}
    }}
    try {{ $ppt.DisplayAlerts = $prevAlerts }} catch {{}}
    if ($prevSec -ne $null) {{ try {{ $ppt.AutomationSecurity = $prevSec }} catch {{}} }}
    if ($created) {{ try {{ $ppt.Quit() }} catch {{}} }}
}}
"#,
        stage = stage_str,
        want_visible = want_visible
    );

    let output = Command::new("powershell")
        .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", &script])
        .creation_flags(CREATE_NO_WINDOW)
        .output()
        .map_err(|e| format!("无法启动 PowerShell COM 桥接: {}", e))?;

    let mut combined = String::from_utf8_lossy(&output.stdout).to_string();
    let mut vba_err: Option<String> = None;
    if log_path.exists() {
        if let Ok(raw) = std::fs::read(log_path) {
            let log_txt = shiba_vba_core::ovba::dir_stream::decode_mbcs(&raw, code_page);
            let trimmed = log_txt.trim();
            if !trimmed.is_empty() {
                combined.push_str("\n[VBA Result] ");
                combined.push_str(trimmed);
                if trimmed.starts_with("ERR ") {
                    vba_err = Some(trimmed.to_string());
                }
            }
        }
    }
    if !output.status.success() {
        let stderr = String::from_utf8_lossy(&output.stderr).to_string();
        return Err(if stderr.trim().is_empty() {
            combined.trim().to_string()
        } else {
            stderr.trim().to_string()
        });
    }
    if let Some(err_msg) = vba_err {
        return Err(err_msg);
    }
    Ok(combined.trim().to_string())
}

#[cfg(target_os = "macos")]
fn run_on_macos_office(stage_path: &Path, _log_path: &Path) -> Result<String, String> {
    let output = Command::new("open")
        .args(["-a", "Microsoft PowerPoint", &stage_path.to_string_lossy()])
        .output()
        .map_err(|e| format!("调用 macOS open 拉起 PowerPoint 失败: {}", e))?;
    if !output.status.success() {
        return Err(String::from_utf8_lossy(&output.stderr).to_string());
    }
    Ok("已通过 macOS PowerPoint 打开暂存包，customUI onLoad 将自动弹出窗体或执行入口过程。".into())
}

pub fn reveal_path(path: &str) -> Result<(), String> {
    #[cfg(target_os = "windows")]
    {
        Command::new("explorer")
            .arg(format!("/select,{}", path))
            .spawn()
            .map_err(|e| e.to_string())?;
        Ok(())
    }
    #[cfg(target_os = "macos")]
    {
        Command::new("open")
            .args(["-R", path])
            .spawn()
            .map_err(|e| e.to_string())?;
        Ok(())
    }
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    {
        let p = Path::new(path);
        let dir = p.parent().unwrap_or(p);
        Command::new("xdg-open")
            .arg(dir)
            .spawn()
            .map_err(|e| e.to_string())?;
        Ok(())
    }
}
