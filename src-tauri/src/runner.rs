use serde::Serialize;
use shiba_vba_core::model::ComponentKind;
use shiba_vba_core::ooxml;
use shiba_vba_core::ovba::charset::{lossy_warning, make_code_page_safe};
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
///
/// Characters the target code page cannot hold are reported next to the run output.
pub fn run_workspace_entry_in_office(
    workspace_dir: &Path,
    entry_kind: &str,
    target_name: &str,
    sub_name: Option<&str>,
    code_snippet: Option<&str>,
) -> RunResult {
    let mut res = run_entry(workspace_dir, entry_kind, target_name, sub_name, code_snippet);
    let warnings = code_page_warnings(workspace_dir);
    if !warnings.is_empty() {
        let text = format!("[警告] {}", warnings.join("\n[警告] "));
        let target = res.error.as_mut().unwrap_or(&mut res.stdout);
        *target = format!("{}\n{}", target, text).trim().to_string();
    }
    res
}

fn code_page_warnings(workspace_dir: &Path) -> Vec<String> {
    let Ok(ws) = load_workspace(workspace_dir) else {
        return Vec::new();
    };
    let code_page = ws.manifest.target_code_page;
    ws.components
        .iter()
        .filter_map(|c| {
            let (_, lossy) = make_code_page_safe(&c.code.replace("\r\n", "\n"), code_page);
            lossy_warning(c.relative_path.as_deref().unwrap_or(&c.name), code_page, &lossy)
        })
        .collect()
}

fn run_entry(
    workspace_dir: &Path,
    entry_kind: &str,
    target_name: &str,
    sub_name: Option<&str>,
    code_snippet: Option<&str>,
) -> RunResult {
    let start = Instant::now();
    let os = std::env::consts::OS.to_string();

    let stage_res = build_staging_package(workspace_dir, entry_kind, target_name, sub_name, code_snippet);
    let (stage_path, result_log_path, needs_visible) = match stage_res {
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
        let out = run_on_windows_com(&stage_path, &result_log_path, needs_visible, code_page);
        let _ = std::fs::remove_file(&stage_path);
        let _ = std::fs::remove_file(&result_log_path);
        let run_label = if entry_kind == "snippet" {
            format!("{} (选中代码)", target_name)
        } else if let Some(s) = sub_name.filter(|s| !s.trim().is_empty()) {
            format!("{}.{}", target_name, s.trim())
        } else {
            target_name.to_string()
        };
        return match out {
            Ok(stdout) => RunResult {
                success: true,
                platform: os,
                duration_ms: start.elapsed().as_millis(),
                message: format!("已在 Windows PowerPoint 中完成运行: {}", run_label),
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
    code_snippet: Option<&str>,
) -> Result<(PathBuf, PathBuf, bool), String> {
    let ws = load_workspace(workspace_dir).map_err(|e| e.to_string())?;
    let temp_dir = std::env::temp_dir().join("ShibaVbaStudioStage");
    std::fs::create_dir_all(&temp_dir).map_err(|e| e.to_string())?;
    let id = uuid::Uuid::new_v4().simple().to_string();
    let stage_path = temp_dir.join(format!("shiba_run_{}.pptm", &id[..8]));
    let log_path = temp_dir.join(format!("shiba_run_{}.log", &id[..8]));

    let target_is_std_module = ws
        .components
        .iter()
        .any(|c| c.kind == ComponentKind::Module && c.name.eq_ignore_ascii_case(target_name));

    let mut proxy_injection: Option<(String, String)> = None;
    let mut extra_module_procs = String::new();
    let mut needs_visible = entry_kind == "form";

    let invoke_stmt = if entry_kind == "snippet" {
        let raw_snip = code_snippet.unwrap_or("").trim();
        if raw_snip.is_empty() {
            return Err("未选中任何可执行的 VBA 代码片段".into());
        }
        let lower_snip = raw_snip.to_ascii_lowercase();
        if lower_snip.contains("msgbox") || lower_snip.contains("inputbox") || lower_snip.contains(".show") {
            needs_visible = true;
        }
        let rewritten = rewrite_debug_print_for_runner(raw_snip);

        // Detect if the user selected a complete Sub/Function definition vs raw executable statements
        if let Some((is_func, proc_body_with_header)) = extract_selected_procedure(&rewritten) {
            if target_is_std_module {
                let proxy_code = format!(
                    "\r\n' [ShibaIDE] Ephemeral selected macro runner\r\n{}\r\nPublic Sub ShibaIde_EntryProxy()\r\n    {}\r\nEnd Sub\r\n",
                    proc_body_with_header,
                    if is_func { "Dim shibaRet_ As Variant: shibaRet_ = ShibaIde_SelectedProc()\r\n    If Not IsObject(shibaRet_) And Not IsEmpty(shibaRet_) Then mod_ShibaIdeRun.ShibaIde_AppendLog CStr(shibaRet_)" } else { "ShibaIde_SelectedProc" }
                );
                proxy_injection = Some((target_name.to_string(), proxy_code));
                format!("{}.ShibaIde_EntryProxy", target_name)
            } else {
                extra_module_procs = format!("\r\n{}\r\n", proc_body_with_header);
                if is_func {
                    "Dim shibaRet_ As Variant: shibaRet_ = ShibaIde_SelectedProc()\r\n    If Not IsObject(shibaRet_) And Not IsEmpty(shibaRet_) Then ShibaIde_AppendLog CStr(shibaRet_)".into()
                } else {
                    "ShibaIde_SelectedProc".into()
                }
            }
        } else if target_is_std_module {
            // Inject raw statements into a Public proxy inside the active standard module so module-private vars/helpers remain accessible!
            let indented = indent_vba_block(&rewritten, "    ");
            let proxy_code = format!(
                "\r\n' [ShibaIDE] Ephemeral selected code snippet\r\nPublic Sub ShibaIde_EntryProxy()\r\n{}\r\nEnd Sub\r\n",
                indented
            );
            proxy_injection = Some((target_name.to_string(), proxy_code));
            format!("{}.ShibaIde_EntryProxy", target_name)
        } else {
            indent_vba_block(&rewritten, "    ")
        }
    } else if entry_kind == "form" {
        format!("{}.Show vbModal", target_name)
    } else if let Some(s) = sub_name.filter(|s| !s.trim().is_empty()) {
        let proc_name = s.trim();
        if target_is_std_module {
            // Inject a Public proxy inside the target module so BOTH Public and Private Subs/Functions run seamlessly!
            let proxy_code = format!(
                "\r\n' [ShibaIDE] Ephemeral macro entry proxy\r\nPublic Sub ShibaIde_EntryProxy()\r\n    Call {}\r\nEnd Sub\r\n",
                proc_name
            );
            proxy_injection = Some((target_name.to_string(), proxy_code));
            // If target code contains MsgBox/InputBox/.Show, ensure Office is visible
            if let Some(comp) = ws.components.iter().find(|c| c.name.eq_ignore_ascii_case(target_name)) {
                let lc = comp.code.to_ascii_lowercase();
                if lc.contains("msgbox") || lc.contains("inputbox") || lc.contains(".show") {
                    needs_visible = true;
                }
            }
            format!("{}.ShibaIde_EntryProxy", target_name)
        } else {
            format!("{}.{}", target_name, proc_name)
        }
    } else {
        target_name.to_string()
    };

    let escaped_log = log_path.to_string_lossy().replace('"', "\"\"");
    let launcher_code = format!(
        r#"Option Explicit
Private mShibaRanOnce As Boolean
Private mShibaLogBuf As String

Public Sub ShibaIde_OnRibbonLoad(ByVal ribbon As IRibbonUI)
    If mShibaRanOnce Then Exit Sub
    mShibaRanOnce = True
    ShibaIde_RunEntry
End Sub

Public Sub ShibaIde_AppendLog(ByVal txt As Variant)
    On Error Resume Next
    Dim s As String
    s = CStr(txt)
    If Len(mShibaLogBuf) > 0 Then
        mShibaLogBuf = mShibaLogBuf & vbCrLf & s
    Else
        mShibaLogBuf = s
    End If
End Sub

Public Sub ShibaIde_RunEntry()
    On Error GoTo ErrH
    mShibaLogBuf = ""
    {}
    If Len(mShibaLogBuf) > 0 Then
        ShibaIde_WriteResult "OK" & vbCrLf & mShibaLogBuf
    Else
        ShibaIde_WriteResult "OK"
    End If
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
{}"#,
        invoke_stmt, escaped_log, extra_module_procs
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
        if let Some((ref proxy_target, ref proxy_code)) = proxy_injection {
            if c.kind == ComponentKind::Module && c.name.eq_ignore_ascii_case(proxy_target) {
                code.push_str(proxy_code);
            }
        }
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

    Ok((stage_path, log_path, needs_visible))
}

fn indent_vba_block(src: &str, prefix: &str) -> String {
    src.replace("\r\n", "\n")
        .replace('\r', "\n")
        .lines()
        .map(|l| format!("{}{}", prefix, l))
        .collect::<Vec<_>>()
        .join("\r\n")
}

/// Rewrites `Debug.Print <expr>` lines inside an ephemeral snippet so output is captured into the IDE console.
fn rewrite_debug_print_for_runner(src: &str) -> String {
    let mut out = Vec::new();
    for line in src.replace("\r\n", "\n").replace('\r', "\n").lines() {
        let trimmed = line.trim();
        let lower = trimmed.to_ascii_lowercase();
        if lower.starts_with("debug.print ") {
            let expr = trimmed[12..].trim();
            if !expr.is_empty() {
                out.push(format!("mod_ShibaIdeRun.ShibaIde_AppendLog ({})", expr));
                continue;
            }
        }
        out.push(line.to_string());
    }
    out.join("\r\n")
}

/// If the selected snippet is a complete `Sub ... End Sub` or `Function ... End Function` block,
/// renames the procedure to `ShibaIde_SelectedProc` (avoiding name collisions with the existing module)
/// and returns `Some((is_function, rewritten_proc))`.
fn extract_selected_procedure(src: &str) -> Option<(bool, String)> {
    let normalized = src.replace("\r\n", "\n").replace('\r', "\n");
    let lines: Vec<&str> = normalized.lines().collect();
    // Skip leading blank/comment lines
    let first_idx = lines.iter().position(|l| {
        let t = l.trim();
        !t.is_empty() && !t.starts_with('\'')
    })?;
    let first = lines[first_idx].trim();
    let re = regex::Regex::new(
        r"(?i)^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function)\s+([A-Za-z_\u{4e00}-\u{9fff}][\w\u{4e00}-\u{9fff}]*)(.*)$",
    )
    .ok()?;
    let caps = re.captures(first)?;
    let kind_kw = caps.get(1)?.as_str();
    let orig_name = caps.get(2)?.as_str();
    let rest = caps.get(3)?.as_str();
    let is_func = kind_kw.eq_ignore_ascii_case("function");

    // Require matching End Sub / End Function somewhere below
    let end_kw = if is_func { "end function" } else { "end sub" };
    if !lines.iter().any(|l| l.trim().eq_ignore_ascii_case(end_kw)) {
        return None;
    }

    let mut rebuilt = Vec::with_capacity(lines.len());
    for (idx, line) in lines.iter().enumerate() {
        if idx == first_idx {
            rebuilt.push(format!("Private {} ShibaIde_SelectedProc{}", kind_kw, rest));
        } else if is_func {
            // Rewrite return assignment `orig_name = ...` to `ShibaIde_SelectedProc = ...`
            let trimmed = line.trim_start();
            let assign_re = regex::Regex::new(&format!(
                r"(?i)^(\s*)(?:Set\s+)?{}\s*=",
                regex::escape(orig_name)
            ))
            .ok();
            if let Some(ar) = assign_re {
                if ar.is_match(line) {
                    let replaced = regex::Regex::new(&format!(r"(?i)\b{}\b", regex::escape(orig_name)))
                        .map(|r| r.replacen(trimmed, 1, "ShibaIde_SelectedProc").to_string())
                        .unwrap_or_else(|_| line.to_string());
                    let leading_ws = &line[..line.len() - trimmed.len()];
                    rebuilt.push(format!("{}{}", leading_ws, replaced));
                    continue;
                }
            }
            rebuilt.push((*line).to_string());
        } else {
            rebuilt.push((*line).to_string());
        }
    }
    Some((is_func, rebuilt.join("\r\n")))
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rewrites_debug_print_lines_for_console_capture() {
        let out = rewrite_debug_print_for_runner("Dim x As Long\nDebug.Print x + 1\n");
        assert!(out.contains("mod_ShibaIdeRun.ShibaIde_AppendLog (x + 1)"));
    }

    #[test]
    fn extracts_selected_complete_sub_or_function() {
        let sub_snip = "Private Sub AlignHelper()\n    Debug.Print 42\nEnd Sub";
        let (is_func, code) = extract_selected_procedure(sub_snip).expect("should parse sub");
        assert!(!is_func);
        assert!(code.contains("Private Sub ShibaIde_SelectedProc()"));

        let fn_snip = "Public Function CalcSum() As Long\n    CalcSum = 10 + 20\nEnd Function";
        let (is_func2, code2) = extract_selected_procedure(fn_snip).expect("should parse function");
        assert!(is_func2);
        assert!(code2.contains("Private Function ShibaIde_SelectedProc() As Long"));
        assert!(code2.contains("ShibaIde_SelectedProc = 10 + 20"));

        // Raw statements must return None so they get wrapped directly inside proxy sub
        assert!(extract_selected_procedure("Dim a As Long\na = 1").is_none());
    }
}
