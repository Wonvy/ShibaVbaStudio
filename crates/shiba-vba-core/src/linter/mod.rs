use crate::model::{DiagnosticItem, HostApp};
use regex::Regex;

/// Runs 15+ cross-platform (Windows + macOS Office VBA) compatibility checks on a VBA source file.
pub fn lint_vba_code(component: &str, file_path: &str, code: &str, host: HostApp) -> Vec<DiagnosticItem> {
    let mut diags = Vec::new();
    let norm = code.replace("\r\n", "\n").replace('\r', "\n");

    let mut mac_guard_depth: i32 = 0;
    let mut in_mac_else_branch = false;

    let re_declare = Regex::new(r"(?i)^\s*(?:(?:Public|Private)\s+)?Declare\s+").unwrap();
    let re_ptrsafe = Regex::new(r"(?i)\bPtrSafe\b").unwrap();
    let re_wscript = Regex::new(r#"(?i)CreateObject\s*\(\s*(?:Class\s*:=\s*)?"(WScript\.Shell|Scripting\.FileSystemObject|Scripting\.Dictionary|VBScript\.RegExp|MSXML2\.[^"]+|WinHttp\.[^"]+|new:\{1C3B4210-F441-11CE-B9EA-00AA006B1A69\})""#).unwrap();
    let re_filedialog = Regex::new(r"(?i)\bApplication\.FileDialog\b").unwrap();
    let re_mergeshapes = Regex::new(r"(?i)\.MergeShapes\b").unwrap();
    let re_name_other = Regex::new(r"(?i)\.(NameOther|NameComplexScript)\b").unwrap();
    let re_export_dot = Regex::new(r#"(?i)\.Export\s+[^,\n]+,\s*"\.(png|jpg|jpeg)""#).unwrap();
    let re_font_color = Regex::new(r"(?i)\.Font\.Color\s*=\s*RGB\s*\(").unwrap();
    let re_err_typo = Regex::new(r"\bErr\.Descriptio(?:nion)?\b").unwrap();
    let re_set_null = Regex::new(r"(?i)\bSet\s+[A-Za-z0-9_.\(\)]+\s*=\s*Null\b").unwrap();
    let re_environ_win = Regex::new(r#"(?i)Environ\$?\s*\(\s*"(?:TEMP|TMP|APPDATA|USERPROFILE)"\s*\)\s*&\s*"\\"#).unwrap();
    let re_explorer = Regex::new(r#"(?i)explorer\.exe"#).unwrap();
    let re_mac_python = Regex::new(r"(?i)/usr/bin/python\b").unwrap();

    for (idx, line) in norm.split('\n').enumerate() {
        let line_no = idx + 1;
        let trimmed = line.trim();
        if trimmed.is_empty() || trimmed.starts_with('\'') {
            continue;
        }

        // Track #If Mac / #If Not Mac conditional compilation blocks
        let lower = trimmed.to_ascii_lowercase();
        if lower.starts_with("#if ") && lower.contains("mac") {
            mac_guard_depth += 1;
            in_mac_else_branch = false;
            continue;
        } else if lower.starts_with("#else") && mac_guard_depth > 0 {
            in_mac_else_branch = true;
            continue;
        } else if lower.starts_with("#end if") && mac_guard_depth > 0 {
            mac_guard_depth -= 1;
            if mac_guard_depth == 0 {
                in_mac_else_branch = false;
            }
            continue;
        }
        let is_mac_guarded = mac_guard_depth > 0 || in_mac_else_branch;

        if re_declare.is_match(line) {
            if !is_mac_guarded {
                diags.push(DiagnosticItem {
                    code: "SHIBA003".into(),
                    severity: "error".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: 1,
                    message: "Win32 Declare 语句未包裹在 `#If Not Mac Then` 中，macOS Office 编译会报错".into(),
                    suggestion: "使用 `#If Mac Then ... #Else ... #End If` 保护 Win32 API 声明".into(),
                    auto_fixable: true,
                });
            } else if !re_ptrsafe.is_match(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA003B".into(),
                    severity: "warning".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: 1,
                    message: "Declare 语句缺少 `PtrSafe`，64 位 Office 下会编译失败".into(),
                    suggestion: "为 64 位 Office 添加 `#If Win64 Then Declare PtrSafe ...` 分支".into(),
                    auto_fixable: false,
                });
            }
        }

        if !is_mac_guarded {
            if let Some(cap) = re_wscript.captures(line) {
                let prog_id = cap.get(1).map(|m| m.as_str()).unwrap_or("ActiveX");
                diags.push(DiagnosticItem {
                    code: "SHIBA004".into(),
                    severity: "error".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: cap.get(0).map(|m| m.start() + 1).unwrap_or(1),
                    message: format!("`CreateObject(\"{}\")` 仅限 Windows，macOS 运行时将抛出 429 错误", prog_id),
                    suggestion: "改用 `mod_ShibaCompat` 跨平台助手（如 Shiba_RegRead / Shiba_GetClipboardText / Shiba_CopyFile）".into(),
                    auto_fixable: false,
                });
            }
            if let Some(m) = re_filedialog.find(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA006".into(),
                    severity: "error".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: m.start() + 1,
                    message: "macOS PowerPoint 不支持 `Application.FileDialog`".into(),
                    suggestion: "替换为 `Shiba_PickSingleFile` / `Shiba_PickMultiFiles` / `Shiba_PickSaveFile`".into(),
                    auto_fixable: false,
                });
            }
            if let Some(m) = re_mergeshapes.find(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA007A".into(),
                    severity: "warning".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: m.start() + 1,
                    message: "macOS PowerPoint 对 `ShapeRange.MergeShapes` 支持不完整".into(),
                    suggestion: "在 `#If Mac Then` 分支中使用 `Application.CommandBars.ExecuteMso \"ShapesSubtract\"` 等效替代".into(),
                    auto_fixable: false,
                });
            }
            if let Some(m) = re_name_other.find(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA007B".into(),
                    severity: "warning".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: m.start() + 1,
                    message: format!("macOS PowerPoint 中访问 `{}` 可能触发运行时错误", m.as_str()),
                    suggestion: "包裹在 `#If Not Mac Then` 条件编译块中".into(),
                    auto_fixable: true,
                });
            }
            if let Some(m) = re_environ_win.find(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA005".into(),
                    severity: "warning".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: m.start() + 1,
                    message: "硬编码 Windows 环境变量与反斜杠路径在 macOS 下无效".into(),
                    suggestion: "使用 `Shiba_TempDir()` / `Shiba_AddInsDir()` / `Shiba_JoinPath()`".into(),
                    auto_fixable: true,
                });
            }
            if let Some(m) = re_explorer.find(line) {
                diags.push(DiagnosticItem {
                    code: "SHIBA005B".into(),
                    severity: "warning".into(),
                    component: component.into(),
                    file_path: file_path.into(),
                    line: line_no,
                    column: m.start() + 1,
                    message: "直接调用 `explorer.exe` 在 macOS 下无法执行".into(),
                    suggestion: "替换为跨平台 `Shiba_RevealInFolder`".into(),
                    auto_fixable: false,
                });
            }
        }

        if let Some(m) = re_export_dot.find(line) {
            diags.push(DiagnosticItem {
                code: "SHIBA007C".into(),
                severity: "error".into(),
                component: component.into(),
                file_path: file_path.into(),
                line: line_no,
                column: m.start() + 1,
                message: "`Slide.Export` 过滤器格式带前导点（如 `\".png\"`）在 macOS PowerPoint 下会报错".into(),
                suggestion: "改为不带点的 `\"PNG\"` / `\"JPG\"`".into(),
                auto_fixable: true,
            });
        }
        // Only PowerPoint's Font.Color is a ColorFormat; in Excel and Word it is a plain number
        if let Some(m) = re_font_color.find(line).filter(|_| host == HostApp::PowerPoint) {
            diags.push(DiagnosticItem {
                code: "SHIBA007D".into(),
                severity: "warning".into(),
                component: component.into(),
                file_path: file_path.into(),
                line: line_no,
                column: m.start() + 1,
                message: "建议显式写作 `.Font.Color.RGB = RGB(...)` 以避免 macOS ColorFormat 默认属性兼容问题".into(),
                suggestion: "替换为 `.Font.Color.RGB = RGB(...)`".into(),
                auto_fixable: true,
            });
        }
        if let Some(m) = re_err_typo.find(line) {
            diags.push(DiagnosticItem {
                code: "SHIBA008".into(),
                severity: "error".into(),
                component: component.into(),
                file_path: file_path.into(),
                line: line_no,
                column: m.start() + 1,
                message: format!("拼写错误 `{}`，运行时将抛出 438 对象不支持该属性", m.as_str()),
                suggestion: "修复为 `Err.Description`".into(),
                auto_fixable: true,
            });
        }
        if let Some(m) = re_set_null.find(line) {
            diags.push(DiagnosticItem {
                code: "SHIBA008B".into(),
                severity: "error".into(),
                component: component.into(),
                file_path: file_path.into(),
                line: line_no,
                column: m.start() + 1,
                message: "`Set obj = Null` 在 VBA 中非法（应为 `Nothing`）".into(),
                suggestion: "修复为 `Set obj = Nothing`".into(),
                auto_fixable: true,
            });
        }
        if let Some(m) = re_mac_python.find(line) {
            diags.push(DiagnosticItem {
                code: "SHIBA009".into(),
                severity: "error".into(),
                component: component.into(),
                file_path: file_path.into(),
                line: line_no,
                column: m.start() + 1,
                message: "macOS 12.3+ 已彻底移除 `/usr/bin/python`，调用会失败".into(),
                suggestion: "移除对系统 Python 2 的调用或改用纯 VBA / AppleScriptTask".into(),
                auto_fixable: false,
            });
        }
    }

    diags
}

/// Applies safe, mechanical Mac-compatibility and syntax autofixes to VBA source text.
pub fn autofix_vba_code(code: &str, host: HostApp) -> (String, usize) {
    let mut out = code.replace("\r\n", "\n").replace('\r', "\n");
    let mut fixes = 0usize;

    let mut pairs: Vec<(&str, &str)> = vec![
        (r"\bErr\.Descriptio(?:nion)?\b", "Err.Description"),
        (r"(?i)(\bSet\s+[A-Za-z0-9_.\(\)]+\s*=\s*)Null\b", "${1}Nothing"),
        (r#"(?i)(\.Export\s+[^,\n]+,\s*)"\.png""#, "${1}\"PNG\""),
        (r#"(?i)(\.Export\s+[^,\n]+,\s*)"\.jpg""#, "${1}\"JPG\""),
        (r#"(?i)Environ\$?\s*\(\s*"Temp"\s*\)\s*&\s*"\\""#, "Shiba_TempDir()"),
        (r#"(?i)Environ\$?\s*\(\s*"appdata"\s*\)\s*&\s*"\\Microsoft\\AddIns\\""#, "Shiba_AddInsDir()"),
    ];

    // Font.Color has no .RGB member in Excel and Word, so this rewrite would break their code
    if host == HostApp::PowerPoint {
        pairs.push((r"(?i)\.Font\.Color\s*=\s*RGB\s*\(", ".Font.Color.RGB = RGB("));
    }

    for (pat, rep) in pairs {
        let re = Regex::new(pat).unwrap();
        let count = re.find_iter(&out).count();
        if count > 0 {
            out = re.replace_all(&out, rep).into_owned();
            fixes += count;
        }
    }

    // Wrap unguarded single-line .NameOther / .NameComplexScript assignments
    let re_name_other = Regex::new(r"(?im)^([^\n]*\.(?:NameOther|NameComplexScript)\s*=[^\n]*)$").unwrap();
    if re_name_other.is_match(&out) && !out.contains("#If Not Mac Then") {
        let cnt = re_name_other.find_iter(&out).count();
        out = re_name_other
            .replace_all(&out, "#If Not Mac Then\n$1\n#End If")
            .into_owned();
        fixes += cnt;
    }

    (out, fixes)
}
