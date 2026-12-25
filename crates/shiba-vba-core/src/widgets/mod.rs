pub mod modernize;
pub mod runtime;

use crate::model::{ActiveXFinding, FormControl, ShibaRuntimeConfig, UserFormLayout};
use regex::Regex;
use serde_json::{json, Value};
use std::collections::BTreeMap;

pub const WIDGET_TAG_PREFIX: &str = "__SHIBA_WIDGET__|";
pub const FLAT_BTN_TAG_PREFIX: &str = "__SHIBABTN|";

/// Inspects a parsed MSForms control (from MS-OFORMS binary) and hydrates it back into a rich
/// Shiba self-drawn widget (`ShibaSlider`, `ShibaListView`, `ShibaProgressBar`, `ShibaSwitch`, `ShibaFlatButton`)
/// whenever our structured `Tag` descriptor or legacy `shs_`/`shlv_` Frame prefix is present!
pub fn hydrate_shiba_widget_from_control(ctrl: &mut FormControl) {
    if ctrl.tag.starts_with(WIDGET_TAG_PREFIX) {
        let rest = &ctrl.tag[WIDGET_TAG_PREFIX.len()..];
        let mut parts = rest.splitn(2, '|');
        let kind = parts.next().unwrap_or("");
        let kv_str = parts.next().unwrap_or("");
        let mut props = BTreeMap::new();
        let mut logical_name = String::new();

        for pair in kv_str.split(';') {
            if let Some((k, v)) = pair.split_once('=') {
                let key = k.trim();
                let val = v.trim();
                if key == "name" {
                    logical_name = val.to_string();
                } else if let Ok(n) = val.parse::<i64>() {
                    props.insert(key.to_string(), json!(n));
                } else if val.eq_ignore_ascii_case("true") || val.eq_ignore_ascii_case("false") {
                    props.insert(key.to_string(), json!(val.eq_ignore_ascii_case("true")));
                } else {
                    props.insert(key.to_string(), json!(val));
                }
            }
        }

        let mapped_type = match kind {
            "Slider" | "ShibaSlider" => "ShibaSlider",
            "ListView" | "ShibaListView" => "ShibaListView",
            "ProgressBar" | "ShibaProgressBar" => "ShibaProgressBar",
            "Switch" | "ShibaSwitch" => "ShibaSwitch",
            "FlatButton" | "ShibaFlatButton" => "ShibaFlatButton",
            _ => return,
        };
        ctrl.control_type = mapped_type.into();
        if !logical_name.is_empty() {
            ctrl.name = logical_name;
        }
        ctrl.widget_props = props;
        return;
    }

    // Also recognize XiaoWanPPT's already-converted controls (`shs_<Name>`, `shlv_<Name>`, `__SHIBABTN|`)
    if ctrl.control_type == "Frame" {
        let lower = ctrl.name.to_ascii_lowercase();
        if lower.starts_with("shs_") && ctrl.name.len() > 4 {
            ctrl.name = ctrl.name[4..].to_string();
            ctrl.control_type = "ShibaSlider".into();
            ctrl.widget_props.entry("min".into()).or_insert_with(|| json!(0));
            ctrl.widget_props.entry("max".into()).or_insert_with(|| json!(100));
            ctrl.widget_props.entry("value".into()).or_insert_with(|| json!(50));
        } else if lower.starts_with("shlv_") && ctrl.name.len() > 5 {
            ctrl.name = ctrl.name[5..].to_string();
            ctrl.control_type = "ShibaListView".into();
            ctrl.widget_props.entry("columns".into()).or_insert_with(|| json!("列1:80,列2:140"));
        } else if lower.starts_with("shpb_") && ctrl.name.len() > 5 {
            ctrl.name = ctrl.name[5..].to_string();
            ctrl.control_type = "ShibaProgressBar".into();
            ctrl.widget_props.entry("min".into()).or_insert_with(|| json!(0));
            ctrl.widget_props.entry("max".into()).or_insert_with(|| json!(100));
            ctrl.widget_props.entry("value".into()).or_insert_with(|| json!(40));
            ctrl.widget_props.entry("showText".into()).or_insert_with(|| json!(true));
        } else if lower.starts_with("shsw_") && ctrl.name.len() > 5 {
            ctrl.name = ctrl.name[5..].to_string();
            ctrl.control_type = "ShibaSwitch".into();
            ctrl.widget_props.entry("value".into()).or_insert_with(|| json!(false));
        }
    } else if ctrl.control_type == "Label" && ctrl.tag.starts_with(FLAT_BTN_TAG_PREFIX) {
        ctrl.control_type = "ShibaFlatButton".into();
    }
}

/// Lowers any Shiba cross-platform self-drawn widget (`ShibaSlider`, `ShibaListView`, `ShibaProgressBar`,
/// `ShibaSwitch`, `ShibaFlatButton`) into a 100% pure MSForms control (`Frame` or `Label`) with structured Tag
/// metadata so MS-OFORMS binary serialization emits ZERO ActiveX controls!
pub fn lower_control_to_pure_msforms(ctrl: &FormControl) -> FormControl {
    let mut out = ctrl.clone();
    out.children = ctrl
        .children
        .iter()
        .map(lower_control_to_pure_msforms)
        .collect();

    match ctrl.control_type.as_str() {
        "ShibaSlider" => {
            let min = prop_i64(&ctrl.widget_props, "min", 0);
            let max = prop_i64(&ctrl.widget_props, "max", 100);
            let val = prop_i64(&ctrl.widget_props, "value", 0);
            let small = prop_i64(&ctrl.widget_props, "smallChange", 1);
            let large = prop_i64(&ctrl.widget_props, "largeChange", 10);
            out.control_type = "Frame".into();
            out.name = format!("shs_{}", ctrl.name);
            out.caption = String::new();
            out.border_style = 0;
            out.special_effect = 0;
            out.tag = format!(
                "{}Slider|name={};min={};max={};value={};smallChange={};largeChange={}",
                WIDGET_TAG_PREFIX, ctrl.name, min, max, val, small, large
            );
            out.children.clear();
        }
        "ShibaListView" => {
            let cols = prop_str(&ctrl.widget_props, "columns", "列1:80,列2:140");
            let chk = prop_bool(&ctrl.widget_props, "checkboxes", false);
            out.control_type = "Frame".into();
            out.name = format!("shlv_{}", ctrl.name);
            out.caption = String::new();
            out.border_style = 1;
            out.special_effect = 0;
            out.tag = format!(
                "{}ListView|name={};columns={};checkboxes={}",
                WIDGET_TAG_PREFIX, ctrl.name, cols, chk
            );
            out.children.clear();
        }
        "ShibaProgressBar" => {
            let min = prop_i64(&ctrl.widget_props, "min", 0);
            let max = prop_i64(&ctrl.widget_props, "max", 100);
            let val = prop_i64(&ctrl.widget_props, "value", 0);
            let show_text = prop_bool(&ctrl.widget_props, "showText", true);
            out.control_type = "Frame".into();
            out.name = format!("shpb_{}", ctrl.name);
            out.caption = String::new();
            out.border_style = 0;
            out.special_effect = 0;
            out.tag = format!(
                "{}ProgressBar|name={};min={};max={};value={};showText={}",
                WIDGET_TAG_PREFIX, ctrl.name, min, max, val, show_text
            );
            out.children.clear();
        }
        "ShibaSwitch" => {
            let val = prop_bool(&ctrl.widget_props, "value", false);
            out.control_type = "Frame".into();
            out.name = format!("shsw_{}", ctrl.name);
            out.caption = String::new();
            out.border_style = 0;
            out.special_effect = 0;
            out.tag = format!(
                "{}Switch|name={};value={};caption={}",
                WIDGET_TAG_PREFIX,
                ctrl.name,
                val,
                ctrl.caption.replace(';', ",")
            );
            out.children.clear();
        }
        "ShibaFlatButton" => {
            out.control_type = "Label".into();
            out.back_style = 1;
            out.border_style = 1;
            out.special_effect = 0;
            out.text_align = "center".into();
            if !out.tag.starts_with(FLAT_BTN_TAG_PREFIX) {
                let role = prop_str(&ctrl.widget_props, "role", "secondary");
                out.tag = format!("{}{}", FLAT_BTN_TAG_PREFIX, role);
            }
        }
        _ => {}
    }

    out
}

/// Collects all legacy Windows ActiveX controls inside a form layout recursively.
pub fn scan_activex_in_form(layout: &UserFormLayout) -> Vec<ActiveXFinding> {
    let mut findings = Vec::new();
    fn visit(form_name: &str, controls: &[FormControl], out: &mut Vec<ActiveXFinding>) {
        for c in controls {
            if c.control_type == "ActiveX" {
                if let Some(ref ax) = c.activex_info {
                    out.push(ActiveXFinding {
                        form_name: form_name.to_string(),
                        control_name: c.name.clone(),
                        clsid: ax.clsid.clone(),
                        prog_id: ax.prog_id.clone(),
                        friendly_name: ax.friendly_name.clone(),
                        suggested_widget: ax.suggested_widget.clone(),
                        left: c.left,
                        top: c.top,
                        width: c.width,
                        height: c.height,
                        extracted_props: ax.extracted_props.clone(),
                    });
                }
            }
            visit(form_name, &c.children, out);
        }
    }
    visit(&layout.name, &layout.controls, &mut findings);
    findings
}

/// Automatically converts every ActiveX control inside a `UserFormLayout` into its pure-MSForms
/// Shiba cross-platform replacement (`ShibaSlider`, `ShibaListView`, `ShibaProgressBar`, etc.) in-place!
/// Returns the number of controls migrated.
pub fn migrate_activex_in_form(layout: &mut UserFormLayout) -> usize {
    fn visit(controls: &mut [FormControl]) -> usize {
        let mut count = 0;
        for c in controls.iter_mut() {
            if c.control_type == "ActiveX" {
                let suggested = c
                    .activex_info
                    .as_ref()
                    .and_then(|a| a.suggested_widget.clone());
                let extracted = c
                    .activex_info
                    .as_ref()
                    .map(|a| a.extracted_props.clone())
                    .unwrap_or_default();

                if let Some(target_widget) = suggested {
                    c.control_type = target_widget.clone();
                    c.activex_info = None;
                    match target_widget.as_str() {
                        "ShibaSlider" => {
                            c.widget_props.insert(
                                "min".into(),
                                extracted.get("min").cloned().unwrap_or_else(|| json!(0)),
                            );
                            c.widget_props.insert(
                                "max".into(),
                                extracted.get("max").cloned().unwrap_or_else(|| json!(100)),
                            );
                            c.widget_props.insert(
                                "value".into(),
                                extracted.get("value").cloned().unwrap_or_else(|| json!(0)),
                            );
                            c.widget_props.insert("smallChange".into(), json!(1));
                            c.widget_props.insert("largeChange".into(), json!(10));
                        }
                        "ShibaListView" => {
                            c.widget_props.insert("columns".into(), json!("列1:80,列2:160"));
                            c.widget_props.insert("checkboxes".into(), json!(false));
                        }
                        "ShibaProgressBar" => {
                            c.widget_props.insert("min".into(), json!(0));
                            c.widget_props.insert("max".into(), json!(100));
                            c.widget_props.insert("value".into(), json!(0));
                            c.widget_props.insert("showText".into(), json!(true));
                        }
                        _ => {}
                    }
                    count += 1;
                }
            }
            count += visit(&mut c.children);
        }
        count
    }
    visit(&mut layout.controls)
}

#[derive(Debug, Default, Clone)]
pub struct FormWidgetUsage {
    pub need_ui: bool,
    pub need_slider: bool,
    pub need_listview: bool,
    pub need_progressbar: bool,
    pub need_switch: bool,
    pub before_attach: Option<String>,
    pub decls: Vec<String>,
    pub inits: Vec<String>,
    /// `(control, event)` pairs the self-drawn skins must raise on behalf of the native control.
    pub events: Vec<(String, &'static str)>,
}

/// Analyzes a `UserFormLayout` and computes the exact `WithEvents` declarations and `UserForm_Initialize`
/// bindings needed to wire all Shiba self-drawn widgets and flat theming automatically at compile time!
pub fn analyze_form_widgets(
    layout: &UserFormLayout,
    runtime_cfg: &ShibaRuntimeConfig,
) -> FormWidgetUsage {
    let mut usage = FormWidgetUsage {
        need_ui: runtime_cfg.flat_ui,
        before_attach: runtime_cfg.before_attach.clone(),
        ..Default::default()
    };

    fn walk(controls: &[FormControl], u: &mut FormWidgetUsage) {
        for c in controls {
            match c.control_type.as_str() {
                "ShibaSlider" => {
                    u.need_ui = true;
                    u.need_slider = true;
                    let min = prop_i64(&c.widget_props, "min", 0);
                    let max = prop_i64(&c.widget_props, "max", 100);
                    let val = prop_i64(&c.widget_props, "value", 0);
                    u.decls.push(format!(
                        "Public WithEvents {} As cls_ShibaSlider ' [ShibaIDE]",
                        c.name
                    ));
                    u.inits.push(format!(
                        "    Set {} = ShibaUI_CreateSlider(Me.shs_{}, {}, {}, {}, \"{}\") ' [ShibaIDE]",
                        c.name, c.name, min, max, val, c.name
                    ));
                }
                "ShibaListView" => {
                    u.need_ui = true;
                    u.need_listview = true;
                    u.decls.push(format!(
                        "Public WithEvents {} As cls_ShibaListView ' [ShibaIDE]",
                        c.name
                    ));
                    u.inits.push(format!(
                        "    Set {} = ShibaUI_CreateListView(Me.shlv_{}) ' [ShibaIDE]",
                        c.name, c.name
                    ));
                }
                "ShibaProgressBar" => {
                    u.need_ui = true;
                    u.need_progressbar = true;
                    let min = prop_i64(&c.widget_props, "min", 0);
                    let max = prop_i64(&c.widget_props, "max", 100);
                    let val = prop_i64(&c.widget_props, "value", 0);
                    let show_txt = prop_bool(&c.widget_props, "showText", true);
                    u.decls.push(format!(
                        "Public WithEvents {} As cls_ShibaProgressBar ' [ShibaIDE]",
                        c.name
                    ));
                    u.inits.push(format!(
                        "    Set {} = ShibaUI_CreateProgressBar(Me.shpb_{}, {}, {}, {}, {}, \"{}\") ' [ShibaIDE]",
                        c.name,
                        c.name,
                        min,
                        max,
                        val,
                        if show_txt { "True" } else { "False" },
                        c.name
                    ));
                }
                "ShibaSwitch" => {
                    u.need_ui = true;
                    u.need_switch = true;
                    let val = prop_bool(&c.widget_props, "value", false);
                    let cap = c.caption.replace('"', "\"\"");
                    u.decls.push(format!(
                        "Public WithEvents {} As cls_ShibaSwitch ' [ShibaIDE]",
                        c.name
                    ));
                    u.inits.push(format!(
                        "    Set {} = ShibaUI_CreateSwitch(Me.shsw_{}, {}, \"{}\", \"{}\") ' [ShibaIDE]",
                        c.name,
                        c.name,
                        if val { "True" } else { "False" },
                        cap,
                        c.name
                    ));
                }
                "ShibaFlatButton" => {
                    u.need_ui = true;
                    u.events.push((c.name.clone(), "Click"));
                }
                "SpinButton" => {
                    u.events.push((c.name.clone(), "SpinUp"));
                    u.events.push((c.name.clone(), "SpinDown"));
                }
                "ScrollBar" => u.events.push((c.name.clone(), "Scroll")),
                "ListBox" => u.events.push((c.name.clone(), "DblClick")),
                _ => {}
            }
            walk(&c.children, u);
        }
    }

    walk(&layout.controls, &mut usage);
    usage
}

/// Weaves ShibaIDE auto-generated widget declarations & `UserForm_Initialize` bindings into a UserForm's
/// VBA code at compile time (idempotent — skips any binding already manually present in the source!).
pub fn weave_form_widget_bindings(code: &str, usage: &FormWidgetUsage) -> String {
    if !usage.need_ui && usage.decls.is_empty() && usage.inits.is_empty() {
        return code.to_string();
    }

    let mut out = code.replace("\r\n", "\n").replace('\r', "\n");

    // Helper: check if a token appears on any non-comment code line
    let has_code_token = |src: &str, token: &str| -> bool {
        src.lines().any(|line| {
            let trimmed = line.trim_start();
            !trimmed.starts_with('\'') && trimmed.contains(token)
        })
    };

    // 1. Insert missing declarations after Option statements
    let mut decls_to_add = Vec::new();
    if usage.need_ui && !has_code_token(&out, "mShibaUI") {
        decls_to_add.push("Private mShibaUI As cls_ShibaFormHost ' [ShibaIDE]".to_string());
    }
    for d in &usage.decls {
        // Extract variable name from `Public WithEvents <name> As ...`
        if let Some(var_name) = d.split_whitespace().nth(2) {
            let re = Regex::new(&format!(r"(?i)^\s*(?:Public|Private)?\s*WithEvents\s+{}\b", regex::escape(var_name))).unwrap();
            if !out.lines().any(|l| re.is_match(l)) {
                decls_to_add.push(d.clone());
            }
        }
    }
    if !decls_to_add.is_empty() {
        out = insert_after_options(&out, &decls_to_add.join("\n"));
    }

    // 2. Insert missing initialization calls inside UserForm_Initialize
    let mut inits_to_add = Vec::new();
    if usage.need_ui && !has_code_token(&out, "ShibaUI_Attach") {
        if let Some(hook) = &usage.before_attach {
            inits_to_add.push(format!("    {} Me ' [ShibaIDE]", hook));
        }
        inits_to_add.push("    Set mShibaUI = ShibaUI_Attach(Me) ' [ShibaIDE]".to_string());
    }
    for init_line in &usage.inits {
        if let Some(var_name) = init_line.split_whitespace().nth(1) {
            let marker = format!("Set {} =", var_name);
            if !has_code_token(&out, &marker) {
                inits_to_add.push(init_line.clone());
            }
        }
    }
    if !inits_to_add.is_empty() {
        let block = inits_to_add.join("\n");
        let init_re =
            Regex::new(r"(?im)(^\s*(?:Private|Public)?\s*Sub\s+UserForm_Initialize\s*\([^\n]*\))")
                .unwrap();
        if init_re.is_match(&out) {
            out = init_re
                .replace(&out, format!("$1\n{}", block))
                .into_owned();
        } else {
            out.push_str(&format!("\n\nPrivate Sub UserForm_Initialize()\n{}\nEnd Sub\n", block));
        }
    }

    // 3. Ensure hover reset handler when flat UI is active
    if usage.need_ui && !out.contains("ShibaUI_ResetHover") {
        let mm_re =
            Regex::new(r"(?im)(^\s*(?:Private|Public)?\s*Sub\s+UserForm_MouseMove\s*\([^\n]*\))")
                .unwrap();
        if mm_re.is_match(&out) {
            out = mm_re
                .replace(&out, "$1\n    ShibaUI_ResetHover Me ' [ShibaIDE]")
                .into_owned();
        } else {
            out.push_str(
                "\n\nPrivate Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)\n    ShibaUI_ResetHover Me ' [ShibaIDE]\nEnd Sub\n",
            );
        }
    }

    // 3b. Code after `ShibaUI_Attach` (filling lists, disabling controls) runs before the first display:
    //     let the skins catch up when the form is activated.
    if usage.need_ui && !has_code_token(&out, "ShibaUI_FirstPaint Me ' [ShibaIDE]") {
        let act_re = Regex::new(r"(?im)(^\s*(?:Private|Public)?\s*Sub\s+UserForm_Activate\s*\([^\n]*\))").unwrap();
        if act_re.is_match(&out) {
            out = act_re
                .replace(&out, "$1\n    ShibaUI_FirstPaint Me ' [ShibaIDE]")
                .into_owned();
        } else {
            out.push_str("\n\nPrivate Sub UserForm_Activate()\n    ShibaUI_FirstPaint Me ' [ShibaIDE]\nEnd Sub\n");
        }
    }

    // 4. Event forwarder: setting `Value` from code never raises SpinUp / SpinDown / Scroll, and a rapid
    //    second click on a Label only raises DblClick, so the skins call the form's own handlers through this.
    if usage.need_ui && !out.contains("ShibaUI_RaiseEvent") {
        let mut arms = String::new();
        for (ctrl, evt) in &usage.events {
            let re = Regex::new(&format!(
                r"(?im)^\s*(?:Private\s+|Public\s+)?Sub\s+({}_{})\s*\({}\)",
                regex::escape(ctrl),
                evt,
                if *evt == "DblClick" { r"[^)\n]+" } else { r"\s*" }
            ))
            .unwrap();
            if let Some(m) = re.captures(&out) {
                arms.push_str(&format!(
                    "        Case \"{}\": {}{} ' [ShibaIDE]\n",
                    m[1].to_lowercase(),
                    &m[1],
                    if *evt == "DblClick" { " Nothing" } else { "" }
                ));
            }
        }
        if !arms.is_empty() {
            out.push_str(&format!(
                "\n\nPublic Function ShibaUI_RaiseEvent(ByVal evt As String) As Boolean ' [ShibaIDE]\n    ShibaUI_RaiseEvent = True ' [ShibaIDE]\n    Select Case LCase$(evt) ' [ShibaIDE]\n{}    End Select ' [ShibaIDE]\nEnd Function ' [ShibaIDE]\n",
                arms
            ));
        }
    }

    out
}

fn insert_after_options(code: &str, block: &str) -> String {
    let lines: Vec<&str> = code.split('\n').collect();
    let mut insert_at = 0usize;
    let opt_re = Regex::new(r"(?i)^Option\s+").unwrap();
    for (i, line) in lines.iter().enumerate() {
        let t = line.trim();
        if opt_re.is_match(t) {
            insert_at = i + 1;
        } else if !t.is_empty() && !t.starts_with('\'') {
            break;
        }
    }
    let mut res = Vec::with_capacity(lines.len() + 8);
    res.extend_from_slice(&lines[..insert_at]);
    res.push(block);
    res.extend_from_slice(&lines[insert_at..]);
    res.join("\n")
}

fn prop_i64(map: &BTreeMap<String, Value>, key: &str, default: i64) -> i64 {
    map.get(key)
        .and_then(|v| v.as_i64().or_else(|| v.as_f64().map(|f| f as i64)))
        .unwrap_or(default)
}

fn prop_bool(map: &BTreeMap<String, Value>, key: &str, default: bool) -> bool {
    map.get(key).and_then(|v| v.as_bool()).unwrap_or(default)
}

fn prop_str<'a>(map: &'a BTreeMap<String, Value>, key: &str, default: &'a str) -> &'a str {
    map.get(key).and_then(|v| v.as_str()).unwrap_or(default)
}
