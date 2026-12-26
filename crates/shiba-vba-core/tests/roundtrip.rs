use shiba_vba_core::model::HostApp;
use shiba_vba_core::{ooxml, ovba, widgets, workspace};
use std::path::Path;

#[test]
fn init_build_and_roundtrip_pure_source_project() {
    let tmp = std::env::temp_dir().join(format!("shiba_test_init_{}", uuid::Uuid::new_v4().simple()));
    let ws = workspace::sync::init_new_workspace(&tmp, "ShibaOfficialShowcase", HostApp::PowerPoint).unwrap();
    assert_eq!(ws.manifest.name, "ShibaOfficialShowcase");

    // Official showcase template must pass Mac compatibility linter with ZERO errors & warnings!
    assert!(
        ws.diagnostics.is_empty(),
        "Expected 0 diagnostics in official showcase template, got: {:?}",
        ws.diagnostics
    );
    assert!(ws.activex_findings.is_empty(), "Expected 0 ActiveX controls in official showcase");

    // All 11 components present (1 showcase form + 1 entry module + 8 common VBA libraries + 1 timer class)
    for expected in [
        "frm_ShibaStudio",
        "mod_Main",
        "mod_LibPptShape",
        "mod_LibPptText",
        "mod_LibColor",
        "mod_LibString",
        "mod_LibArray",
        "mod_LibFileIO",
        "mod_LibJson",
        "mod_LibHttp",
        "cls_ShibaTimer",
    ] {
        assert!(
            ws.components.iter().any(|c| c.name == expected),
            "Missing expected showcase component: {}",
            expected
        );
    }

    let report = workspace::build::build_workspace(&tmp, None).unwrap();
    assert!(report.success);
    assert_eq!(report.outputs.len(), 2); // dev.pptm + addin.ppam
    // Showcase uses ALL 4 Shiba self-drawn widgets, so all runtime classes must be injected!
    for rt in [
        "mod_ShibaUI",
        "cls_ShibaSlider",
        "cls_ShibaSwitch",
        "cls_ShibaProgressBar",
        "cls_ShibaListView",
    ] {
        assert!(
            report.injected_runtime_components.iter().any(|n| n == rt),
            "Expected runtime component {} to be injected",
            rt
        );
    }

    // Re-read compiled .pptm and verify MS-OVBA + MS-OFORMS round-trip!
    let pptm_path = Path::new(&report.outputs[0]);
    let insp = ooxml::inspect_package(pptm_path).unwrap();
    assert!(insp.has_custom_ui);
    let vba = insp.vba_project_bytes.as_deref().unwrap();
    let parsed = ovba::codec::read_vba_project(vba, insp.host, insp.has_custom_ui, false).unwrap();

    // Zero Windows-only references
    assert!(parsed.references.iter().all(|r| !r.is_windows_only));

    let frm = parsed.components.iter().find(|c| c.name == "frm_ShibaStudio").unwrap();
    // Auto-woven bindings present in compiled code for all 4 widget types
    assert!(frm.code.contains("WithEvents sdrOpacity As cls_ShibaSlider"));
    assert!(frm.code.contains("WithEvents sdrCornerRadius As cls_ShibaSlider"));
    assert!(frm.code.contains("WithEvents pbBuildTask As cls_ShibaProgressBar"));
    assert!(frm.code.contains("WithEvents swLivePreview As cls_ShibaSwitch"));
    assert!(frm.code.contains("WithEvents lvLayers As cls_ShibaListView"));
    assert!(frm.code.contains("ShibaUI_CreateSlider"));
    assert!(frm.code.contains("ShibaUI_CreateListView"));
    assert!(frm.code.contains("ShibaUI_CreateProgressBar"));
    assert!(frm.code.contains("ShibaUI_CreateSwitch"));

    // MS-OFORMS layout round-tripped and re-hydrated recursively across nested Frame & MultiPage!
    let layout = frm.form_layout.as_ref().unwrap();
    assert!((layout.width - 740.0).abs() < 2.0);
    assert!((layout.height - 520.0).abs() < 2.0);

    fn collect_types(ctrls: &[shiba_vba_core::model::FormControl], out: &mut std::collections::HashSet<String>) {
        for c in ctrls {
            out.insert(c.control_type.clone());
            collect_types(&c.children, out);
        }
    }
    let mut found_types = std::collections::HashSet::new();
    collect_types(&layout.controls, &mut found_types);
    for ctrl_type in [
        "ShibaSlider",
        "ShibaListView",
        "ShibaProgressBar",
        "ShibaSwitch",
        "ShibaFlatButton",
        "Label",
        "TextBox",
        "CommandButton",
        "ToggleButton",
        "CheckBox",
        "OptionButton",
        "ComboBox",
        "ListBox",
        "Frame",
        "MultiPage",
        "TabStrip",
        "SpinButton",
        "ScrollBar",
        "Image",
    ] {
        assert!(
            found_types.contains(ctrl_type),
            "Expected control type {} after MS-OFORMS roundtrip, found: {:?}",
            ctrl_type,
            found_types
        );
    }

    let _ = std::fs::remove_dir_all(&tmp);
}

#[test]
fn real_xiaowanppt_unpack_migrate_and_rebuild() {
    let sample = Path::new(r"D:\Code\xiaowanppt\小顽简报 2027-1.pptm");
    if !sample.exists() {
        return;
    }

    let tmp = std::env::temp_dir().join(format!("shiba_test_xw_{}", uuid::Uuid::new_v4().simple()));
    let opts = workspace::unpack::UnpackOptions {
        auto_migrate_activex: true,
        extract_ribbon_images: false,
    };
    let unpack = workspace::unpack::unpack_package_to_workspace(sample, &tmp, &opts).unwrap();
    println!(
        "XiaoWan unpack: mods={}, cls={}, forms={}, activex_detected={}, migrated={}",
        unpack.modules_written,
        unpack.classes_written,
        unpack.forms_written,
        unpack.activex_detected.len(),
        unpack.activex_migrated
    );
    assert!(unpack.forms_written > 20);
    assert!(unpack.activex_detected.len() >= 30, "Expected >=30 ActiveX controls detected, got {}", unpack.activex_detected.len());
    assert!(unpack.activex_migrated >= 30);

    // Rebuild completely offline without Office COM!
    let build = workspace::build::build_workspace(&tmp, Some("dev")).unwrap();
    assert!(build.success);
    assert_eq!(build.outputs.len(), 1);

    // Verify zero ActiveX and zero Windows-only references in rebuilt package
    let out_insp = ooxml::inspect_package(Path::new(&build.outputs[0])).unwrap();
    let out_proj = ovba::codec::read_vba_project(
        out_insp.vba_project_bytes.as_deref().unwrap(),
        out_insp.host,
        out_insp.has_custom_ui,
        false,
    )
    .unwrap();
    assert!(out_proj.references.iter().all(|r| !r.is_windows_only));
    let remaining_ax: usize = out_proj
        .components
        .iter()
        .filter_map(|c| c.form_layout.as_ref())
        .map(|l| widgets::scan_activex_in_form(l).len())
        .sum();
    assert_eq!(remaining_ax, 0, "Expected 0 ActiveX controls after rebuild");

    let _ = std::fs::remove_dir_all(&tmp);
}

#[test]
fn real_xiaowanppt_ribbon_svg_cross_platform_render() {
    let svg = Path::new(r"D:\Code\xiaowanppt\RibbonIcons\ribbon-icons.svg");
    let map = Path::new(r"D:\Code\xiaowanppt\RibbonIcons\icon-map.json");
    if !svg.exists() {
        return;
    }
    let rendered = shiba_vba_core::ribbon::render_ribbon_icons_from_svg(
        svg,
        Some(map),
        "neutral",
        None,
        None,
    )
    .unwrap();
    println!("Cross-platform resvg rendered {} Ribbon PNG icons!", rendered.len());
    assert!(rendered.len() >= 100, "Expected >=100 rendered icons, got {}", rendered.len());
    // Verify valid PNG magic header on every icon
    for (name, bytes) in &rendered {
        assert!(
            bytes.len() > 8 && bytes[0..4] == [0x89, 0x50, 0x4E, 0x47],
            "Invalid PNG generated for {}",
            name
        );
    }
}

#[test]
fn modernize_legacy_win95_form_and_runtime_auto_theme() {
    use shiba_vba_core::model::{ActiveXControlInfo, FormControl, UserFormLayout};
    use shiba_vba_core::widgets::modernize::{modernize_form_layout, ModernizeOptions};
    use std::collections::BTreeMap;

    let make_ctrl = |name: &str, ty: &str| FormControl {
        name: name.into(),
        control_type: ty.into(),
        id: 1,
        left: 10.0,
        top: 10.0,
        width: 80.0,
        height: 24.0,
        caption: String::new(),
        value: String::new(),
        back_color: "#F0F0F0".into(),
        fore_color: "#000000".into(),
        border_color: String::new(),
        back_style: 1,
        border_style: 0,
        special_effect: 2,
        text_align: "left".into(),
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
        font_name: "宋体".into(),
        font_size: 8.0,
        font_bold: false,
        font_italic: false,
        font_underline: false,
        picture_data_url: String::new(),
        picture_asset: String::new(),
        tab_captions: vec![],
        active_tab_index: 0,
        widget_props: BTreeMap::new(),
        activex_info: None,
        children: vec![],
    };

    let mut banner = make_ctrl("lblBanner", "Label");
    banner.back_color = "#0078D7".into();

    let mut btn_ok = make_ctrl("cmdOK", "CommandButton");
    btn_ok.caption = "确定执行".into();

    let mut btn_del = make_ctrl("cmdDelete", "CommandButton");
    btn_del.caption = "删除项".into();

    let mut btn_cancel = make_ctrl("cmdCancel", "CommandButton");
    btn_cancel.caption = "取消".into();

    let mut txt = make_ctrl("txtTitle", "TextBox");
    txt.back_color = "#FFFFFF".into();

    let mut chk = make_ctrl("chkEnable", "CheckBox");
    chk.caption = "启用选项".into();

    let mut spn = make_ctrl("spnCount", "SpinButton");
    spn.width = 18.0;

    let mut ax_slider = make_ctrl("sldOpacity", "ActiveX");
    ax_slider.activex_info = Some(ActiveXControlInfo {
        clsid: "{F08DF954-8592-11D1-B16A-00C0F0283628}".into(),
        prog_id: "MSComctlLib.Slider.2".into(),
        friendly_name: "Microsoft Slider Control 6.0".into(),
        suggested_widget: Some("ShibaSlider".into()),
        extracted_props: BTreeMap::new(),
    });

    let mut fra = make_ctrl("fraGroup", "Frame");
    fra.caption = "参数设置".into();
    fra.back_color = "#D4D0C8".into();
    fra.children = vec![txt, chk, spn];

    let mut layout = UserFormLayout {
        name: "frm_LegacyDemo".into(),
        caption: "旧版窗体".into(),
        width: 360.0,
        height: 240.0,
        back_color: "#F0F0F0".into(),
        fore_color: "#000000".into(),
        font_name: "宋体".into(),
        font_size: 8.0,
        source: "binary".into(),
        warning: String::new(),
        controls: vec![banner, fra, ax_slider, btn_ok, btn_del, btn_cancel],
    };

    // 1. Modernize with auto theme (follows PowerPoint light/dark at runtime)
    let mut light_auto = layout.clone();
    let rep = modernize_form_layout(&mut light_auto, &ModernizeOptions::default());
    assert_eq!(rep.forms_modernized, 1);
    assert_eq!(rep.activex_migrated, 1);
    assert_eq!(rep.buttons_converted, 3);
    assert_eq!(rep.theme_mode, "auto");
    assert_eq!(light_auto.back_color, "#FAFAFA");
    assert_eq!(light_auto.font_name, "Microsoft YaHei UI");
    assert_eq!(light_auto.controls[0].back_color, "#F4F4F5");
    assert_eq!(light_auto.controls[1].back_color, "#FFFFFF");
    assert_eq!(light_auto.controls[1].special_effect, 0);
    assert_eq!(light_auto.controls[2].control_type, "ShibaSlider");
    assert_eq!(light_auto.controls[3].control_type, "ShibaFlatButton");
    assert_eq!(light_auto.controls[3].tag, "__SHIBABTN|primary");
    assert_eq!(light_auto.controls[3].back_color, "#E39123");
    assert_eq!(light_auto.controls[4].tag, "__SHIBABTN|danger");
    assert_eq!(light_auto.controls[5].tag, "__SHIBABTN|secondary");

    // 2. Modernize with fixed dark theme
    let rep_dark = modernize_form_layout(
        &mut layout,
        &ModernizeOptions {
            theme: "dark".into(),
            ..Default::default()
        },
    );
    assert_eq!(rep_dark.theme_mode, "dark");
    assert_eq!(layout.back_color, "#1C1C1F");
    assert_eq!(layout.fore_color, "#F4F4F6");
    assert_eq!(layout.controls[1].back_color, "#26262A");

    // 3. Verify runtime tree-shaker includes cls_ShibaListRow & substitutes theme mode cleanly
    let assets = widgets::runtime::select_required_runtime_assets(
        true,
        true,
        true,
        true,
        true,
        true,
        "auto",
    );
    assert!(assets.iter().any(|(n, _, _)| n == "cls_ShibaListRow"));
    let ui_src = assets
        .iter()
        .find(|(n, _, _)| n == "mod_ShibaUI")
        .map(|(_, _, s)| s.as_str())
        .unwrap();
    assert!(ui_src.contains("Public Const SHIBA_THEME_MODE As String = \"auto\""));
    assert!(ui_src.contains("ShibaUI_DetectHostThemeIsDark"));
}

fn read_components(package: &str) -> Vec<shiba_vba_core::model::VbaComponent> {
    let insp = ooxml::inspect_package(Path::new(package)).unwrap();
    ovba::codec::read_vba_project(insp.vba_project_bytes.as_deref().unwrap(), insp.host, insp.has_custom_ui, false)
        .unwrap()
        .components
}

#[test]
fn sync_from_unmodified_package_changes_nothing() {
    let tmp = std::env::temp_dir().join(format!("shiba_test_sync_{}", uuid::Uuid::new_v4().simple()));
    workspace::sync::init_new_workspace(&tmp, "Sync", HostApp::PowerPoint).unwrap();
    std::fs::write(
        tmp.join("src/modules/mod_Chars.bas"),
        "Option Explicit\n' ✓ note\nPrivate Const MARK As String = \"✓\"\nPublic Sub T()\n    MsgBox \"完成 ✓\"\nEnd Sub\n",
    )
    .unwrap();

    let report = workspace::build::build_workspace(&tmp, Some("dev")).unwrap();
    assert_eq!(report.warnings.len(), 1, "{:?}", report.warnings);
    assert!(report.warnings[0].contains("mod_Chars.bas") && report.warnings[0].contains("第 3 行"));

    let comps = read_components(&report.outputs[0]);
    assert!(comps.iter().all(|c| !c.code.contains("&#")));
    let module = comps.iter().find(|c| c.name == "mod_Chars").unwrap();
    assert!(module.code.contains("MsgBox (\"完成 \" & ChrW(10003))"));
    let form = comps.iter().find(|c| c.name == "frm_ShibaStudio").unwrap();
    assert!(form.code.contains("(ChrW(10003) & \" 紧凑模式已开启\")"));

    let changed = workspace::sync::sync_from_package(Path::new(&report.outputs[0]), &tmp).unwrap();
    assert!(changed.is_empty(), "unexpected changes: {:?}", changed);
    let _ = std::fs::remove_dir_all(&tmp);
}

#[test]
fn stripping_woven_code_keeps_user_edits() {
    let mut usage = widgets::FormWidgetUsage { need_ui: true, ..Default::default() };
    usage.events.push(("btnOk".into(), "Click"));

    // Handlers the user already has, including an empty one, survive; generated ones disappear
    let src = "Option Explicit\n\nPrivate Sub UserForm_Activate()\nEnd Sub\n\nPrivate Sub btnOk_Click()\n    Beep\nEnd Sub\n";
    let woven = widgets::weave_form_widget_bindings(src, &usage);
    assert!(woven.contains("ShibaUI_RaiseEvent") && woven.contains("UserForm_MouseMove"));
    assert_eq!(widgets::strip_woven_bindings(&woven, src), src);

    // Edits made in Office are kept, even inside a generated handler
    let edited = woven
        .replace("    Beep", "    Beep\n    Beep")
        .replace("    ShibaUI_ResetHover Me ' [ShibaIDE]", "    ShibaUI_ResetHover Me ' [ShibaIDE]\n    Debug.Print X");
    let back = widgets::strip_woven_bindings(&edited, src);
    assert!(back.contains("    Beep\n    Beep\n"));
    assert!(back.contains("Sub UserForm_MouseMove") && back.contains("    Debug.Print X"));
    assert!(!back.contains("[ShibaIDE]"));

    // Marked lines that are already part of the source are not touched
    assert_eq!(widgets::strip_woven_bindings(&woven, &woven), woven);
}

#[test]
fn font_color_rewrite_is_powerpoint_only() {
    use shiba_vba_core::linter::{autofix_vba_code, lint_vba_code};
    let code = "Range(\"A1\").Font.Color = RGB(1, 2, 3)\n";
    for host in [HostApp::Excel, HostApp::Word] {
        assert_eq!(autofix_vba_code(code, host), (code.to_string(), 0));
        assert!(lint_vba_code("m", "m.bas", code, host).is_empty());
    }
    let (fixed, count) = autofix_vba_code(code, HostApp::PowerPoint);
    assert_eq!(count, 1);
    assert!(fixed.contains(".Font.Color.RGB = RGB("));
    assert_eq!(lint_vba_code("m", "m.bas", code, HostApp::PowerPoint).len(), 1);
}
