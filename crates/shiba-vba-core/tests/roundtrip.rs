use shiba_vba_core::model::HostApp;
use shiba_vba_core::{ooxml, ovba, widgets, workspace};
use std::path::Path;

#[test]
fn init_build_and_roundtrip_pure_source_project() {
    let tmp = std::env::temp_dir().join(format!("shiba_test_init_{}", uuid::Uuid::new_v4().simple()));
    let ws = workspace::sync::init_new_workspace(&tmp, "DemoAddIn", HostApp::PowerPoint).unwrap();
    assert_eq!(ws.manifest.name, "DemoAddIn");
    assert!(ws.components.iter().any(|c| c.name == "frm_Demo"));

    let report = workspace::build::build_workspace(&tmp, None).unwrap();
    assert!(report.success);
    assert_eq!(report.outputs.len(), 2); // dev.pptm + addin.ppam
    assert!(report.injected_runtime_components.iter().any(|n| n == "cls_ShibaSlider"));
    assert!(report.injected_runtime_components.iter().any(|n| n == "cls_ShibaSwitch"));
    assert!(report.injected_runtime_components.iter().any(|n| n == "mod_ShibaUI"));
    // ProgressBar & ListView were NOT used in Demo, so tree-shaking must exclude them!
    assert!(!report.injected_runtime_components.iter().any(|n| n == "cls_ShibaListView"));
    assert!(!report.injected_runtime_components.iter().any(|n| n == "cls_ShibaProgressBar"));

    // Re-read compiled .pptm and verify MS-OVBA + MS-OFORMS round-trip!
    let pptm_path = Path::new(&report.outputs[0]);
    let insp = ooxml::inspect_package(pptm_path).unwrap();
    assert!(insp.has_custom_ui);
    let vba = insp.vba_project_bytes.as_deref().unwrap();
    let parsed = ovba::codec::read_vba_project(vba, insp.host, insp.has_custom_ui, false).unwrap();

    // Zero Windows-only references
    assert!(parsed.references.iter().all(|r| !r.is_windows_only));

    let frm = parsed.components.iter().find(|c| c.name == "frm_Demo").unwrap();
    // Auto-woven bindings present in compiled code
    assert!(frm.code.contains("WithEvents sdrOpacity As cls_ShibaSlider"));
    assert!(frm.code.contains("ShibaUI_CreateSlider"));
    assert!(frm.code.contains("ShibaUI_CreateSwitch"));

    // MS-OFORMS layout round-tripped and re-hydrated into ShibaSlider & ShibaSwitch!
    let layout = frm.form_layout.as_ref().unwrap();
    assert_eq!(layout.caption, "ShibaVBA 跨平台窗体示例 (Win & Mac)");
    assert!((layout.width - 380.0).abs() < 2.0);
    let slider = layout.controls.iter().find(|c| c.name == "sdrOpacity").unwrap();
    assert_eq!(slider.control_type, "ShibaSlider");
    assert_eq!(slider.widget_props.get("value").and_then(|v| v.as_i64()), Some(80));

    let sw = layout.controls.iter().find(|c| c.name == "swApplyShadow").unwrap();
    assert_eq!(sw.control_type, "ShibaSwitch");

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
