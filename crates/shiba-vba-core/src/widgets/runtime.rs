use crate::model::ComponentKind;

/// Embedded pure-MSForms cross-platform VBA runtime library (zero ActiveX, Windows & macOS compatible).
#[derive(Debug, Clone, Copy)]
pub struct RuntimeAsset {
    pub name: &'static str,
    pub kind: ComponentKind,
    pub group: &'static str, // "ui" | "compat" | "slider" | "listview" | "progressbar" | "switch"
    pub source: &'static str,
}

pub const RUNTIME_ASSETS: &[RuntimeAsset] = &[
    RuntimeAsset {
        name: "mod_ShibaCompat",
        kind: ComponentKind::Module,
        group: "compat",
        source: include_str!("../../runtime_assets/mod_ShibaCompat.bas"),
    },
    RuntimeAsset {
        name: "mod_ShibaUI",
        kind: ComponentKind::Module,
        group: "ui",
        source: include_str!("../../runtime_assets/mod_ShibaUI.bas"),
    },
    RuntimeAsset {
        name: "mod_ShibaDraw",
        kind: ComponentKind::Module,
        group: "ui",
        source: include_str!("../../runtime_assets/mod_ShibaDraw.bas"),
    },
    RuntimeAsset {
        name: "cls_ShibaFormHost",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaFormHost.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaBtn",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaBtn.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaInput",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaInput.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaReset",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaReset.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaTabItem",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaTabItem.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaTabs",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaTabs.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaSpin",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaSpin.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaScroll",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaScroll.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaToggle",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaToggle.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaCheck",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaCheck.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaVBar",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaVBar.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaListBox",
        kind: ComponentKind::Class,
        group: "ui",
        source: include_str!("../../runtime_assets/cls_ShibaListBox.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaSlider",
        kind: ComponentKind::Class,
        group: "slider",
        source: include_str!("../../runtime_assets/cls_ShibaSlider.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaColHeader",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaColHeader.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaColHeaders",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaColHeaders.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaSubItem",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaSubItem.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaSubItems",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaSubItems.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaListItem",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaListItem.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaListItems",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaListItems.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaListRow",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaListRow.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaHdrSink",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaHdrSink.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaListView",
        kind: ComponentKind::Class,
        group: "listview",
        source: include_str!("../../runtime_assets/cls_ShibaListView.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaProgressBar",
        kind: ComponentKind::Class,
        group: "progressbar",
        source: include_str!("../../runtime_assets/cls_ShibaProgressBar.cls"),
    },
    RuntimeAsset {
        name: "cls_ShibaSwitch",
        kind: ComponentKind::Class,
        group: "switch",
        source: include_str!("../../runtime_assets/cls_ShibaSwitch.cls"),
    },
];

/// Returns the tree-shaken subset of runtime assets required by the compiled project.
pub fn select_required_runtime_assets(
    need_ui: bool,
    need_compat: bool,
    need_slider: bool,
    need_listview: bool,
    need_progressbar: bool,
    need_switch: bool,
    theme_mode: &str,
) -> Vec<(String, ComponentKind, String)> {
    // mod_ShibaUI references cls_ShibaSlider, cls_ShibaListView, cls_ShibaProgressBar, cls_ShibaSwitch in factory funcs;
    // when tree-shaking is enabled we prune unused factory stubs in mod_ShibaUI or bundle the needed classes cleanly.
    let actual_ui = need_ui || need_slider || need_listview || need_progressbar || need_switch;
    let actual_compat = need_compat || need_listview;

    let mut out = Vec::new();
    for asset in RUNTIME_ASSETS {
        let include = match asset.group {
            "compat" => actual_compat,
            "ui" => actual_ui,
            "slider" => need_slider,
            "listview" => need_listview,
            "progressbar" => need_progressbar,
            "switch" => need_switch,
            _ => false,
        };
        if !include {
            continue;
        }
        let mut src = asset.source.to_string();
        if asset.name == "mod_ShibaUI" {
            let mode = match theme_mode.to_ascii_lowercase().as_str() {
                "dark" => "dark",
                "light" => "light",
                _ => "auto",
            };
            src = src.replace(
                "Public Const SHIBA_THEME_MODE As String = \"auto\"",
                &format!("Public Const SHIBA_THEME_MODE As String = \"{}\"", mode),
            );
            if !need_slider {
                src = strip_vba_func(&src, "ShibaUI_CreateSlider");
            }
            if !need_listview {
                src = strip_vba_func(&src, "ShibaUI_CreateListView");
            }
            if !need_progressbar {
                src = strip_vba_func(&src, "ShibaUI_CreateProgressBar");
            }
            if !need_switch {
                src = strip_vba_func(&src, "ShibaUI_CreateSwitch");
            }
        }
        out.push((asset.name.to_string(), asset.kind, src));
    }
    out
}

fn strip_vba_func(src: &str, func_name: &str) -> String {
    let norm = src.replace("\r\n", "\n");
    let mut out = Vec::new();
    let mut skipping = false;
    for line in norm.split('\n') {
        let trimmed = line.trim();
        if !skipping
            && trimmed.starts_with("Public Function ")
            && trimmed.contains(func_name)
        {
            skipping = true;
            continue;
        }
        if skipping {
            if trimmed.eq_ignore_ascii_case("End Function") {
                skipping = false;
            }
            continue;
        }
        out.push(line);
    }
    out.join("\n")
}
