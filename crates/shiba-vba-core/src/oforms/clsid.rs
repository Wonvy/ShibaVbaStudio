use crate::model::ActiveXControlInfo;
use std::collections::BTreeMap;

pub const HIMETRIC_TO_PX: f64 = 96.0 / 2540.0;
pub const PX_TO_HIMETRIC: f64 = 2540.0 / 96.0;
pub const TWIPS_TO_PX: f64 = 1.0 / 15.0;

pub const TEXT_PROPS_GUID: [u8; 16] = [
    0x20, 0x09, 0xC2, 0xAF, 0x4E, 0xDA, 0xCE, 0x11,
    0x9B, 0x94, 0x00, 0xAA, 0x00, 0x57, 0x54, 0xFD,
];

pub const STD_FONT_GUID: [u8; 16] = [
    0x03, 0x52, 0xE3, 0x0B, 0x91, 0x8F, 0xCE, 0x11,
    0x9D, 0xE3, 0x00, 0xAA, 0x00, 0x4B, 0xB8, 0x51,
];

pub const STD_PICTURE_GUID: [u8; 16] = [
    0x04, 0x52, 0xE3, 0x0B, 0x91, 0x8F, 0xCE, 0x11,
    0x9D, 0xE3, 0x00, 0xAA, 0x00, 0x4B, 0xB8, 0x51,
];

/// Standard MSForms UserForm storage CLSID {C62A69F0-16DC-11CE-9E98-00AA00574A4F}
pub const CLSID_USERFORM: uuid::Uuid = uuid::uuid!("c62a69f0-16dc-11ce-9e98-00aa00574a4f");
/// Standard MSForms Frame storage CLSID {6E182020-F460-11CE-9BCD-00AA00608E01}
pub const CLSID_FRAME: uuid::Uuid = uuid::uuid!("6e182020-f460-11ce-9bcd-00aa00608e01");
/// Standard MSForms MultiPage storage CLSID {46E31370-3F7A-11CE-BED6-00AA00611080}
pub const CLSID_MULTIPAGE: uuid::Uuid = uuid::uuid!("46e31370-3f7a-11ce-bed6-00aa00611080");

/// Formats a Windows little-endian 16-byte GUID slice into `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`.
pub fn format_guid_le(b: &[u8]) -> String {
    if b.len() < 16 {
        return String::new();
    }
    let d1 = u32::from_le_bytes([b[0], b[1], b[2], b[3]]);
    let d2 = u16::from_le_bytes([b[4], b[5]]);
    let d3 = u16::from_le_bytes([b[6], b[7]]);
    format!(
        "{{{:08X}-{:04X}-{:04X}-{:02X}{:02X}-{:02X}{:02X}{:02X}{:02X}{:02X}{:02X}}}",
        d1, d2, d3, b[8], b[9], b[10], b[11], b[12], b[13], b[14], b[15]
    )
}

/// Maps well-known Windows ActiveX CLSIDs to friendly metadata and Shiba cross-platform replacement widgets.
pub fn identify_activex_clsid(clsid: &str) -> ActiveXControlInfo {
    let upper = clsid.to_ascii_uppercase();
    let (prog_id, friendly, suggested) = match upper.as_str() {
        // MSComctlLib.Slider (v6.0 / v6.0 SP6 / v5.0)
        "{F08DF954-8592-11D1-B16A-00C0F0283628}"
        | "{373FF7F0-EB8B-11CD-8820-08002B2F4F5A}" => (
            "MSComctlLib.Slider.2",
            "Windows ActiveX 滑块 (Slider)",
            Some("ShibaSlider"),
        ),
        // MSComctlLib.ListView (v6.0 / v6.0 SP6 MS12-060 / v5.0)
        "{BDD1F04B-858B-11D1-B16A-00C0F0283628}"
        | "{CCDB0DF2-FD1A-4856-80BC-32929D8359B7}"
        | "{58DA8D8A-9D6A-101B-AFC0-4210102A8DA7}" => (
            "MSComctlLib.ListViewCtrl.2",
            "Windows ActiveX 列表视图 (ListView)",
            Some("ShibaListView"),
        ),
        // MSComctlLib.ProgressBar (v6.0 / v6.0 SP6 / v5.0)
        "{35053A22-8589-11D1-B16A-00C0F0283628}"
        | "{0713E8D2-850A-101B-AFC0-4210102A8DA7}" => (
            "MSComctlLib.ProgCtrl.2",
            "Windows ActiveX 进度条 (ProgressBar)",
            Some("ShibaProgressBar"),
        ),
        // MSComctlLib.TreeView (v6.0 / v6.0 SP6 / v5.0)
        "{C74190B6-8589-11D1-B16A-00C0F0283628}"
        | "{9181DC5F-E07D-418A-ACA6-8EEA1ECB8E9E}"
        | "{0713E8A2-850A-101B-AFC0-4210102A8DA7}" => (
            "MSComctlLib.TreeCtrl.2",
            "Windows ActiveX 树形视图 (TreeView)",
            Some("ShibaListView"),
        ),
        // MSComctlLib.TabStrip
        "{1EFB6596-857C-11D1-B16A-00C0F0283628}" => (
            "MSComctlLib.TabStrip.2",
            "Windows ActiveX 选项卡 (TabStrip)",
            Some("TabStrip"),
        ),
        // MSComctlLib.StatusBar
        "{8E3867A3-8586-11D1-B16A-00C0F0283628}" => (
            "MSComctlLib.SBarCtrl.2",
            "Windows ActiveX 状态栏 (StatusBar)",
            Some("Label"),
        ),
        // MSComCtl2.DTPicker / MonthView
        "{20DD1B9E-87C4-11D1-8BE3-0000F8754DA1}" | "{232E456A-87C3-11D1-8BE3-0000F8754DA1}" => (
            "MSComCtl2.DTPicker.2",
            "Windows ActiveX 日期选择器 (DTPicker)",
            Some("TextBox"),
        ),
        // WebBrowser
        "{8856F961-340A-11D0-A96B-00C04FD705A2}" => (
            "Shell.Explorer.2",
            "Windows ActiveX 浏览器 (WebBrowser)",
            None,
        ),
        _ => ("Unknown.ActiveX", "未知 Windows ActiveX 控件", None),
    };

    ActiveXControlInfo {
        clsid: upper,
        prog_id: prog_id.to_string(),
        friendly_name: friendly.to_string(),
        suggested_widget: suggested.map(|s| s.to_string()),
        extracted_props: BTreeMap::new(),
    }
}

/// Converts a Windows OLE_COLOR u32 to CSS hex `#RRGGBB`.
pub fn ole_color_to_css_hex(ole_color: u32, fallback: &str) -> String {
    if (ole_color & 0x8000_0000) != 0 {
        return match ole_color & 0xFF {
            0 => "#C8C8C8",
            1 => "#004E98",
            2 => "#99B4D1",
            3 => "#BFCDDB",
            4 => "#F0F0F0",
            5 => "#FFFFFF",
            6 => "#646464",
            7 | 8 | 9 | 18 | 19 | 23 => "#000000",
            10 => "#B4B4B4",
            11 => "#F4F7FC",
            12 => "#ABABAB",
            13 => "#0078D7",
            14 | 20 => "#FFFFFF",
            15 => "#F0F0F0",
            16 => "#A0A0A0",
            17 => "#6D6D6D",
            21 => "#696969",
            22 => "#E3E3E3",
            24 => "#FFFFE1",
            _ => fallback,
        }
        .to_string();
    }
    let r = (ole_color & 0xFF) as u8;
    let g = ((ole_color >> 8) & 0xFF) as u8;
    let b = ((ole_color >> 16) & 0xFF) as u8;
    format!("#{:02X}{:02X}{:02X}", r, g, b)
}

/// Converts a CSS hex `#RRGGBB` to Windows OLE_COLOR (0x00BBGGRR).
pub fn css_hex_to_ole_color(hex: &str, fallback: u32) -> u32 {
    let s = hex.trim().trim_start_matches('#');
    if s.len() != 6 {
        return fallback;
    }
    let Ok(r) = u8::from_str_radix(&s[0..2], 16) else {
        return fallback;
    };
    let Ok(g) = u8::from_str_radix(&s[2..4], 16) else {
        return fallback;
    };
    let Ok(b) = u8::from_str_radix(&s[4..6], 16) else {
        return fallback;
    };
    (r as u32) | ((g as u32) << 8) | ((b as u32) << 16)
}
