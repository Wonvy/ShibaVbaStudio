use crate::error::{Result, ShibaError};
use crate::model::{FormControl, UserFormLayout};
use crate::oforms::clsid::{
    format_guid_le, identify_activex_clsid, ole_color_to_css_hex, HIMETRIC_TO_PX, STD_FONT_GUID,
    STD_PICTURE_GUID, TEXT_PROPS_GUID, TWIPS_TO_PX,
};
use crate::ovba::codec::read_stream_bytes;
use crate::ovba::dir_stream::decode_mbcs;
use crate::widgets;
use base64::Engine;
use regex::Regex;
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Seek};

pub fn parse_form_from_bytes(
    vba_project_bytes: &[u8],
    form_name: &str,
    code_page: u16,
) -> Result<UserFormLayout> {
    let mut comp = cfb::CompoundFile::open(Cursor::new(vba_project_bytes))
        .map_err(|e| ShibaError::InvalidFormat(format!("CFB open error: {}", e)))?;
    parse_form_from_cfb(&mut comp, form_name, code_page)
}

pub fn parse_form_from_cfb<R: Read + Seek>(
    comp: &mut cfb::CompoundFile<R>,
    form_name: &str,
    code_page: u16,
) -> Result<UserFormLayout> {
    let clean = form_name.trim();
    let root_path = format!("/{}", clean);
    if !comp.is_storage(&root_path) {
        return Err(ShibaError::NotFound(format!(
            "UserForm storage '{}' not found in vbaProject.bin",
            clean
        )));
    }

    let mut layout = UserFormLayout {
        name: clean.to_string(),
        caption: clean.to_string(),
        width: 320.0,
        height: 240.0,
        back_color: "#F0F0F0".into(),
        fore_color: "#000000".into(),
        font_name: "Microsoft YaHei UI".into(),
        font_size: 9.0,
        source: "binary".into(),
        warning: String::new(),
        controls: Vec::new(),
    };

    // 1. Parse \x03VBFrame metadata
    if let Some(vbframe_bytes) = read_stream_bytes(comp, &format!("{}/\x03VBFrame", root_path)) {
        let text = decode_mbcs(&vbframe_bytes, code_page);
        apply_vbframe_metadata(&mut layout, &text);
    }

    // 2. Recursively parse f and o streams (and nested iXX storages)
    if let Some(container) = parse_container_storage(comp, &root_path, &[]) {
        if container.width > 1.0 {
            layout.width = round1(container.width);
        }
        if container.height > 1.0 {
            layout.height = round1(container.height);
        }
        if !container.back_color.is_empty() {
            layout.back_color = container.back_color;
        }
        if !container.fore_color.is_empty() {
            layout.fore_color = container.fore_color;
        }
        if !container.font_name.is_empty() {
            layout.font_name = container.font_name;
        }
        if container.font_size > 0.0 {
            layout.font_size = container.font_size;
        }
        if !container.caption.is_empty() && layout.caption == layout.name {
            layout.caption = container.caption;
        }
        layout.controls = container.children;
    }

    Ok(layout)
}

fn apply_vbframe_metadata(layout: &mut UserFormLayout, text: &str) {
    if let Ok(re) = Regex::new(r#"(?im)^\s*Caption\s*=\s*"((?:""|[^"])*)""#) {
        if let Some(cap) = re.captures(text).and_then(|c| c.get(1)) {
            layout.caption = cap.as_str().replace("\"\"", "\"");
        }
    }
    if let Ok(re) = Regex::new(r"(?im)^\s*ClientWidth\s*=\s*(\d+)") {
        if let Some(w) = re
            .captures(text)
            .and_then(|c| c.get(1))
            .and_then(|m| m.as_str().parse::<f64>().ok())
        {
            if w > 0.0 {
                layout.width = round1(w * TWIPS_TO_PX);
            }
        }
    }
    if let Ok(re) = Regex::new(r"(?im)^\s*ClientHeight\s*=\s*(\d+)") {
        if let Some(h) = re
            .captures(text)
            .and_then(|c| c.get(1))
            .and_then(|m| m.as_str().parse::<f64>().ok())
        {
            if h > 0.0 {
                layout.height = round1(h * TWIPS_TO_PX);
            }
        }
    }
}

#[derive(Default)]
struct ParsedFormContainer {
    width: f64,
    height: f64,
    caption: String,
    back_color: String,
    fore_color: String,
    border_color: String,
    font_name: String,
    font_size: f64,
    font_bold: bool,
    font_italic: bool,
    font_underline: bool,
    enabled: bool,
    children: Vec<FormControl>,
}

#[derive(Default)]
struct ParsedSite {
    name: String,
    tag: String,
    control_tip_text: String,
    id: i32,
    bit_flags: u32,
    object_stream_size: u32,
    tab_index: i16,
    clsid_cache_index: u16,
    left_himetric: i32,
    top_himetric: i32,
}

#[derive(Default)]
struct ParsedFont {
    name: String,
    size: f64,
    bold: bool,
    italic: bool,
    underline: bool,
    text_align: String,
}

fn parse_container_storage<R: Read + Seek>(
    comp: &mut cfb::CompoundFile<R>,
    storage_path: &str,
    inherited_class_table: &[String],
) -> Option<ParsedFormContainer> {
    let f_bytes = read_stream_bytes(comp, &format!("{}/f", storage_path))?;
    if f_bytes.len() < 8 {
        return None;
    }
    let o_bytes = read_stream_bytes(comp, &format!("{}/o", storage_path)).unwrap_or_default();

    let (mut container, after_header, has_class_table) = parse_form_control_header(&f_bytes, 0)?;
    let mut pos = after_header;

    // Parse optional SiteClassInfo table (maps ClsidCacheIndex >= 0x8000 -> real ActiveX CLSIDs!)
    // Nested Frame/MultiPage/Page containers inherit the parent Form's ClassTable when they don't carry their own.
    let mut class_table: Vec<String> = Vec::new();
    if has_class_table && pos + 2 <= f_bytes.len() {
        let class_count = read_u16(&f_bytes, pos) as usize;
        pos += 2;
        for _ in 0..class_count {
            if pos + 4 > f_bytes.len() {
                break;
            }
            let cb_class = read_u16(&f_bytes, pos + 2) as usize;
            let clsid = parse_class_info_clsid(&f_bytes, pos, cb_class);
            class_table.push(clsid);
            pos = (pos + 4 + cb_class).min(f_bytes.len());
        }
    }
    let effective_class_table: &[String] = if !class_table.is_empty() {
        &class_table
    } else {
        inherited_class_table
    };

    if pos + 8 > f_bytes.len() {
        return Some(container);
    }

    let site_count = read_u32(&f_bytes, pos) as usize;
    let site_data_bytes = read_u32(&f_bytes, pos + 4) as usize;
    pos += 8;

    if site_count == 0 || site_count > 4096 || pos >= f_bytes.len() {
        return Some(container);
    }

    let site_section_start = pos;
    let site_section_end = (site_section_start + site_data_bytes).min(f_bytes.len());

    // Decode SiteDepthsAndTypes
    let mut decoded_sites = 0usize;
    while decoded_sites < site_count && pos < site_section_end {
        pos += 1; // Depth
        if pos >= site_section_end {
            break;
        }
        let type_or_count = f_bytes[pos];
        pos += 1;
        if (type_or_count & 0x80) != 0 {
            let repeat = (type_or_count & 0x7F).max(1) as usize;
            if pos < site_section_end {
                pos += 1; // Type
            }
            decoded_sites += repeat;
        } else {
            decoded_sites += 1;
        }
    }

    let rel = pos - site_section_start;
    pos = site_section_start + ((rel + 3) & !3);

    let mut sites = Vec::with_capacity(site_count);
    for _ in 0..site_count {
        if pos + 4 > site_section_end {
            break;
        }
        let cb_site = read_u16(&f_bytes, pos + 2) as usize;
        if pos + 4 + cb_site > f_bytes.len() {
            break;
        }
        if let Some(site) = parse_ole_site(&f_bytes, pos, cb_site) {
            sites.push(site);
        }
        pos += 4 + cb_site;
        let site_rel = pos - site_section_start;
        pos = site_section_start + ((site_rel + 3) & !3);
    }

    let mut o_cursor = 0usize;
    for site in sites {
        let obj_size = site.object_stream_size as usize;
        let obj_slice = if obj_size > 0 && o_cursor + obj_size <= o_bytes.len() {
            &o_bytes[o_cursor..o_cursor + obj_size]
        } else {
            &[]
        };
        o_cursor = o_cursor.saturating_add(obj_size);

        let ctrl = build_control_from_site(comp, storage_path, &site, obj_slice, effective_class_table);
        container.children.push(ctrl);
    }

    Some(container)
}

/// Parses MS-OFORMS 2.2.10.10 `ClassInfo` to extract the ActiveX control's primary `ClsID` (PropMask bit 0).
fn parse_class_info_clsid(data: &[u8], offset: usize, cb_class: usize) -> String {
    let end = (offset + 4 + cb_class).min(data.len());
    if offset + 8 > end {
        return String::new();
    }
    let prop_mask = read_u32(data, offset + 4);
    let mut r = AlignedReader::new(data, offset + 8, end);

    // MS-OFORMS 2.2.10.10.2 ClassInfoPropMask & 2.2.10.10.3 ClassInfoDataBlock:
    // bits 0 (fClsID), 1 (fDispEvent), 2 (fDefaultProg) live in ExtraDataBlock.
    // bit 3 is Unused1 (0 bytes).
    // bit 4 (fClassFlags) = ClassTableFlags (u16) + VarFlags (u16) = 4 bytes.
    if has_bit(prop_mask, 4) {
        let _ = r.read_u16(); // ClassTableFlags
        let _ = r.read_u16(); // VarFlags
    }
    if has_bit(prop_mask, 5) {
        let _ = r.read_u32(); // CountOfMethods
    }
    if has_bit(prop_mask, 6) {
        let _ = r.read_i32(); // DispidBind
    }
    if has_bit(prop_mask, 7) {
        let _ = r.read_u16(); // GetBindIndex
    }
    if has_bit(prop_mask, 8) {
        let _ = r.read_u16(); // PutBindIndex
    }
    if has_bit(prop_mask, 9) {
        let _ = r.read_u16(); // BindType
    }
    if has_bit(prop_mask, 10) {
        let _ = r.read_u16(); // GetValueIndex
    }
    if has_bit(prop_mask, 11) {
        let _ = r.read_u16(); // PutValueIndex
    }
    if has_bit(prop_mask, 12) {
        let _ = r.read_u16(); // ValueType
    }
    if has_bit(prop_mask, 13) {
        let _ = r.read_i32(); // DispidRowset
    }
    if has_bit(prop_mask, 14) {
        let _ = r.read_u16(); // SetRowset
    }

    r.align(4);
    if has_bit(prop_mask, 0) && r.pos + 16 <= end {
        return format_guid_le(&data[r.pos..r.pos + 16]);
    }
    String::new()
}

fn build_control_from_site<R: Read + Seek>(
    comp: &mut cfb::CompoundFile<R>,
    parent_storage: &str,
    site: &ParsedSite,
    obj_bytes: &[u8],
    class_table: &[String],
) -> FormControl {
    let mut ctrl = FormControl {
        name: if site.name.trim().is_empty() {
            format!("Control_{}", site.id)
        } else {
            site.name.clone()
        },
        control_type: "Control".into(),
        id: site.id,
        left: round1(site.left_himetric as f64 * HIMETRIC_TO_PX),
        top: round1(site.top_himetric as f64 * HIMETRIC_TO_PX),
        width: 80.0,
        height: 24.0,
        caption: String::new(),
        value: String::new(),
        back_color: String::new(),
        fore_color: String::new(),
        border_color: String::new(),
        back_style: 1,
        border_style: 0,
        special_effect: 0,
        text_align: "left".into(),
        multi_line: false,
        word_wrap: true,
        password_char: String::new(),
        enabled: true,
        visible: (site.bit_flags & 0x02) != 0,
        tab_index: site.tab_index as i32,
        tag: site.tag.clone(),
        control_tip_text: site.control_tip_text.clone(),
        group_name: String::new(),
        orientation: -1,
        font_name: String::new(),
        font_size: 0.0,
        font_bold: false,
        font_italic: false,
        font_underline: false,
        picture_data_url: String::new(),
        picture_asset: String::new(),
        tab_captions: Vec::new(),
        active_tab_index: 0,
        widget_props: BTreeMap::new(),
        activex_info: None,
        children: Vec::new(),
    };

    match site.clsid_cache_index {
        21 => {
            ctrl.control_type = "Label".into();
            parse_label_or_button(&mut ctrl, obj_bytes, false);
        }
        17 => {
            ctrl.control_type = "CommandButton".into();
            parse_label_or_button(&mut ctrl, obj_bytes, true);
        }
        15 | 23 | 24 | 25 | 26 | 27 | 28 => {
            parse_morph_data_control(&mut ctrl, site.clsid_cache_index, obj_bytes);
        }
        12 => {
            ctrl.control_type = "Image".into();
            parse_image_control(&mut ctrl, obj_bytes);
        }
        16 => {
            ctrl.control_type = "SpinButton".into();
            parse_spin_or_scroll(&mut ctrl, obj_bytes, false);
        }
        47 => {
            ctrl.control_type = "ScrollBar".into();
            parse_spin_or_scroll(&mut ctrl, obj_bytes, true);
        }
        18 => {
            ctrl.control_type = "TabStrip".into();
            parse_tab_strip(&mut ctrl, obj_bytes);
        }
        14 => {
            ctrl.control_type = "Frame".into();
            populate_frame_control(&mut ctrl, comp, parent_storage, site, obj_bytes, class_table);
        }
        57 => {
            ctrl.control_type = "MultiPage".into();
            populate_multipage_control(&mut ctrl, comp, parent_storage, site, obj_bytes, class_table);
        }
        7 => {
            ctrl.control_type = "Page".into();
            populate_page_control(&mut ctrl, comp, parent_storage, site, class_table);
        }
        other => {
            ctrl.control_type = "ActiveX".into();
            let clsid = if other >= 0x8000 {
                let idx = (other & 0x7FFF) as usize;
                class_table.get(idx).cloned().unwrap_or_default()
            } else {
                String::new()
            };
            let mut info = identify_activex_clsid(&clsid);
            // Extract size & persisted properties from ActiveX stream or iXX child storage
            extract_activex_props(&mut ctrl, &mut info, comp, parent_storage, site, obj_bytes);
            ctrl.caption = ctrl.name.clone();
            ctrl.activex_info = Some(info);
        }
    }

    // Recognize Shiba cross-platform self-drawn widgets encoded in Frame/Label tags or prefixes!
    widgets::hydrate_shiba_widget_from_control(&mut ctrl);

    if ctrl.width <= 0.0 {
        ctrl.width = 72.0;
    }
    if ctrl.height <= 0.0 {
        ctrl.height = 22.0;
    }
    ctrl
}

/// Extracts exact dimensions and persisted properties (e.g. Slider Min/Max/Value, ListView View/Checkboxes)
/// from ActiveX control `o`-stream or `i<ID>` CFB storage without needing the OCX registered!
fn extract_activex_props<R: Read + Seek>(
    ctrl: &mut FormControl,
    info: &mut crate::model::ActiveXControlInfo,
    comp: &mut cfb::CompoundFile<R>,
    parent_storage: &str,
    site: &ParsedSite,
    obj_bytes: &[u8],
) {
    // Try reading child storage iXX (MSComctlLib Slider/ListView/ProgressBar persist via IPersistStorage or IPersistStream)
    let child_path = find_child_storage_by_id(comp, parent_storage, site.id);
    let mut payload: Vec<u8> = obj_bytes.to_vec();
    if payload.is_empty() {
        if let Some(ref cp) = child_path {
            if let Some(c) = read_stream_bytes(comp, &format!("{}/Contents", cp)) {
                payload = c;
            }
        }
    }

    // Standard FormEmbeddedActiveXControlCached / MSComctlLib persistence header:
    // MSComctlLib controls (Slider, ListView, ProgressBar) store an OleControl header starting with
    // signature 0x9E00.. or SIZEL (width_himetric: i32, height_himetric: i32) at known offsets!
    // Check if obj_bytes starts with MS-OFORMS FormObject header or SIZEL:
    if payload.len() >= 16 {
        // MSComctlLib.Slider.2 binary stream layout:
        // Often starts with 4-byte version/tag + SIZEL (w, h in HIMETRIC) or 16-byte CLSID + SIZEL
        // Scan for plausible HIMETRIC extent pair if MSComctlLib
        if info.prog_id.contains("Slider") {
            ctrl.width = 160.0;
            ctrl.height = 26.0;
            if let Some((w, h, min_v, max_v, val_v)) = try_parse_mscomctl_slider_blob(&payload) {
                if w > 8.0 && w < 2000.0 {
                    ctrl.width = round1(w);
                }
                if h > 8.0 && h < 1000.0 {
                    ctrl.height = round1(h);
                }
                info.extracted_props.insert("min".into(), serde_json::json!(min_v));
                info.extracted_props.insert("max".into(), serde_json::json!(max_v));
                info.extracted_props.insert("value".into(), serde_json::json!(val_v));
            }
        } else if info.prog_id.contains("ListView") {
            ctrl.width = 240.0;
            ctrl.height = 140.0;
            if let Some((w, h)) = try_parse_ole_sizel(&payload) {
                ctrl.width = round1(w);
                ctrl.height = round1(h);
            }
        } else if info.prog_id.contains("ProgCtrl") {
            ctrl.width = 180.0;
            ctrl.height = 20.0;
            if let Some((w, h)) = try_parse_ole_sizel(&payload) {
                ctrl.width = round1(w);
                ctrl.height = round1(h);
            }
        } else {
            ctrl.width = 120.0;
            ctrl.height = 32.0;
            if let Some((w, h)) = try_parse_ole_sizel(&payload) {
                ctrl.width = round1(w);
                ctrl.height = round1(h);
            }
        }
    } else {
        ctrl.width = 120.0;
        ctrl.height = 28.0;
    }
}

/// Attempts to read embedded SIZEL (width_himetric, height_himetric) from an ActiveX control stream.
fn try_parse_ole_sizel(blob: &[u8]) -> Option<(f64, f64)> {
    // MSForms wraps ActiveX in a header with magic 0x00000200 or 0x00001000 or direct IPersistStreamInit
    // Check common offsets (4, 8, 12, 16, 20, 24) for plausible HIMETRIC dimensions (200..60000)
    for &off in &[4usize, 8, 12, 16, 20, 24] {
        if off + 8 <= blob.len() {
            let w_hi = i32::from_le_bytes([blob[off], blob[off + 1], blob[off + 2], blob[off + 3]]);
            let h_hi = i32::from_le_bytes([blob[off + 4], blob[off + 5], blob[off + 6], blob[off + 7]]);
            if (300..=50000).contains(&w_hi) && (200..=40000).contains(&h_hi) {
                return Some((w_hi as f64 * HIMETRIC_TO_PX, h_hi as f64 * HIMETRIC_TO_PX));
            }
        }
    }
    None
}

/// Attempts to parse MSComctlLib.Slider persisted binary blob (extent + Min/Max/Value).
/// MSComctlLib.Slider v6.0 IPersistStreamInit layout:
///   0x00: Magic `0x9E00_xxxx` or `0x0002_xxxx` / header (8 bytes)
///   0x08: WidthHimetric (i32), HeightHimetric (i32)  [or at 0x04/0x10]
///   Followed by flags + SmallChange/LargeChange/Min/Max/Value.
fn try_parse_mscomctl_slider_blob(blob: &[u8]) -> Option<(f64, f64, i32, i32, i32)> {
    let (w, h) = try_parse_ole_sizel(blob).unwrap_or((160.0, 26.0));
    // MSComctlLib.Slider stores signature 0xA8A45C60 or version header; extract Min/Max/Value safely if recognizable
    // In MSComctlLib Slider stream (typical 76-120 bytes):
    // Look for pattern where min <= val <= max and max > min and values are in [-10000, 10000]
    // Known MSComctlLib v6 Slider stream offsets after 16-byte OLE header:
    // +20: LargeChange, +24: SmallChange, +28: Max, +32: Min, +36: SelStart, +40: SelLength, +44: TickFrequency, +48: Value (varies by wrapper)
    for &base in &[20usize, 24, 28, 32, 36] {
        if base + 20 <= blob.len() {
            let large_chg = i32::from_le_bytes([blob[base], blob[base + 1], blob[base + 2], blob[base + 3]]);
            let small_chg = i32::from_le_bytes([blob[base + 4], blob[base + 5], blob[base + 6], blob[base + 7]]);
            let max_v = i32::from_le_bytes([blob[base + 8], blob[base + 9], blob[base + 10], blob[base + 11]]);
            let min_v = i32::from_le_bytes([blob[base + 12], blob[base + 13], blob[base + 14], blob[base + 15]]);
            if (1..=100).contains(&small_chg)
                && (1..=500).contains(&large_chg)
                && (-10000..=10000).contains(&min_v)
                && (-10000..=10000).contains(&max_v)
                && max_v > min_v
            {
                return Some((w, h, min_v, max_v, min_v.max(0).min(max_v)));
            }
        }
    }
    Some((w, h, 0, 100, 0))
}

fn populate_frame_control<R: Read + Seek>(
    ctrl: &mut FormControl,
    comp: &mut cfb::CompoundFile<R>,
    parent_storage: &str,
    site: &ParsedSite,
    obj_bytes: &[u8],
    inherited_class_table: &[String],
) {
    if obj_bytes.len() >= 8 {
        if let Some((from_obj, _, _)) = parse_form_control_header(obj_bytes, 0) {
            apply_container_props_to_control(ctrl, &from_obj);
        }
    }
    if let Some(child_path) = find_child_storage_by_id(comp, parent_storage, site.id) {
        if let Some(nested) = parse_container_storage(comp, &child_path, inherited_class_table) {
            apply_container_props_to_control(ctrl, &nested);
            ctrl.children = nested.children;
        }
    }
}

fn populate_multipage_control<R: Read + Seek>(
    ctrl: &mut FormControl,
    comp: &mut cfb::CompoundFile<R>,
    parent_storage: &str,
    site: &ParsedSite,
    obj_bytes: &[u8],
    inherited_class_table: &[String],
) {
    if obj_bytes.len() >= 8 {
        if let Some((from_obj, _, _)) = parse_form_control_header(obj_bytes, 0) {
            apply_container_props_to_control(ctrl, &from_obj);
        }
    }
    let Some(mp_path) = find_child_storage_by_id(comp, parent_storage, site.id) else {
        return;
    };
    let parsed_mp = parse_container_storage(comp, &mp_path, inherited_class_table);
    if let Some(ref mp) = parsed_mp {
        apply_container_props_to_control(ctrl, mp);
    }

    if let Some(mp_o) = read_stream_bytes(comp, &format!("{}/o", mp_path)) {
        if mp_o.len() >= 8 {
            let mut tab_helper = FormControl {
                name: String::new(),
                control_type: "TabStrip".into(),
                id: 0,
                left: 0.0,
                top: 0.0,
                width: 0.0,
                height: 0.0,
                caption: String::new(),
                value: String::new(),
                back_color: String::new(),
                fore_color: String::new(),
                border_color: String::new(),
                back_style: 1,
                border_style: 0,
                special_effect: 0,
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
                font_name: String::new(),
                font_size: 0.0,
                font_bold: false,
                font_italic: false,
                font_underline: false,
                picture_data_url: String::new(),
                picture_asset: String::new(),
                tab_captions: Vec::new(),
                active_tab_index: 0,
                widget_props: BTreeMap::new(),
                activex_info: None,
                children: Vec::new(),
            };
            parse_tab_strip(&mut tab_helper, &mp_o);
            if !tab_helper.tab_captions.is_empty() {
                ctrl.tab_captions = tab_helper.tab_captions;
            }
            ctrl.active_tab_index = tab_helper.active_tab_index;
            if ctrl.width <= 1.0 && tab_helper.width > 1.0 {
                ctrl.width = tab_helper.width;
            }
            if ctrl.height <= 1.0 && tab_helper.height > 1.0 {
                ctrl.height = tab_helper.height;
            }
        }
    }

    let mut pages: Vec<FormControl> = parsed_mp
        .map(|mp| {
            mp.children
                .into_iter()
                .filter(|c| c.control_type.eq_ignore_ascii_case("Page"))
                .collect()
        })
        .unwrap_or_default();

    // Site order in `f` is not the tab order (pages can be dragged in the designer). The `x` stream ends
    // with the page IDs in tab order; captions in `o` follow that order too.
    if let Some(x) = read_stream_bytes(comp, &format!("{}/x", mp_path)) {
        let order = tab_order_from_x(&x, pages.len());
        if pages.iter().all(|p| order.contains(&p.id)) {
            pages.sort_by_key(|p| order.iter().position(|id| *id == p.id));
        }
    }

    for (i, p) in pages.iter_mut().enumerate() {
        if let Some(cap) = ctrl.tab_captions.get(i) {
            if !cap.is_empty() {
                p.caption = cap.clone();
            }
        }
        if p.caption.is_empty() {
            p.caption = p.name.clone();
        }
    }
    if ctrl.tab_captions.is_empty() && !pages.is_empty() {
        ctrl.tab_captions = pages.iter().map(|p| p.caption.clone()).collect();
    }
    ctrl.children = pages;
}

/// Page IDs in tab order: the last `count` little-endian i32 values of a MultiPage `x` stream (MS-OFORMS 2.2.6).
fn tab_order_from_x(x: &[u8], count: usize) -> Vec<i32> {
    if count == 0 || x.len() < count * 4 {
        return Vec::new();
    }
    x[x.len() - count * 4..]
        .chunks_exact(4)
        .map(|c| i32::from_le_bytes([c[0], c[1], c[2], c[3]]))
        .collect()
}

#[cfg(test)]
mod tab_order_tests {
    use super::tab_order_from_x;

    #[test]
    fn page_ids_come_from_the_tail_of_x() {
        let mut x = vec![0u8, 2, 12, 0, 6, 0, 0, 0, 3, 0, 0, 0, 18, 0, 0, 0];
        for id in [245i32, 246, 541] {
            x.extend_from_slice(&id.to_le_bytes());
        }
        assert_eq!(tab_order_from_x(&x, 3), vec![245, 246, 541]);
        assert!(tab_order_from_x(&x[..4], 3).is_empty());
    }
}

fn populate_page_control<R: Read + Seek>(
    ctrl: &mut FormControl,
    comp: &mut cfb::CompoundFile<R>,
    parent_storage: &str,
    site: &ParsedSite,
    inherited_class_table: &[String],
) {
    if let Some(page_path) = find_child_storage_by_id(comp, parent_storage, site.id) {
        if let Some(nested) = parse_container_storage(comp, &page_path, inherited_class_table) {
            apply_container_props_to_control(ctrl, &nested);
            ctrl.children = nested.children;
        }
    }
}

fn apply_container_props_to_control(ctrl: &mut FormControl, src: &ParsedFormContainer) {
    if src.width > 1.0 {
        ctrl.width = round1(src.width);
    }
    if src.height > 1.0 {
        ctrl.height = round1(src.height);
    }
    if !src.caption.is_empty() {
        ctrl.caption = src.caption.clone();
    }
    if !src.back_color.is_empty() {
        ctrl.back_color = src.back_color.clone();
    }
    if !src.fore_color.is_empty() {
        ctrl.fore_color = src.fore_color.clone();
    }
    if !src.border_color.is_empty() {
        ctrl.border_color = src.border_color.clone();
    }
    if !src.font_name.is_empty() {
        ctrl.font_name = src.font_name.clone();
    }
    if src.font_size > 0.0 {
        ctrl.font_size = src.font_size;
    }
    ctrl.font_bold |= src.font_bold;
    ctrl.font_italic |= src.font_italic;
    ctrl.font_underline |= src.font_underline;
    ctrl.enabled = src.enabled;
}

fn find_child_storage_by_id<R: Read + Seek>(
    comp: &cfb::CompoundFile<R>,
    parent_storage: &str,
    id: i32,
) -> Option<String> {
    if id <= 0 {
        return None;
    }
    let p2 = format!("{}/i{:02}", parent_storage, id);
    if comp.is_storage(&p2) {
        return Some(p2);
    }
    let p1 = format!("{}/i{}", parent_storage, id);
    if comp.is_storage(&p1) {
        return Some(p1);
    }
    None
}

fn parse_form_control_header(
    data: &[u8],
    offset: usize,
) -> Option<(ParsedFormContainer, usize, bool)> {
    if offset + 8 > data.len() {
        return None;
    }
    let cb_form = read_u16(data, offset + 2) as usize;
    let header_end = (offset + 4 + cb_form).min(data.len());
    let prop_mask = read_u32(data, offset + 4);

    let mut res = ParsedFormContainer {
        enabled: true,
        ..Default::default()
    };
    let mut r = AlignedReader::new(data, offset + 8, header_end);

    let mut bool_props = 0x0000_0004u32;
    let mut caption_len = 0u32;
    let mut has_mouse_icon = false;
    let mut has_font = false;
    let mut has_picture = false;

    if has_bit(prop_mask, 1) {
        res.back_color = ole_color_to_css_hex(r.read_u32(), "#F0F0F0");
    }
    if has_bit(prop_mask, 2) {
        res.fore_color = ole_color_to_css_hex(r.read_u32(), "#000000");
    }
    if has_bit(prop_mask, 3) {
        let _ = r.read_u32(); // NextAvailableID
    }
    if has_bit(prop_mask, 6) {
        bool_props = r.read_u32();
    }
    if has_bit(prop_mask, 7) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 8) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 9) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 13) {
        let _ = r.read_u32();
    }
    if has_bit(prop_mask, 15) {
        let _ = r.read_u16();
        has_mouse_icon = true;
    }
    if has_bit(prop_mask, 16) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 17) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 18) {
        res.border_color = ole_color_to_css_hex(r.read_u32(), "#808080");
    }
    if has_bit(prop_mask, 19) {
        caption_len = r.read_u32();
    }
    if has_bit(prop_mask, 20) {
        let _ = r.read_u16();
        has_font = true;
    }
    if has_bit(prop_mask, 21) {
        let _ = r.read_u16();
        has_picture = true;
    }
    if has_bit(prop_mask, 22) {
        let _ = r.read_u32();
    }
    if has_bit(prop_mask, 23) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 24) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 25) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 26) {
        let _ = r.read_u32();
    }
    if has_bit(prop_mask, 27) {
        let _ = r.read_u32();
    }

    res.enabled = (bool_props & 0x0000_0004) != 0;
    let has_class_table = (bool_props & 0x0000_8000) == 0;

    r.align(4);
    if has_bit(prop_mask, 10) {
        let w = r.read_i32();
        let h = r.read_i32();
        if w > 0 {
            res.width = w as f64 * HIMETRIC_TO_PX;
        }
        if h > 0 {
            res.height = h as f64 * HIMETRIC_TO_PX;
        }
    }
    if has_bit(prop_mask, 11) {
        let _ = r.read_i32();
        let _ = r.read_i32();
    }
    if has_bit(prop_mask, 12) {
        let _ = r.read_i32();
        let _ = r.read_i32();
    }
    if has_bit(prop_mask, 19) {
        res.caption = r.read_oforms_string(caption_len);
    }

    let mut stream_pos = header_end;
    if has_mouse_icon {
        let (np, _) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
    }
    if has_font {
        let (np, font) = parse_guid_and_font(data, stream_pos);
        stream_pos = np;
        if let Some(f) = font {
            res.font_name = f.name;
            res.font_size = f.size;
            res.font_bold = f.bold;
            res.font_italic = f.italic;
            res.font_underline = f.underline;
        }
    }
    if has_picture {
        let (np, _) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
    }

    Some((res, stream_pos, has_class_table))
}

fn parse_ole_site(data: &[u8], offset: usize, cb_site: usize) -> Option<ParsedSite> {
    let end = (offset + 4 + cb_site).min(data.len());
    if offset + 8 > end {
        return None;
    }
    let prop_mask = read_u32(data, offset + 4);
    let mut r = AlignedReader::new(data, offset + 8, end);
    let mut site = ParsedSite {
        bit_flags: 0x0000_0033,
        ..Default::default()
    };

    let (mut name_len, mut tag_len, mut tip_len, mut lic_len, mut ctrl_src_len, mut row_src_len) =
        (0u32, 0u32, 0u32, 0u32, 0u32, 0u32);

    if has_bit(prop_mask, 0) {
        name_len = r.read_u32();
    }
    if has_bit(prop_mask, 1) {
        tag_len = r.read_u32();
    }
    if has_bit(prop_mask, 2) {
        site.id = r.read_i32();
    }
    if has_bit(prop_mask, 3) {
        let _ = r.read_i32();
    }
    if has_bit(prop_mask, 4) {
        site.bit_flags = r.read_u32();
    }
    if has_bit(prop_mask, 5) {
        site.object_stream_size = r.read_u32();
    }
    if has_bit(prop_mask, 6) {
        site.tab_index = r.read_i16();
    }
    if has_bit(prop_mask, 7) {
        site.clsid_cache_index = r.read_u16();
    }
    if has_bit(prop_mask, 9) {
        let _ = r.read_u16();
    }
    if has_bit(prop_mask, 11) {
        tip_len = r.read_u32();
    }
    if has_bit(prop_mask, 12) {
        lic_len = r.read_u32();
    }
    if has_bit(prop_mask, 13) {
        ctrl_src_len = r.read_u32();
    }
    if has_bit(prop_mask, 14) {
        row_src_len = r.read_u32();
    }

    r.align(4);
    if has_bit(prop_mask, 0) {
        site.name = r.read_oforms_string(name_len);
    }
    if has_bit(prop_mask, 1) {
        site.tag = r.read_oforms_string(tag_len);
    }
    if has_bit(prop_mask, 8) {
        site.left_himetric = r.read_i32();
        site.top_himetric = r.read_i32();
    }
    if has_bit(prop_mask, 11) {
        site.control_tip_text = r.read_oforms_string(tip_len);
    }
    if has_bit(prop_mask, 12) {
        let _ = r.read_oforms_string(lic_len);
    }
    if has_bit(prop_mask, 13) {
        let _ = r.read_oforms_string(ctrl_src_len);
    }
    if has_bit(prop_mask, 14) {
        let _ = r.read_oforms_string(row_src_len);
    }

    Some(site)
}

fn parse_label_or_button(ctrl: &mut FormControl, data: &[u8], is_button: bool) {
    if data.len() < 8 {
        return;
    }
    let cb = read_u16(data, 2) as usize;
    let header_end = (4 + cb).min(data.len());
    let prop_mask = read_u32(data, 4);
    let mut r = AlignedReader::new(data, 8, header_end);

    let mut various_bits = 0x0080_001Bu32;
    let mut caption_len = 0u32;
    let mut has_picture = false;
    let mut has_mouse_icon = false;

    if has_bit(prop_mask, 0) {
        ctrl.fore_color = ole_color_to_css_hex(r.read_u32(), "#000000");
    }
    if has_bit(prop_mask, 1) {
        ctrl.back_color = ole_color_to_css_hex(r.read_u32(), "#F0F0F0");
    }
    if has_bit(prop_mask, 2) {
        various_bits = r.read_u32();
    }
    if has_bit(prop_mask, 3) {
        caption_len = r.read_u32();
    }
    if has_bit(prop_mask, 4) {
        let _ = r.read_u32();
    }
    if has_bit(prop_mask, 6) {
        let _ = r.read_u8();
    }

    if !is_button {
        if has_bit(prop_mask, 7) {
            ctrl.border_color = ole_color_to_css_hex(r.read_u32(), "#808080");
        }
        if has_bit(prop_mask, 8) {
            ctrl.border_style = r.read_u16() as i32;
        }
        if has_bit(prop_mask, 9) {
            ctrl.special_effect = r.read_u16() as i32;
        }
        if has_bit(prop_mask, 10) {
            let _ = r.read_u16();
            has_picture = true;
        }
        if has_bit(prop_mask, 11) {
            let _ = r.read_u16();
        }
        if has_bit(prop_mask, 12) {
            let _ = r.read_u16();
            has_mouse_icon = true;
        }
    } else {
        if has_bit(prop_mask, 7) {
            let _ = r.read_u16();
            has_picture = true;
        }
        if has_bit(prop_mask, 8) {
            let _ = r.read_u16();
        }
        if has_bit(prop_mask, 10) {
            let _ = r.read_u16();
            has_mouse_icon = true;
        }
    }

    ctrl.enabled = (various_bits & 0x0000_0002) != 0;
    ctrl.back_style = if (various_bits & 0x0000_0008) != 0 { 1 } else { 0 };
    ctrl.word_wrap = (various_bits & 0x0080_0000) != 0;

    r.align(4);
    if has_bit(prop_mask, 3) {
        ctrl.caption = r.read_oforms_string(caption_len);
    }
    if has_bit(prop_mask, 5) {
        ctrl.width = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
        ctrl.height = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
    }

    let mut stream_pos = header_end;
    if has_picture {
        let (np, pic) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
        if !pic.is_empty() {
            ctrl.picture_data_url = pic;
        }
    }
    if has_mouse_icon {
        let (np, _) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
    }
    try_read_trailing_font(ctrl, data, stream_pos);
}

fn parse_morph_data_control(ctrl: &mut FormControl, clsid_idx: u16, data: &[u8]) {
    ctrl.control_type = match clsid_idx {
        24 => "ListBox",
        25 => "ComboBox",
        26 => "CheckBox",
        27 => "OptionButton",
        28 => "ToggleButton",
        _ => "TextBox",
    }
    .into();

    if data.len() < 12 {
        return;
    }
    let cb = read_u16(data, 2) as usize;
    let header_end = (4 + cb).min(data.len());
    let prop_mask = read_u64(data, 4);
    let mut r = AlignedReader::new(data, 12, header_end);

    let mut various_bits = 0x0080_001Bu32;
    let mut display_style = 0u8;
    let (mut value_len, mut caption_len, mut group_len) = (0u32, 0u32, 0u32);
    let (mut has_mouse_icon, mut has_picture) = (false, false);

    if has_bit64(prop_mask, 0) {
        various_bits = r.read_u32();
    }
    if has_bit64(prop_mask, 1) {
        ctrl.back_color = ole_color_to_css_hex(r.read_u32(), "#FFFFFF");
    }
    if has_bit64(prop_mask, 2) {
        ctrl.fore_color = ole_color_to_css_hex(r.read_u32(), "#000000");
    }
    if has_bit64(prop_mask, 3) {
        let _ = r.read_u32();
    }
    if has_bit64(prop_mask, 4) {
        ctrl.border_style = r.read_u8() as i32;
    }
    if has_bit64(prop_mask, 5) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 6) {
        display_style = r.read_u8();
    }
    if has_bit64(prop_mask, 7) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 9) {
        let pw = r.read_u16();
        if pw > 0 {
            if let Some(ch) = char::from_u32(pw as u32) {
                ctrl.password_char = ch.to_string();
            }
        }
    }
    if has_bit64(prop_mask, 10) {
        let _ = r.read_u32();
    }
    if has_bit64(prop_mask, 11) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 12) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 13) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 14) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 15) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 16) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 17) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 18) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 20) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 21) {
        let _ = r.read_u8();
    }
    if has_bit64(prop_mask, 22) {
        value_len = r.read_u32();
    }
    if has_bit64(prop_mask, 23) {
        caption_len = r.read_u32();
    }
    if has_bit64(prop_mask, 24) {
        let _ = r.read_u32();
    }
    if has_bit64(prop_mask, 25) {
        ctrl.border_color = ole_color_to_css_hex(r.read_u32(), "#808080");
    }
    if has_bit64(prop_mask, 26) {
        ctrl.special_effect = r.read_u32() as i32;
    }
    if has_bit64(prop_mask, 27) {
        let _ = r.read_u16();
        has_mouse_icon = true;
    }
    if has_bit64(prop_mask, 28) {
        let _ = r.read_u16();
        has_picture = true;
    }
    if has_bit64(prop_mask, 29) {
        let _ = r.read_u16();
    }
    if has_bit64(prop_mask, 32) {
        group_len = r.read_u32();
    }

    if display_style > 0 {
        ctrl.control_type = match display_style {
            1 => "TextBox".into(),
            2 => "ListBox".into(),
            3 | 7 => "ComboBox".into(),
            4 => "CheckBox".into(),
            5 => "OptionButton".into(),
            6 => "ToggleButton".into(),
            _ => ctrl.control_type.clone(),
        };
    }

    ctrl.enabled = (various_bits & 0x0000_0002) != 0;
    ctrl.back_style = if (various_bits & 0x0000_0008) != 0 { 1 } else { 0 };
    ctrl.multi_line = (various_bits & 0x0020_0000) != 0;
    ctrl.word_wrap = (various_bits & 0x0080_0000) != 0;

    r.align(4);
    if has_bit64(prop_mask, 8) {
        ctrl.width = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
        ctrl.height = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
    }
    if has_bit64(prop_mask, 22) {
        ctrl.value = r.read_oforms_string(value_len);
    }
    if has_bit64(prop_mask, 23) {
        ctrl.caption = r.read_oforms_string(caption_len);
    }
    if has_bit64(prop_mask, 32) {
        ctrl.group_name = r.read_oforms_string(group_len);
    }

    let mut stream_pos = header_end;
    if has_mouse_icon {
        let (np, _) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
    }
    if has_picture {
        let (np, pic) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
        if !pic.is_empty() {
            ctrl.picture_data_url = pic;
        }
    }
    try_read_trailing_font(ctrl, data, stream_pos);
}

fn parse_image_control(ctrl: &mut FormControl, data: &[u8]) {
    if data.len() < 8 {
        return;
    }
    let cb = read_u16(data, 2) as usize;
    let header_end = (4 + cb).min(data.len());
    let prop_mask = read_u32(data, 4);
    let mut r = AlignedReader::new(data, 8, header_end);
    let (mut has_picture, mut has_mouse_icon) = (false, false);

    if has_bit(prop_mask, 3) {
        ctrl.border_color = ole_color_to_css_hex(r.read_u32(), "#808080");
    }
    if has_bit(prop_mask, 4) {
        ctrl.back_color = ole_color_to_css_hex(r.read_u32(), "#F0F0F0");
    }
    if has_bit(prop_mask, 5) {
        ctrl.border_style = r.read_u8() as i32;
    }
    if has_bit(prop_mask, 6) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 7) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 8) {
        ctrl.special_effect = r.read_u8() as i32;
    }
    if has_bit(prop_mask, 10) {
        let _ = r.read_u16();
        has_picture = true;
    }
    if has_bit(prop_mask, 11) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 12) {
        let _ = r.read_u8();
    }
    if has_bit(prop_mask, 13) {
        let bits = r.read_u32();
        ctrl.enabled = (bits & 0x0000_0002) != 0;
        ctrl.back_style = if (bits & 0x0000_0008) != 0 { 1 } else { 0 };
    }
    if has_bit(prop_mask, 14) {
        let _ = r.read_u16();
        has_mouse_icon = true;
    }

    r.align(4);
    if has_bit(prop_mask, 9) {
        ctrl.width = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
        ctrl.height = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
    }

    let mut stream_pos = header_end;
    if has_picture {
        let (np, pic) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
        if !pic.is_empty() {
            ctrl.picture_data_url = pic;
        }
    }
    if has_mouse_icon {
        let _ = skip_guid_and_picture(data, stream_pos);
    }
}

fn parse_spin_or_scroll(ctrl: &mut FormControl, data: &[u8], is_scroll_bar: bool) {
    if data.len() < 8 {
        return;
    }
    let cb = read_u16(data, 2) as usize;
    let header_end = (4 + cb).min(data.len());
    let prop_mask = read_u32(data, 4);
    let mut r = AlignedReader::new(data, 8, header_end);

    if has_bit(prop_mask, 0) {
        ctrl.fore_color = ole_color_to_css_hex(r.read_u32(), "#000000");
    }
    if has_bit(prop_mask, 1) {
        ctrl.back_color = ole_color_to_css_hex(r.read_u32(), "#F0F0F0");
    }
    if has_bit(prop_mask, 2) {
        ctrl.enabled = (r.read_u32() & 0x0000_0002) != 0;
    }

    if is_scroll_bar {
        if has_bit(prop_mask, 4) { let _ = r.read_u8(); }
        if has_bit(prop_mask, 5) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 6) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 7) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 9) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 10) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 11) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 12) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 13) { ctrl.orientation = r.read_i32(); }
    } else {
        if has_bit(prop_mask, 5) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 6) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 7) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 8) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 9) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 10) { let _ = r.read_i32(); }
        if has_bit(prop_mask, 11) { ctrl.orientation = r.read_i32(); }
    }

    r.align(4);
    if has_bit(prop_mask, 3) {
        ctrl.width = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
        ctrl.height = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
    }
}

fn parse_tab_strip(ctrl: &mut FormControl, data: &[u8]) {
    if data.len() < 8 {
        return;
    }
    let cb = read_u16(data, 2) as usize;
    let header_end = (4 + cb).min(data.len());
    let prop_mask = read_u32(data, 4);
    let mut r = AlignedReader::new(data, 8, header_end);

    let mut tab_data_size = 0u32;
    let mut tab_count = 0u32;
    let mut has_mouse_icon = false;

    if has_bit(prop_mask, 0) { ctrl.active_tab_index = r.read_i32().max(0); }
    if has_bit(prop_mask, 1) { ctrl.back_color = ole_color_to_css_hex(r.read_u32(), "#F0F0F0"); }
    if has_bit(prop_mask, 2) { ctrl.fore_color = ole_color_to_css_hex(r.read_u32(), "#000000"); }
    if has_bit(prop_mask, 5) { tab_data_size = r.read_u32(); }
    if has_bit(prop_mask, 6) { let _ = r.read_u8(); }
    if has_bit(prop_mask, 8) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 9) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 10) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 11) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 12) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 13) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 15) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 17) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 18) { ctrl.enabled = (r.read_u32() & 0x0000_0002) != 0; }
    if has_bit(prop_mask, 19) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 20) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 21) { tab_count = r.read_u32(); }
    if has_bit(prop_mask, 22) { let _ = r.read_u32(); }
    if has_bit(prop_mask, 24) {
        let _ = r.read_u16();
        has_mouse_icon = true;
    }

    r.align(4);
    if has_bit(prop_mask, 4) {
        ctrl.width = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
        ctrl.height = round1(r.read_i32() as f64 * HIMETRIC_TO_PX);
    }

    if has_bit(prop_mask, 5) && tab_data_size > 0 {
        let items_end = (r.pos + tab_data_size as usize).min(header_end);
        let max_tabs = if tab_count > 0 { tab_count.min(64) as usize } else { 64 };
        while r.pos + 4 <= items_end && ctrl.tab_captions.len() < max_tabs {
            let count_with_flag = r.read_u32();
            ctrl.tab_captions.push(r.read_tabstrip_string(count_with_flag));
        }
    }

    let mut stream_pos = header_end;
    if has_mouse_icon {
        let (np, _) = skip_guid_and_picture(data, stream_pos);
        stream_pos = np;
    }
    try_read_trailing_font(ctrl, data, stream_pos);
}

fn try_read_trailing_font(ctrl: &mut FormControl, data: &[u8], start_pos: usize) {
    if start_pos + 8 > data.len() {
        return;
    }
    let (_, mut font) = parse_guid_and_font(data, start_pos);
    if font.is_none() && data[start_pos] == 0x00 && data[start_pos + 1] == 0x02 {
        let (_, f) = parse_raw_text_props(data, start_pos);
        font = f;
    }
    if let Some(f) = font {
        if !f.name.is_empty() {
            ctrl.font_name = f.name;
        }
        if f.size > 0.0 {
            ctrl.font_size = f.size;
        }
        ctrl.font_bold = f.bold;
        ctrl.font_italic = f.italic;
        ctrl.font_underline = f.underline;
        if !f.text_align.is_empty() {
            ctrl.text_align = f.text_align;
        }
    }
}

fn parse_guid_and_font(data: &[u8], offset: usize) -> (usize, Option<ParsedFont>) {
    if offset + 16 > data.len() {
        return (offset, None);
    }
    if &data[offset..offset + 16] == TEXT_PROPS_GUID {
        return parse_raw_text_props(data, offset + 16);
    }
    if &data[offset..offset + 16] == STD_FONT_GUID {
        let p = offset + 16;
        if p + 11 > data.len() {
            return (offset, None);
        }
        let attrs = data[p + 3];
        let weight = read_u16(data, p + 4);
        let size10k = read_u32(data, p + 6);
        let name_len = data[p + 10] as usize;
        let name_start = p + 11;
        let name = if name_start + name_len <= data.len() {
            decode_mbcs(&data[name_start..name_start + name_len], 936)
        } else {
            String::new()
        };
        let font = ParsedFont {
            name,
            size: if size10k > 0 { round1(size10k as f64 / 10000.0) } else { 9.0 },
            bold: (attrs & 0x01) != 0 || weight >= 700,
            italic: (attrs & 0x02) != 0,
            underline: (attrs & 0x04) != 0,
            text_align: String::new(),
        };
        return ((name_start + name_len).min(data.len()), Some(font));
    }
    (offset, None)
}

fn parse_raw_text_props(data: &[u8], p: usize) -> (usize, Option<ParsedFont>) {
    if p + 8 > data.len() {
        return (p, None);
    }
    let cb = read_u16(data, p + 2) as usize;
    let end = (p + 4 + cb).min(data.len());
    let mask = read_u32(data, p + 4);
    let mut r = AlignedReader::new(data, p + 8, end);

    let mut font = ParsedFont::default();
    let mut name_len = 0u32;

    if has_bit(mask, 0) { name_len = r.read_u32(); }
    if has_bit(mask, 1) {
        let eff = r.read_u32();
        font.bold = (eff & 0x01) != 0;
        font.italic = (eff & 0x02) != 0;
        font.underline = (eff & 0x04) != 0;
    }
    if has_bit(mask, 2) {
        let twips = r.read_i32();
        if twips > 0 {
            font.size = round1(twips as f64 / 20.0);
        }
    }
    if has_bit(mask, 3) { let _ = r.read_i32(); }
    if has_bit(mask, 4) { let _ = r.read_u8(); }
    if has_bit(mask, 5) { let _ = r.read_u8(); }
    if has_bit(mask, 6) {
        font.text_align = match r.read_u8() {
            2 => "right".into(),
            3 => "center".into(),
            _ => "left".into(),
        };
    }
    if has_bit(mask, 7) {
        let weight = r.read_u16();
        if weight >= 700 {
            font.bold = true;
        }
    }

    r.align(4);
    if has_bit(mask, 0) {
        font.name = r.read_oforms_string(name_len);
    }
    (end, Some(font))
}

fn skip_guid_and_picture(data: &[u8], offset: usize) -> (usize, String) {
    if offset + 24 > data.len() {
        return (offset, String::new());
    }
    if &data[offset..offset + 16] != STD_PICTURE_GUID {
        return (offset, String::new());
    }
    let p = offset + 16;
    let preamble = read_u32(data, p);
    let pic_size = read_u32(data, p + 4) as usize;
    let img_start = p + 8;
    if preamble != 0x0000_746C || img_start + pic_size > data.len() {
        return (offset, String::new());
    }
    let mut url = String::new();
    if (4..=4 * 1024 * 1024).contains(&pic_size) {
        let slice = &data[img_start..img_start + pic_size];
        if let Some(mime) = detect_image_mime(slice) {
            let b64 = base64::engine::general_purpose::STANDARD.encode(slice);
            url = format!("data:{};base64,{}", mime, b64);
        }
    }
    (img_start + pic_size, url)
}

pub fn detect_image_mime(slice: &[u8]) -> Option<&'static str> {
    if slice.len() >= 2 && slice[0] == 0x42 && slice[1] == 0x4D {
        return Some("image/bmp");
    }
    if slice.len() >= 4 && slice[0..4] == [0x89, 0x50, 0x4E, 0x47] {
        return Some("image/png");
    }
    if slice.len() >= 3 && slice[0..3] == [0xFF, 0xD8, 0xFF] {
        return Some("image/jpeg");
    }
    if slice.len() >= 4 && slice[0..4] == [0x47, 0x49, 0x46, 0x38] {
        return Some("image/gif");
    }
    None
}

fn has_bit(mask: u32, bit: u32) -> bool {
    (mask & (1u32 << bit)) != 0
}
fn has_bit64(mask: u64, bit: u32) -> bool {
    (mask & (1u64 << bit)) != 0
}
fn read_u16(b: &[u8], pos: usize) -> u16 {
    u16::from_le_bytes([b[pos], b[pos + 1]])
}
fn read_u32(b: &[u8], pos: usize) -> u32 {
    u32::from_le_bytes([b[pos], b[pos + 1], b[pos + 2], b[pos + 3]])
}
fn read_u64(b: &[u8], pos: usize) -> u64 {
    (read_u32(b, pos) as u64) | ((read_u32(b, pos + 4) as u64) << 32)
}
fn round1(v: f64) -> f64 {
    (v * 10.0).round() / 10.0
}

struct AlignedReader<'a> {
    data: &'a [u8],
    base: usize,
    end: usize,
    pos: usize,
}

impl<'a> AlignedReader<'a> {
    fn new(data: &'a [u8], start: usize, end: usize) -> Self {
        Self {
            data,
            base: start,
            end: end.min(data.len()),
            pos: start,
        }
    }

    fn align(&mut self, boundary: usize) {
        let rel = self.pos - self.base;
        let aligned = (rel + boundary - 1) & !(boundary - 1);
        self.pos = (self.base + aligned).min(self.end);
    }

    fn read_u8(&mut self) -> u8 {
        if self.pos + 1 > self.end {
            return 0;
        }
        let v = self.data[self.pos];
        self.pos += 1;
        v
    }

    fn read_u16(&mut self) -> u16 {
        self.align(2);
        if self.pos + 2 > self.end {
            self.pos = self.end;
            return 0;
        }
        let v = read_u16(self.data, self.pos);
        self.pos += 2;
        v
    }

    fn read_i16(&mut self) -> i16 {
        self.read_u16() as i16
    }

    fn read_u32(&mut self) -> u32 {
        self.align(4);
        if self.pos + 4 > self.end {
            self.pos = self.end;
            return 0;
        }
        let v = read_u32(self.data, self.pos);
        self.pos += 4;
        v
    }

    fn read_i32(&mut self) -> i32 {
        self.read_u32() as i32
    }

    fn read_oforms_string(&mut self, count_with_flag: u32) -> String {
        let compressed = (count_with_flag & 0x8000_0000) != 0;
        let byte_len = (count_with_flag & 0x7FFF_FFFF) as usize;
        if byte_len == 0 {
            return String::new();
        }
        self.align(4);
        let avail = byte_len.min(self.end.saturating_sub(self.pos));
        if avail == 0 {
            return String::new();
        }
        let s = if compressed {
            self.data[self.pos..self.pos + avail]
                .iter()
                .map(|&b| b as char)
                .collect::<String>()
        } else {
            let even = avail & !1;
            let units: Vec<u16> = self.data[self.pos..self.pos + even]
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        };
        self.pos += avail;
        self.align(4);
        s.trim_end_matches('\0').to_string()
    }

    fn read_tabstrip_string(&mut self, count_with_flag: u32) -> String {
        let compressed = (count_with_flag & 0x8000_0000) != 0;
        let raw_count = (count_with_flag & 0x7FFF_FFFF) as usize;
        if raw_count == 0 {
            return String::new();
        }
        let byte_len = if compressed { raw_count } else { raw_count * 2 };
        let avail = byte_len.min(self.end.saturating_sub(self.pos));
        if avail == 0 {
            return String::new();
        }
        let s = if compressed {
            self.data[self.pos..self.pos + avail]
                .iter()
                .map(|&b| b as char)
                .collect::<String>()
        } else {
            let even = avail & !1;
            let units: Vec<u16> = self.data[self.pos..self.pos + even]
                .chunks_exact(2)
                .map(|c| u16::from_le_bytes([c[0], c[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        };
        self.pos += avail;
        self.align(4);
        s.trim_end_matches('\0').to_string()
    }
}
