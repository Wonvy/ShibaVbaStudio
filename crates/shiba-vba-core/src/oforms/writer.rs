use crate::error::{Result, ShibaError};
use crate::model::{FormControl, UserFormLayout};
use crate::oforms::clsid::{
    css_hex_to_ole_color, CLSID_FRAME, CLSID_MULTIPAGE, CLSID_USERFORM, PX_TO_HIMETRIC,
    STD_FONT_GUID, STD_PICTURE_GUID,
};
use crate::ovba::charset::replace_unmappable;
use crate::ovba::codec::write_stream_bytes;
use crate::ovba::dir_stream::encode_mbcs;
use crate::widgets;
use base64::Engine;
use std::collections::HashMap;
use std::io::{Read, Seek, Write};

/// Writes a declarative `UserFormLayout` (including nested Frame/MultiPage and Shiba cross-platform
/// self-drawn widgets compiled down to standard MSForms.Frame/Label!) directly into a CFB `vbaProject.bin`
/// storage following `[MS-OFORMS]`. 100% pure Rust, zero Office COM dependency — works identically on macOS & Windows!
pub fn write_form_to_cfb<RW: Read + Write + Seek>(
    comp: &mut cfb::CompoundFile<RW>,
    layout: &UserFormLayout,
    assets: &HashMap<String, Vec<u8>>,
    code_page: u16,
) -> Result<()> {
    let form_path = format!("/{}", layout.name.trim());
    comp.create_storage(&form_path)
        .map_err(|e| ShibaError::Build(format!("Failed to create form storage {}: {}", form_path, e)))?;

    // 0. Write authentic OLE \x01CompObj stream for root UserForm storage
    // (In real Office vbaProject.bin, root UserForm storage leaves storage CLSID zeroed
    //  and writes zero CLSID + empty ProgID in \x01CompObj; child iXX containers carry their CLSID.)
    write_stream_bytes(
        comp,
        &format!("{}/\x01CompObj", form_path),
        &build_comp_obj_stream(
            &[0u8; 16],
            "Microsoft Forms 2.0 Form",
            "",
        ),
    )?;

    // 1. Write \x03VBFrame metadata stream (must NOT contain OleObjectBlob=".frx" inside CFB!)
    let width_twips = (layout.width.max(60.0) * 15.0).round() as i32;
    let height_twips = (layout.height.max(40.0) * 15.0).round() as i32;
    let escaped_cap = layout.caption.replace('"', "\"\"");
    let vbframe_text = format!(
        "VERSION 5.00\r\nBegin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} {} \r\n   Caption         =   \"{}\"\r\n   ClientHeight    =   {}\r\n   ClientLeft      =   120\r\n   ClientTop       =   465\r\n   ClientWidth     =   {}\r\n   StartUpPosition =   1  'CenterOwner\r\n   TypeInfoVer     =   1\r\nEnd\r\n",
        layout.name.trim(),
        escaped_cap,
        height_twips,
        width_twips,
    );
    write_stream_bytes(
        comp,
        &format!("{}/\x03VBFrame", form_path),
        &encode_mbcs(&replace_unmappable(&vbframe_text, code_page), code_page),
    )?;

    // 2. Materialize all Shiba self-drawn widgets down to 100% pure MSForms controls!
    let lowered_controls: Vec<FormControl> = layout
        .controls
        .iter()
        .map(widgets::lower_control_to_pure_msforms)
        .collect();

    // 3. Assign deterministic unique IDs across the form tree and write f / o / iXX storages
    let mut next_id = 1i32;
    write_container_storage(
        comp,
        &form_path,
        &ContainerSpec {
            width: layout.width,
            height: layout.height,
            caption: String::new(),
            back_color: layout.back_color.clone(),
            fore_color: layout.fore_color.clone(),
            border_color: String::new(),
            border_style: 0,
            special_effect: 0,
            font_name: layout.font_name.clone(),
            font_size: layout.font_size,
            font_bold: false,
            font_italic: false,
            font_underline: false,
            enabled: true,
            is_root_form: true,
        },
        &lowered_controls,
        assets,
        &mut next_id,
        code_page,
    )?;

    Ok(())
}

struct ContainerSpec {
    width: f64,
    height: f64,
    caption: String,
    back_color: String,
    fore_color: String,
    border_color: String,
    border_style: u8,
    special_effect: u8,
    font_name: String,
    font_size: f64,
    font_bold: bool,
    font_italic: bool,
    font_underline: bool,
    enabled: bool,
    is_root_form: bool,
}

fn write_container_storage<RW: Read + Write + Seek>(
    comp: &mut cfb::CompoundFile<RW>,
    storage_path: &str,
    spec: &ContainerSpec,
    controls: &[FormControl],
    assets: &HashMap<String, Vec<u8>>,
    next_id: &mut i32,
    code_page: u16,
) -> Result<()> {
    let mut o_stream = Vec::new();
    let mut encoded_sites: Vec<Vec<u8>> = Vec::with_capacity(controls.len());

    for (idx, ctrl) in controls.iter().enumerate() {
        let ctrl_id = *next_id;
        *next_id += 1;

        let (clsid_index, obj_bytes) =
            serialize_control_object(comp, storage_path, ctrl, ctrl_id, assets, next_id, code_page)?;
        let obj_size = obj_bytes.len() as u32;
        o_stream.extend_from_slice(&obj_bytes);

        let tab_index = idx as i16;
        let site_bytes = serialize_ole_site(ctrl, ctrl_id, clsid_index, obj_size, tab_index);
        encoded_sites.push(site_bytes);
    }

    // Build `f` stream
    let mut f_stream = serialize_form_control_header(spec, *next_id as u32, code_page);
    if !encoded_sites.is_empty() {
        let count = encoded_sites.len() as u32;
        let mut site_block = Vec::new();
        // SiteDepthsAndTypes: 2 bytes per site (Depth=0, Type=1 OleSiteConcreteControl)
        for _ in 0..encoded_sites.len() {
            site_block.push(0x00);
            site_block.push(0x01);
        }
        while site_block.len() % 4 != 0 {
            site_block.push(0x00);
        }
        for sb in &encoded_sites {
            site_block.extend_from_slice(sb);
            while site_block.len() % 4 != 0 {
                site_block.push(0x00);
            }
        }
        f_stream.extend_from_slice(&count.to_le_bytes());
        f_stream.extend_from_slice(&(site_block.len() as u32).to_le_bytes());
        f_stream.extend_from_slice(&site_block);
    } else {
        // 0 sites
        f_stream.extend_from_slice(&0u32.to_le_bytes());
        f_stream.extend_from_slice(&0u32.to_le_bytes());
    }

    write_stream_bytes(comp, &format!("{}/f", storage_path), &f_stream)?;
    write_stream_bytes(comp, &format!("{}/o", storage_path), &o_stream)?;

    Ok(())
}

/// Builds an authentic OLE `\x01CompObj` stream identifying an MSForms Form / Frame / MultiPage object.
fn build_comp_obj_stream(clsid_le: &[u8; 16], user_type: &str, prog_id: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(120);
    // CompObjHeader: Version=1, ByteOrder=0xFFFE, Format=0x0A03, Reserved=0xFFFFFFFF
    out.extend_from_slice(&[0x01, 0x00, 0xFE, 0xFF, 0x03, 0x0A, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF]);
    out.extend_from_slice(clsid_le);
    let ut = user_type.as_bytes();
    out.extend_from_slice(&((ut.len() + 1) as u32).to_le_bytes());
    out.extend_from_slice(ut);
    out.push(0);
    let clip = b"Embedded Object";
    out.extend_from_slice(&((clip.len() + 1) as u32).to_le_bytes());
    out.extend_from_slice(clip);
    out.push(0);
    if prog_id.is_empty() {
        out.extend_from_slice(&0u32.to_le_bytes());
    } else {
        let pid = prog_id.as_bytes();
        out.extend_from_slice(&((pid.len() + 1) as u32).to_le_bytes());
        out.extend_from_slice(pid);
        out.push(0);
    }
    // Unicode marker (0x71B239F4) + 3 empty lengths
    out.extend_from_slice(&[0xF4, 0x39, 0xB2, 0x71, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    out
}

fn serialize_form_control_header(spec: &ContainerSpec, next_available_id: u32, code_page: u16) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    // bit 1: BackColor
    if !spec.back_color.is_empty() {
        let bg = css_hex_to_ole_color(&spec.back_color, 0x8000_000F);
        prop_mask |= 1 << 1;
        data.write_u32(bg);
    }

    // bit 2: ForeColor
    if !spec.fore_color.is_empty() {
        let fg = css_hex_to_ole_color(&spec.fore_color, 0x8000_0008);
        prop_mask |= 1 << 2;
        data.write_u32(fg);
    }

    // bit 3: NextAvailableID
    prop_mask |= 1 << 3;
    data.write_u32(next_available_id);

    // bit 6: BooleanProperties (bit 2 = ENABLED, bit 15 = DONTSAVECLASSTABLE)
    let mut bool_props: u32 = 0x0000_8000; // DONTSAVECLASSTABLE = true (pure MSForms!)
    if spec.enabled {
        bool_props |= 0x0000_0004;
    }
    prop_mask |= 1 << 6;
    data.write_u32(bool_props);

    // bit 7: BorderStyle
    if spec.border_style != 0 {
        prop_mask |= 1 << 7;
        data.write_u8(spec.border_style);
    }

    // bit 10: DisplayedSize & bit 11: LogicalSize (in ExtraData)
    let w_hi = (spec.width.max(10.0) * PX_TO_HIMETRIC).round() as i32;
    let h_hi = (spec.height.max(10.0) * PX_TO_HIMETRIC).round() as i32;
    prop_mask |= (1 << 10) | (1 << 11);
    extra.write_i32(w_hi);
    extra.write_i32(h_hi);
    extra.write_i32(w_hi);
    extra.write_i32(h_hi);

    // bit 17: SpecialEffect
    if spec.special_effect != 0 {
        prop_mask |= 1 << 17;
        data.write_u8(spec.special_effect);
    }

    // bit 18: BorderColor
    if !spec.border_color.is_empty() {
        prop_mask |= 1 << 18;
        data.write_u32(css_hex_to_ole_color(&spec.border_color, 0x0080_8080));
    }

    // bit 19: Caption
    if !spec.caption.is_empty() {
        prop_mask |= 1 << 19;
        let len_flag = extra.write_oforms_string(&spec.caption);
        data.write_u32(len_flag);
    }

    // bit 20: Font (authentic StdFont stream after header)
    let has_font = !spec.font_name.is_empty() || spec.font_size > 0.0;
    if has_font {
        prop_mask |= 1 << 20;
        data.write_u16(0xFFFF);
    }

    // bit 26: TypeInfoVer / FormShapeCookie (MUST match `TypeInfoVer = 1` in `\x03VBFrame` for root Form!)
    if spec.is_root_form {
        prop_mask |= 1 << 26;
        data.write_u32(1);
    }

    // bit 27: DrawBuffer (default 32000 = 0x7D00 in Office MSForms)
    prop_mask |= 1 << 27;
    data.write_u32(0x0000_7D00);

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb_form = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb_form as usize + 64);
    out.extend_from_slice(&[0x00, 0x04]); // FormControl version 0x0400
    out.extend_from_slice(&cb_form.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);

    if has_font {
        let fname = if spec.font_name.is_empty() { "Microsoft YaHei UI" } else { &spec.font_name };
        let fsize = if spec.font_size > 0.0 { spec.font_size } else { 9.0 };
        append_std_font(
            &mut out,
            fname,
            fsize,
            spec.font_bold,
            spec.font_italic,
            spec.font_underline,
            code_page,
        );
    }

    out
}

/// Writes an authentic OLE `StdFont` (`{0BE35203-8F91-11CE-9DE3-00AA004BB851}`) into `FormStreamData`.
fn append_std_font(
    out: &mut Vec<u8>,
    font_name: &str,
    font_size_pt: f64,
    bold: bool,
    italic: bool,
    underline: bool,
    code_page: u16,
) {
    out.extend_from_slice(&STD_FONT_GUID);
    out.push(0x01); // Version = 1
    let charset: u16 = if code_page == 936 { 134 } else { 1 };
    out.extend_from_slice(&charset.to_le_bytes());
    let mut attrs: u8 = 0;
    if bold { attrs |= 0x01; }
    if italic { attrs |= 0x02; }
    if underline { attrs |= 0x04; }
    out.push(attrs);
    let weight: u16 = if bold { 700 } else { 400 };
    out.extend_from_slice(&weight.to_le_bytes());
    // Size in 1/10000 pt (9.0pt = 90000 = 0x00015F90)
    let size_units = (font_size_pt.max(6.0) * 10000.0).round() as u32;
    out.extend_from_slice(&size_units.to_le_bytes());
    let name_bytes = encode_mbcs(font_name, code_page);
    let name_len = name_bytes.len().min(31);
    out.push(name_len as u8);
    out.extend_from_slice(&name_bytes[..name_len]);
}

/// Builds the internal Site #0 (`TabStrip`, ClsidCacheIndex=18) inside a `MultiPage` `f` stream.
fn serialize_multipage_tabstrip_site(id: i32, obj_stream_size: u32) -> Vec<u8> {
    // Matches authentic Office MultiPage Site #0: PropMask = 0x0000_01E4 (ID, ObjectStreamSize, TabIndex, ClsidCacheIndex, Position)
    let prop_mask: u32 = (1 << 2) | (1 << 5) | (1 << 6) | (1 << 7) | (1 << 8);
    let mut data = AlignedWriter::new();
    data.write_i32(id);
    data.write_u32(obj_stream_size);
    data.write_i16(0); // TabIndex = 0
    data.write_u16(18); // ClsidCacheIndex = 18 (TabStrip)
    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&0i32.to_le_bytes()); // Position X = 0
    body.extend_from_slice(&0i32.to_le_bytes()); // Position Y = 0
    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize);
    out.extend_from_slice(&[0x00, 0x00]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);
    out
}

fn serialize_ole_site(
    ctrl: &FormControl,
    id: i32,
    clsid_index: u16,
    obj_stream_size: u32,
    tab_index: i16,
) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    // bit 0: Name
    prop_mask |= 1 << 0;
    let name_flag = extra.write_oforms_string(&ctrl.name);
    data.write_u32(name_flag);

    // bit 1: Tag
    if !ctrl.tag.is_empty() {
        prop_mask |= 1 << 1;
        let tag_flag = extra.write_oforms_string(&ctrl.tag);
        data.write_u32(tag_flag);
    }

    // bit 2: ID
    prop_mask |= 1 << 2;
    data.write_i32(id);

    // bit 4: BitFlags (MS-OFORMS 2.2.10.12.5 SiteObjectFlags):
    //   0x00000001 = fTabStop
    //   0x00000002 = fVisible
    //   0x00000010 = fStreamed (stored in parent `o` stream)
    //   0x00000020 = fAutoSelect / enabled site flag (always set by Office)
    //   0x00040000 = fContainer (Frame / MultiPage / Page stored in `iXX` child storage)
    let is_container = obj_stream_size == 0
        && matches!(ctrl.control_type.as_str(), "Frame" | "MultiPage" | "Page");
    let mut flags: u32 = 0x0000_0020;
    if ctrl.control_type != "Label" && ctrl.control_type != "Image" {
        flags |= 0x0000_0001; // fTabStop
    }
    if ctrl.visible {
        flags |= 0x0000_0002; // fVisible
    }
    if is_container {
        flags |= 0x0004_0000; // fContainer (child storage iXX)
    } else if obj_stream_size > 0 {
        flags |= 0x0000_0010; // fStreamed (in parent `o` stream)
    }
    prop_mask |= 1 << 4;
    data.write_u32(flags);

    // bit 5: ObjectStreamSize (MUST be omitted for containers stored in `iXX` substorages!)
    if !is_container {
        prop_mask |= 1 << 5;
        data.write_u32(obj_stream_size);
    }

    // bit 6: TabIndex
    prop_mask |= 1 << 6;
    data.write_i16(tab_index);

    // bit 7: ClsidCacheIndex
    prop_mask |= 1 << 7;
    data.write_u16(clsid_index);

    // bit 8: Position (Left, Top in HIMETRIC in ExtraData)
    prop_mask |= 1 << 8;
    extra.align(4);
    extra.write_i32((ctrl.left * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.top * PX_TO_HIMETRIC).round() as i32);

    // bit 11: ControlTipText
    if !ctrl.control_tip_text.is_empty() {
        prop_mask |= 1 << 11;
        let tip_flag = extra.write_oforms_string(&ctrl.control_tip_text);
        data.write_u32(tip_flag);
    }

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb_site = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb_site as usize);
    out.extend_from_slice(&[0x00, 0x00]); // OleSiteConcreteControl version 0x0000
    out.extend_from_slice(&cb_site.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);
    out
}

fn serialize_control_object<RW: Read + Write + Seek>(
    comp: &mut cfb::CompoundFile<RW>,
    parent_storage: &str,
    ctrl: &FormControl,
    ctrl_id: i32,
    assets: &HashMap<String, Vec<u8>>,
    next_id: &mut i32,
    code_page: u16,
) -> Result<(u16, Vec<u8>)> {
    match ctrl.control_type.as_str() {
        "Label" => Ok((21, serialize_label_or_button(ctrl, false, assets))),
        "CommandButton" => Ok((17, serialize_label_or_button(ctrl, true, assets))),
        "TextBox" => Ok((23, serialize_morph_data(ctrl, 1))),
        "ListBox" => Ok((24, serialize_morph_data(ctrl, 2))),
        "ComboBox" => Ok((25, serialize_morph_data(ctrl, 3))),
        "CheckBox" => Ok((26, serialize_morph_data(ctrl, 4))),
        "OptionButton" => Ok((27, serialize_morph_data(ctrl, 5))),
        "ToggleButton" => Ok((28, serialize_morph_data(ctrl, 6))),
        "Image" => Ok((12, serialize_image_control(ctrl, assets))),
        "SpinButton" => Ok((16, serialize_spin_or_scroll(ctrl, false))),
        "ScrollBar" => Ok((47, serialize_spin_or_scroll(ctrl, true))),
        "TabStrip" => Ok((18, serialize_tab_strip(ctrl))),
        "Frame" => {
            let child_storage = format!("{}/i{:02}", parent_storage, ctrl_id);
            comp.create_storage(&child_storage)
                .map_err(|e| ShibaError::Build(format!("Failed to create Frame storage {}: {}", child_storage, e)))?;
            let _ = comp.set_storage_clsid(&child_storage, CLSID_FRAME);
            write_stream_bytes(
                comp,
                &format!("{}/\x01CompObj", child_storage),
                &build_comp_obj_stream(
                    &[0x20, 0x20, 0x18, 0x6E, 0x60, 0xF4, 0xCE, 0x11, 0x9B, 0xCD, 0x00, 0xAA, 0x00, 0x60, 0x8E, 0x01],
                    "Microsoft Forms 2.0 Frame",
                    "Forms.Frame.1",
                ),
            )?;

            let frame_spec = ContainerSpec {
                width: ctrl.width,
                height: ctrl.height,
                caption: ctrl.caption.clone(),
                back_color: ctrl.back_color.clone(),
                fore_color: ctrl.fore_color.clone(),
                border_color: ctrl.border_color.clone(),
                border_style: ctrl.border_style as u8,
                special_effect: ctrl.special_effect as u8,
                font_name: ctrl.font_name.clone(),
                font_size: ctrl.font_size,
                font_bold: ctrl.font_bold,
                font_italic: ctrl.font_italic,
                font_underline: ctrl.font_underline,
                enabled: ctrl.enabled,
                is_root_form: false,
            };
            write_container_storage(comp, &child_storage, &frame_spec, &ctrl.children, assets, next_id, code_page)?;
            // Frame stores its layout in iXX storage, so parent o-stream entry is empty (size 0)
            Ok((14, Vec::new()))
        }
        "MultiPage" => {
            let mp_storage = format!("{}/i{:02}", parent_storage, ctrl_id);
            comp.create_storage(&mp_storage)
                .map_err(|e| ShibaError::Build(format!("Failed to create MultiPage storage {}: {}", mp_storage, e)))?;
            let _ = comp.set_storage_clsid(&mp_storage, CLSID_MULTIPAGE);
            write_stream_bytes(
                comp,
                &format!("{}/\x01CompObj", mp_storage),
                &build_comp_obj_stream(
                    &[0x70, 0x13, 0xE3, 0x46, 0x7A, 0x3F, 0xCE, 0x11, 0xBE, 0xD6, 0x00, 0xAA, 0x00, 0x61, 0x10, 0x80],
                    "Microsoft Forms 2.0 Form",
                    "Forms.MultiPage.1",
                ),
            )?;

            // Ensure at least 1 page
            let pages: Vec<FormControl> = if ctrl.children.is_empty() {
                vec![FormControl {
                    name: "Page1".into(),
                    control_type: "Page".into(),
                    id: 0,
                    left: 0.0,
                    top: 0.0,
                    width: ctrl.width,
                    height: (ctrl.height - 22.0).max(40.0),
                    caption: "Page1".into(),
                    value: String::new(),
                    back_color: ctrl.back_color.clone(),
                    fore_color: ctrl.fore_color.clone(),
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
                    font_name: ctrl.font_name.clone(),
                    font_size: ctrl.font_size,
                    font_bold: false,
                    font_italic: false,
                    font_underline: false,
                    picture_data_url: String::new(),
                    picture_asset: String::new(),
                    tab_captions: Vec::new(),
                    active_tab_index: 0,
                    widget_props: Default::default(),
                    activex_info: None,
                    children: Vec::new(),
                }]
            } else {
                ctrl.children.clone()
            };

            // MultiPage's `o` stream is a TabStripControl holding all page captions
            let mut ts_ctrl = ctrl.clone();
            if ts_ctrl.tab_captions.is_empty() {
                ts_ctrl.tab_captions = pages
                    .iter()
                    .enumerate()
                    .map(|(i, p)| if p.caption.is_empty() { format!("Page{}", i + 1) } else { p.caption.clone() })
                    .collect();
            }
            let mp_o = serialize_tab_strip(&ts_ctrl);
            write_stream_bytes(comp, &format!("{}/o", mp_storage), &mp_o)?;

            // MS-OFORMS 2.2.6 MultiPage layout:
            // Site #0 is the internal TabStrip site (ClsidCacheIndex = 18, ObjectStreamSize = mp_o.len()),
            // followed by each Page site (ClsidCacheIndex = 7, iXX substorage).
            // All IDs across the MultiPage, TabStrip, Pages, and Page children MUST share the global `next_id`!
            let tabstrip_id = *next_id;
            *next_id += 1;

            let mut page_sites = Vec::with_capacity(1 + pages.len());
            page_sites.push(serialize_multipage_tabstrip_site(tabstrip_id, mp_o.len() as u32));

            let mut page_ids = Vec::with_capacity(pages.len());
            let active_idx = ctrl.active_tab_index.max(0) as usize;
            for (idx, pg) in pages.iter().enumerate() {
                let pg_id = *next_id;
                *next_id += 1;
                page_ids.push(pg_id);

                let pg_storage = format!("{}/i{:02}", mp_storage, pg_id);
                comp.create_storage(&pg_storage)?;
                let _ = comp.set_storage_clsid(&pg_storage, CLSID_USERFORM);
                write_stream_bytes(
                    comp,
                    &format!("{}/\x01CompObj", pg_storage),
                    &build_comp_obj_stream(
                        &[0xF0, 0x69, 0x2A, 0xC6, 0xDC, 0x16, 0xCE, 0x11, 0x9E, 0x98, 0x00, 0xAA, 0x00, 0x57, 0x4A, 0x4F],
                        "Microsoft Forms 2.0 Form",
                        "Forms.Form.1",
                    ),
                )?;

                let pg_spec = ContainerSpec {
                    width: (ctrl.width - 6.0).max(40.0),
                    height: (ctrl.height - 24.0).max(40.0),
                    caption: String::new(),
                    back_color: pg.back_color.clone(),
                    fore_color: pg.fore_color.clone(),
                    border_color: String::new(),
                    border_style: 0,
                    special_effect: 0,
                    font_name: pg.font_name.clone(),
                    font_size: pg.font_size,
                    font_bold: false,
                    font_italic: false,
                    font_underline: false,
                    enabled: pg.enabled,
                    is_root_form: false,
                };
                write_container_storage(comp, &pg_storage, &pg_spec, &pg.children, assets, next_id, code_page)?;

                let mut pg_site_ctrl = pg.clone();
                pg_site_ctrl.control_type = "Page".into();
                pg_site_ctrl.left = 2.0;
                pg_site_ctrl.top = 20.0;
                pg_site_ctrl.visible = idx == active_idx;
                page_sites.push(serialize_ole_site(&pg_site_ctrl, pg_id, 7, 0, (idx + 1) as i16));
            }

            let mp_spec = ContainerSpec {
                width: ctrl.width,
                height: ctrl.height,
                caption: String::new(),
                back_color: String::new(),
                fore_color: String::new(),
                border_color: String::new(),
                border_style: 0,
                special_effect: 0,
                font_name: String::new(),
                font_size: 0.0,
                font_bold: false,
                font_italic: false,
                font_underline: false,
                enabled: ctrl.enabled,
                is_root_form: false,
            };
            let mut mp_f = serialize_form_control_header(&mp_spec, *next_id as u32, code_page);
            let mut site_block = Vec::new();
            for _ in 0..page_sites.len() {
                site_block.push(0x00);
                site_block.push(0x01);
            }
            while site_block.len() % 4 != 0 {
                site_block.push(0x00);
            }
            for ps in &page_sites {
                site_block.extend_from_slice(ps);
                while site_block.len() % 4 != 0 {
                    site_block.push(0x00);
                }
            }
            mp_f.extend_from_slice(&(page_sites.len() as u32).to_le_bytes());
            mp_f.extend_from_slice(&(site_block.len() as u32).to_le_bytes());
            mp_f.extend_from_slice(&site_block);
            write_stream_bytes(comp, &format!("{}/f", mp_storage), &mp_f)?;

            // Write authentic MS-OFORMS 2.2.6 `/x` stream (`PageProperties` x (1 + N) + `MultiPageProperties`)
            let mut mp_x = Vec::new();
            for _ in 0..(1 + pages.len()) {
                mp_x.extend_from_slice(&[0x00, 0x02, 0x04, 0x00, 0x00, 0x00, 0x00, 0x00]);
            }
            mp_x.extend_from_slice(&[0x00, 0x02, 0x0C, 0x00]); // MultiPageProperties ver=0x0200, cb=12
            mp_x.extend_from_slice(&0x0000_0006u32.to_le_bytes()); // PropMask: PageCount + ID
            mp_x.extend_from_slice(&(pages.len() as u32).to_le_bytes());
            mp_x.extend_from_slice(&(tabstrip_id as u32).to_le_bytes());
            for pid in &page_ids {
                mp_x.extend_from_slice(&(*pid as u32).to_le_bytes());
            }
            write_stream_bytes(comp, &format!("{}/x", mp_storage), &mp_x)?;

            Ok((57, Vec::new()))
        }
        _ => {
            // Fallback: render unknown/unmigrated control cleanly as a Frame placeholder
            let mut fallback = ctrl.clone();
            fallback.control_type = "Label".into();
            if fallback.caption.is_empty() {
                fallback.caption = fallback.name.clone();
            }
            Ok((21, serialize_label_or_button(&fallback, false, assets)))
        }
    }
}

fn serialize_label_or_button(
    ctrl: &FormControl,
    is_button: bool,
    assets: &HashMap<String, Vec<u8>>,
) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    // bit 0: ForeColor
    if !ctrl.fore_color.is_empty() {
        prop_mask |= 1 << 0;
        data.write_u32(css_hex_to_ole_color(&ctrl.fore_color, 0x8000_0012));
    }
    // bit 1: BackColor
    if !ctrl.back_color.is_empty() {
        prop_mask |= 1 << 1;
        data.write_u32(css_hex_to_ole_color(&ctrl.back_color, 0x8000_000F));
    }
    // bit 2: VariousPropertyBits
    let mut bits: u32 = 0x0000_0010; // AutoTab/default
    if ctrl.enabled {
        bits |= 0x0000_0002;
    }
    if ctrl.back_style != 0 {
        bits |= 0x0000_0008;
    }
    if ctrl.word_wrap {
        bits |= 0x0080_0000;
    }
    prop_mask |= 1 << 2;
    data.write_u32(bits);

    // bit 3: Caption
    if !ctrl.caption.is_empty() {
        prop_mask |= 1 << 3;
        let len_flag = extra.write_oforms_string(&ctrl.caption);
        data.write_u32(len_flag);
    }

    // bit 5: Size (in ExtraData)
    prop_mask |= 1 << 5;
    extra.align(4);
    extra.write_i32((ctrl.width.max(4.0) * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.height.max(4.0) * PX_TO_HIMETRIC).round() as i32);

    let pic_bytes = resolve_picture_bytes(ctrl, assets);

    if !is_button {
        if !ctrl.border_color.is_empty() {
            prop_mask |= 1 << 7;
            data.write_u32(css_hex_to_ole_color(&ctrl.border_color, 0x0080_8080));
        }
        if ctrl.border_style != 0 {
            prop_mask |= 1 << 8;
            data.write_u16(ctrl.border_style as u16);
        }
        if ctrl.special_effect != 0 {
            prop_mask |= 1 << 9;
            data.write_u16(ctrl.special_effect as u16);
        }
        if pic_bytes.is_some() {
            prop_mask |= 1 << 10;
            data.write_u16(0xFFFF);
        }
    } else if pic_bytes.is_some() {
        prop_mask |= 1 << 7;
        data.write_u16(0xFFFF);
    }

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize + 64);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);

    if let Some(pb) = pic_bytes {
        append_std_picture(&mut out, &pb);
    }

    let tp = serialize_text_props(
        if ctrl.font_name.is_empty() { "Microsoft YaHei UI" } else { &ctrl.font_name },
        if ctrl.font_size > 0.0 { ctrl.font_size } else { 9.0 },
        ctrl.font_bold,
        ctrl.font_italic,
        ctrl.font_underline,
        &ctrl.text_align,
    );
    out.extend_from_slice(&tp);
    out
}

fn serialize_morph_data(ctrl: &FormControl, display_style: u8) -> Vec<u8> {
    // MS-OFORMS 2.2.5.2 MorphDataPropMask: bit 31 (0x8000_0000, fUseEncodedChar) MUST be 1
    // whenever compressed string length flags (0x8000_0000) are used in Value/Caption/GroupName;
    // leaving bit 31 = 0 causes Office MSForms to interpret 0x8000_0001 as a 2GB string ("Out of memory").
    let mut prop_mask: u64 = 1u64 << 31;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    // bit 0: VariousPropertyBits (base 0x2C80_481B matches MSForms MorphData defaults)
    let mut bits: u32 = 0x0000_0011;
    // ComboBox (3) / ListBox (2): keep the MSForms defaults fIntegralHeight (0x800), fSelectionMargin,
    // fAutoWordSelect and fHideSelection. Without fIntegralHeight the drop-down list of a ComboBox
    // opens only one row high no matter what ListRows says, and it cannot be repaired at run time.
    if display_style == 2 || display_style == 3 {
        bits |= 0x2C00_0800;
    }
    if ctrl.enabled {
        bits |= 0x0000_0002;
    }
    if ctrl.back_style != 0 {
        bits |= 0x0000_0008;
    }
    if ctrl.multi_line {
        bits |= 0x0020_0000;
    }
    if ctrl.word_wrap {
        bits |= 0x0080_0000;
    }
    prop_mask |= 1 << 0;
    data.write_u32(bits);

    // bit 1: BackColor
    if !ctrl.back_color.is_empty() {
        prop_mask |= 1 << 1;
        data.write_u32(css_hex_to_ole_color(&ctrl.back_color, 0x8000_0005));
    }
    // bit 2: ForeColor
    if !ctrl.fore_color.is_empty() {
        prop_mask |= 1 << 2;
        data.write_u32(css_hex_to_ole_color(&ctrl.fore_color, 0x8000_0008));
    }
    // bit 4: BorderStyle
    if ctrl.border_style != 0 {
        prop_mask |= 1 << 4;
        data.write_u8(ctrl.border_style as u8);
    }
    // bit 6: DisplayStyle
    prop_mask |= 1 << 6;
    data.write_u8(display_style);

    // bit 8: Size (in ExtraData)
    prop_mask |= 1 << 8;
    extra.align(4);
    extra.write_i32((ctrl.width.max(4.0) * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.height.max(4.0) * PX_TO_HIMETRIC).round() as i32);

    // bit 9: PasswordChar
    if let Some(ch) = ctrl.password_char.chars().next() {
        prop_mask |= 1 << 9;
        data.write_u16(ch as u16);
    }

    // bit 22: Value
    if !ctrl.value.is_empty() {
        prop_mask |= 1 << 22;
        let len_flag = extra.write_oforms_string(&ctrl.value);
        data.write_u32(len_flag);
    }

    // bit 23: Caption
    if !ctrl.caption.is_empty() {
        prop_mask |= 1 << 23;
        let len_flag = extra.write_oforms_string(&ctrl.caption);
        data.write_u32(len_flag);
    }

    // bit 25: BorderColor
    if !ctrl.border_color.is_empty() {
        prop_mask |= 1 << 25;
        data.write_u32(css_hex_to_ole_color(&ctrl.border_color, 0x0080_8080));
    }

    // bit 26: SpecialEffect
    if ctrl.special_effect != 0 {
        prop_mask |= 1 << 26;
        data.write_u32(ctrl.special_effect as u32);
    }

    // bit 32: GroupName
    if !ctrl.group_name.is_empty() {
        prop_mask |= 1u64 << 32;
        let len_flag = extra.write_oforms_string(&ctrl.group_name);
        data.write_u32(len_flag);
    }

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (8 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize + 64);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);

    let tp = serialize_text_props(
        if ctrl.font_name.is_empty() { "Microsoft YaHei UI" } else { &ctrl.font_name },
        if ctrl.font_size > 0.0 { ctrl.font_size } else { 9.0 },
        ctrl.font_bold,
        ctrl.font_italic,
        ctrl.font_underline,
        &ctrl.text_align,
    );
    out.extend_from_slice(&tp);
    out
}

fn serialize_image_control(ctrl: &FormControl, assets: &HashMap<String, Vec<u8>>) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    if !ctrl.border_color.is_empty() {
        prop_mask |= 1 << 3;
        data.write_u32(css_hex_to_ole_color(&ctrl.border_color, 0x0080_8080));
    }
    if !ctrl.back_color.is_empty() {
        prop_mask |= 1 << 4;
        data.write_u32(css_hex_to_ole_color(&ctrl.back_color, 0x8000_000F));
    }
    if ctrl.border_style != 0 {
        prop_mask |= 1 << 5;
        data.write_u8(ctrl.border_style as u8);
    }
    if ctrl.special_effect != 0 {
        prop_mask |= 1 << 8;
        data.write_u8(ctrl.special_effect as u8);
    }

    // bit 9: Size in ExtraData
    prop_mask |= 1 << 9;
    extra.align(4);
    extra.write_i32((ctrl.width.max(4.0) * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.height.max(4.0) * PX_TO_HIMETRIC).round() as i32);

    let pic_bytes = resolve_picture_bytes(ctrl, assets);
    if pic_bytes.is_some() {
        prop_mask |= 1 << 10;
        data.write_u16(0xFFFF);
    }

    let mut bits: u32 = 0x0000_0010;
    if ctrl.enabled { bits |= 0x0000_0002; }
    if ctrl.back_style != 0 { bits |= 0x0000_0008; }
    prop_mask |= 1 << 13;
    data.write_u32(bits);

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize + 64);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);

    if let Some(pb) = pic_bytes {
        append_std_picture(&mut out, &pb);
    }
    out
}

fn serialize_spin_or_scroll(ctrl: &FormControl, is_scroll_bar: bool) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    if !ctrl.fore_color.is_empty() {
        prop_mask |= 1 << 0;
        data.write_u32(css_hex_to_ole_color(&ctrl.fore_color, 0x8000_0012));
    }
    if !ctrl.back_color.is_empty() {
        prop_mask |= 1 << 1;
        data.write_u32(css_hex_to_ole_color(&ctrl.back_color, 0x8000_000F));
    }
    prop_mask |= 1 << 2;
    data.write_u32(if ctrl.enabled { 0x0000_001B } else { 0x0000_0019 });

    prop_mask |= 1 << 3;
    extra.align(4);
    extra.write_i32((ctrl.width.max(4.0) * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.height.max(4.0) * PX_TO_HIMETRIC).round() as i32);

    if ctrl.orientation >= 0 {
        if is_scroll_bar {
            prop_mask |= 1 << 13;
        } else {
            prop_mask |= 1 << 11;
        }
        data.write_i32(ctrl.orientation);
    }

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);
    out
}

fn serialize_tab_strip(ctrl: &FormControl) -> Vec<u8> {
    let mut prop_mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    let tabs: Vec<String> = if ctrl.tab_captions.is_empty() {
        vec!["Tab1".into(), "Tab2".into()]
    } else {
        ctrl.tab_captions.clone()
    };
    let n = tabs.len();

    // bit 0: ListIndex
    prop_mask |= 1 << 0;
    data.write_i32(ctrl.active_tab_index.max(0).min((n as i32) - 1));

    // bit 1: BackColor
    if !ctrl.back_color.is_empty() {
        prop_mask |= 1 << 1;
        data.write_u32(css_hex_to_ole_color(&ctrl.back_color, 0x8000_000F));
    }
    // bit 2: ForeColor
    if !ctrl.fore_color.is_empty() {
        prop_mask |= 1 << 2;
        data.write_u32(css_hex_to_ole_color(&ctrl.fore_color, 0x8000_0012));
    }

    // bit 4: Size in ExtraData
    prop_mask |= 1 << 4;
    extra.align(4);
    extra.write_i32((ctrl.width.max(40.0) * PX_TO_HIMETRIC).round() as i32);
    extra.write_i32((ctrl.height.max(24.0) * PX_TO_HIMETRIC).round() as i32);

    // Encode all per-tab arrays matching authentic MS-OFORMS 2.2.8 TabStrip layout:
    // Items (bit 5), TipStrings (bit 15), Names (bit 17), TabsAllocated (bit 19),
    // Tags (bit 20), TabData (bit 21), Accelerator (bit 22), fTabFlagData/fStream (bit 23)
    let mut items_buf = AlignedWriter::new();
    let mut tips_buf = AlignedWriter::new();
    let mut names_buf = AlignedWriter::new();
    let mut tags_buf = AlignedWriter::new();
    let mut accel_buf = AlignedWriter::new();

    for (idx, cap) in tabs.iter().enumerate() {
        items_buf.write_tabstrip_string(cap);
        tips_buf.write_u32(0); // empty TipString
        names_buf.write_tabstrip_string(&format!("Tab{}", idx + 1));
        tags_buf.write_u32(0); // empty Tag
        accel_buf.write_u32(0); // empty Accelerator
    }

    let items_bytes = items_buf.into_bytes();
    let tips_bytes = tips_buf.into_bytes();
    let names_bytes = names_buf.into_bytes();
    let tags_bytes = tags_buf.into_bytes();
    let accel_bytes = accel_buf.into_bytes();

    // bit 5: Items
    prop_mask |= 1 << 5;
    data.write_u32(items_bytes.len() as u32);
    extra.extend_raw(&items_bytes);

    // bit 15: TipStrings
    prop_mask |= 1 << 15;
    data.write_u32(tips_bytes.len() as u32);
    extra.extend_raw(&tips_bytes);

    // bit 17: Names
    prop_mask |= 1 << 17;
    data.write_u32(names_bytes.len() as u32);
    extra.extend_raw(&names_bytes);

    // bit 19: TabsAllocated
    prop_mask |= 1 << 19;
    data.write_u32(n.max(4) as u32);

    // bit 20: Tags
    prop_mask |= 1 << 20;
    data.write_u32(tags_bytes.len() as u32);
    extra.extend_raw(&tags_bytes);

    // bit 21: TabData count
    prop_mask |= 1 << 21;
    data.write_u32(n as u32);

    // bit 22: Accelerator
    prop_mask |= 1 << 22;
    data.write_u32(accel_bytes.len() as u32);
    extra.extend_raw(&accel_bytes);

    // bit 23: fHasTabFlagData (required by real Office MSForms so trailing TabStripTabFlagData array is read!)
    prop_mask |= 1 << 23;

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize + 64);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&prop_mask.to_le_bytes());
    out.extend_from_slice(&body);

    let tp = serialize_text_props(
        if ctrl.font_name.is_empty() { "Microsoft YaHei UI" } else { &ctrl.font_name },
        if ctrl.font_size > 0.0 { ctrl.font_size } else { 9.0 },
        ctrl.font_bold,
        ctrl.font_italic,
        ctrl.font_underline,
        "left",
    );
    out.extend_from_slice(&tp);

    // MS-OFORMS 2.2.8.5 TabStripTabFlagData: 4-byte flags per tab (0x03 = Visible | Enabled)
    for _ in 0..n {
        out.extend_from_slice(&3u32.to_le_bytes());
    }
    out
}

fn serialize_text_props(
    font_name: &str,
    font_size_pt: f64,
    bold: bool,
    italic: bool,
    underline: bool,
    text_align: &str,
) -> Vec<u8> {
    let mut mask: u32 = 0;
    let mut data = AlignedWriter::new();
    let mut extra = AlignedWriter::new();

    // bit 0: FontName
    mask |= 1 << 0;
    let name_flag = extra.write_oforms_string(font_name);
    data.write_u32(name_flag);

    // bit 1: FontEffects
    // fAutoColor (CFE_AUTOCOLOR): 必须置位，否则 MSForms 把文字颜色锁定为加载时的 ForeColor，
    // 运行时再改 ForeColor（暗色主题、悬停变色）界面不会变化
    let mut eff = 0x4000_0000u32;
    if bold { eff |= 0x01; }
    if italic { eff |= 0x02; }
    if underline { eff |= 0x04; }
    mask |= 1 << 1;
    data.write_u32(eff);

    // bit 2: FontHeight (in twips = pt * 20)
    mask |= 1 << 2;
    data.write_i32((font_size_pt.max(6.0) * 20.0).round() as i32);

    // bit 4: CharSet (134 = GB2312_CHARSET for Chinese compatibility, 1 = DEFAULT_CHARSET)
    mask |= 1 << 4;
    data.write_u8(1);

    // bit 6: TextAlign (1=left, 2=right, 3=center)
    let align_byte = match text_align {
        "right" => 2u8,
        "center" => 3u8,
        _ => 1u8,
    };
    mask |= 1 << 6;
    data.write_u8(align_byte);

    // bit 7: FontWeight
    mask |= 1 << 7;
    data.write_u16(if bold { 700 } else { 400 });

    data.align(4);
    let mut body = data.into_bytes();
    body.extend_from_slice(&extra.into_bytes());
    while body.len() % 4 != 0 {
        body.push(0);
    }

    let cb = (4 + body.len()) as u16;
    let mut out = Vec::with_capacity(4 + cb as usize);
    out.extend_from_slice(&[0x00, 0x02]);
    out.extend_from_slice(&cb.to_le_bytes());
    out.extend_from_slice(&mask.to_le_bytes());
    out.extend_from_slice(&body);
    out
}

fn resolve_picture_bytes(ctrl: &FormControl, assets: &HashMap<String, Vec<u8>>) -> Option<Vec<u8>> {
    if !ctrl.picture_asset.is_empty() {
        if let Some(bytes) = assets.get(&ctrl.picture_asset) {
            return Some(bytes.clone());
        }
    }
    if let Some(comma) = ctrl.picture_data_url.find(',') {
        let b64 = &ctrl.picture_data_url[comma + 1..];
        if let Ok(bytes) = base64::engine::general_purpose::STANDARD.decode(b64) {
            return Some(bytes);
        }
    }
    None
}

fn append_std_picture(out: &mut Vec<u8>, img_bytes: &[u8]) {
    out.extend_from_slice(&STD_PICTURE_GUID);
    out.extend_from_slice(&0x0000_746Cu32.to_le_bytes()); // "lt\0\0" StdPicture preamble
    out.extend_from_slice(&(img_bytes.len() as u32).to_le_bytes());
    out.extend_from_slice(img_bytes);
}

struct AlignedWriter {
    buf: Vec<u8>,
}

impl AlignedWriter {
    fn new() -> Self {
        Self { buf: Vec::new() }
    }

    fn align(&mut self, boundary: usize) {
        while self.buf.len() % boundary != 0 {
            self.buf.push(0);
        }
    }

    fn write_u8(&mut self, v: u8) {
        self.buf.push(v);
    }

    fn write_u16(&mut self, v: u16) {
        self.align(2);
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    fn write_i16(&mut self, v: i16) {
        self.write_u16(v as u16);
    }

    fn write_u32(&mut self, v: u32) {
        self.align(4);
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    fn write_i32(&mut self, v: i32) {
        self.write_u32(v as u32);
    }

    fn extend_raw(&mut self, bytes: &[u8]) {
        self.align(4);
        self.buf.extend_from_slice(bytes);
        self.align(4);
    }

    /// Writes an MS-OFORMS string (compressed Latin-1 when ASCII, UTF-16LE when Unicode) and returns `CountWithFlag`.
    fn write_oforms_string(&mut self, s: &str) -> u32 {
        self.align(4);
        if s.is_ascii() {
            let bytes = s.as_bytes();
            self.buf.extend_from_slice(bytes);
            self.align(4);
            (bytes.len() as u32) | 0x8000_0000
        } else {
            let units: Vec<u16> = s.encode_utf16().collect();
            let byte_len = units.len() * 2;
            for u in units {
                self.buf.extend_from_slice(&u.to_le_bytes());
            }
            self.align(4);
            byte_len as u32
        }
    }

    /// Writes a TabStrip item string (count in characters for UTF-16LE, compressed flag for ASCII).
    fn write_tabstrip_string(&mut self, s: &str) {
        self.align(4);
        if s.is_ascii() {
            let bytes = s.as_bytes();
            let flag = (bytes.len() as u32) | 0x8000_0000;
            self.buf.extend_from_slice(&flag.to_le_bytes());
            self.buf.extend_from_slice(bytes);
            self.align(4);
        } else {
            let units: Vec<u16> = s.encode_utf16().collect();
            let flag = units.len() as u32;
            self.buf.extend_from_slice(&flag.to_le_bytes());
            for u in units {
                self.buf.extend_from_slice(&u.to_le_bytes());
            }
            self.align(4);
        }
    }

    fn into_bytes(self) -> Vec<u8> {
        self.buf
    }
}
