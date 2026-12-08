use crate::model::{HostApp, VbaReference};
use encoding_rs::Encoding;

#[derive(Debug, Clone)]
pub struct DirModuleRecord {
    pub name: String,
    pub stream_name: String,
    pub doc_string: String,
    pub text_offset: u32,
    pub help_context: u32,
    pub cookie: u16,
    pub is_procedural: bool,
    pub is_read_only: bool,
    pub is_private: bool,
}

#[derive(Debug, Clone)]
pub struct ParsedDirStream {
    pub info_bytes: Vec<u8>,
    pub code_page: u16,
    pub project_name: String,
    pub project_cookie: u16,
    pub references: Vec<VbaReference>,
    pub modules: Vec<DirModuleRecord>,
}

const WINDOWS_ONLY_REFS: &[&str] = &[
    "mscomctllib",
    "mscomctl2",
    "winhttp",
    "msxml2",
    "msxml",
    "scripting",
    "iwshruntimelibrary",
    "vbscript_regexp_55",
    "adodb",
    "shell32",
];

pub fn resolve_encoding(code_page: u16) -> &'static Encoding {
    match code_page {
        936 | 54936 => encoding_rs::GBK,
        950 => encoding_rs::BIG5,
        932 => encoding_rs::SHIFT_JIS,
        949 => encoding_rs::EUC_KR,
        65001 => encoding_rs::UTF_8,
        1252 | 0 => encoding_rs::WINDOWS_1252,
        1251 => encoding_rs::WINDOWS_1251,
        1250 => encoding_rs::WINDOWS_1250,
        _ => encoding_rs::GBK,
    }
}

pub fn format_code_page_name(code_page: u16) -> String {
    match code_page {
        936 => "CP936 (GBK)".into(),
        950 => "CP950 (Big5)".into(),
        932 => "CP932 (Shift-JIS)".into(),
        65001 => "UTF-8".into(),
        1252 => "CP1252 (Windows-1252)".into(),
        other => format!("CP{}", other),
    }
}

pub fn encode_mbcs(text: &str, code_page: u16) -> Vec<u8> {
    let enc = resolve_encoding(code_page);
    let (cow, _, _) = enc.encode(text);
    cow.into_owned()
}

pub fn decode_mbcs(bytes: &[u8], code_page: u16) -> String {
    let enc = resolve_encoding(code_page);
    let (cow, _, _) = enc.decode(bytes);
    cow.trim_end_matches('\0').to_string()
}

fn decode_utf16le(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .collect();
    String::from_utf16_lossy(&units)
        .trim_end_matches('\0')
        .to_string()
}

fn encode_utf16le(text: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(text.len() * 2);
    for u in text.encode_utf16() {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn read_u16(b: &[u8], pos: usize) -> u16 {
    u16::from_le_bytes([b[pos], b[pos + 1]])
}

fn read_u32(b: &[u8], pos: usize) -> u32 {
    u32::from_le_bytes([b[pos], b[pos + 1], b[pos + 2], b[pos + 3]])
}

fn write_record_bytes(out: &mut Vec<u8>, id: u16, payload: &[u8]) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(payload.len() as u32).to_le_bytes());
    out.extend_from_slice(payload);
}

fn write_record_u16(out: &mut Vec<u8>, id: u16, val: u16) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&2u32.to_le_bytes());
    out.extend_from_slice(&val.to_le_bytes());
}

fn write_record_u32(out: &mut Vec<u8>, id: u16, val: u32) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&4u32.to_le_bytes());
    out.extend_from_slice(&val.to_le_bytes());
}

fn write_empty_record(out: &mut Vec<u8>, id: u16) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&0u32.to_le_bytes());
}

fn extract_guid_from_libid(libid: &str) -> String {
    if let (Some(s), Some(e)) = (libid.find('{'), libid.find('}')) {
        if e > s {
            return libid[s..=e].to_ascii_uppercase();
        }
    }
    String::new()
}

pub fn is_windows_only_reference(name: &str, libid: &str) -> bool {
    let lower_name = name.to_ascii_lowercase();
    if WINDOWS_ONLY_REFS.iter().any(|w| lower_name == *w) {
        return true;
    }
    let upper_lib = libid.to_ascii_uppercase();
    // MSComctlLib GUID {831FDD16-0C5C-11D2-A9FC-0000F8754DA1}, WinHttp, MSXML2, Scripting
    upper_lib.contains("831FDD16-0C5C-11D2-A9FC-0000F8754DA1")
        || upper_lib.contains("86CF1D34-0C5F-11D2-A9FC-0000F8754DA1")
        || upper_lib.contains("662901FC-6951-4854-9EB2-D9A2570F2B2E")
        || upper_lib.contains("F5078F18-C551-11D3-89B9-0000F81FE221")
        || upper_lib.contains("420B2830-E718-11CF-893D-00A0C9054228")
        || upper_lib.contains("MSCOMCTL.OCX")
        || upper_lib.contains("SCRRUN.DLL")
        || upper_lib.contains("WINHTTP")
}

/// Parses a decompressed `VBA/dir` stream into PROJECTINFORMATION, structured PROJECTREFERENCES, and PROJECTMODULES.
pub fn parse_dir_stream(dir: &[u8]) -> ParsedDirStream {
    let mut result = ParsedDirStream {
        info_bytes: Vec::new(),
        code_page: 936,
        project_name: "VBAProject".into(),
        project_cookie: 0xFFFF,
        references: Vec::new(),
        modules: Vec::new(),
    };

    let mut pos = 0usize;
    let mut refs_start: Option<usize> = None;
    let mut modules_start = dir.len();

    // Phase 1: Scan PROJECTINFORMATION until first reference record or PROJECTMODULES (0x000F)
    while pos + 6 <= dir.len() {
        let id = read_u16(dir, pos);
        let size = read_u32(dir, pos + 2) as usize;

        if id == 0x000F {
            modules_start = pos;
            break;
        }
        // First reference record begins at 0x0016 (REFERENCENAME), 0x000D, 0x000E, 0x002F, 0x0033
        if matches!(id, 0x0016 | 0x000D | 0x000E | 0x002F | 0x0033) {
            refs_start = Some(pos);
            break;
        }

        // MS-OVBA 2.3.4.2.1.11 quirk: PROJECTVERSION (0x0009) has Reserved=4 but payload is 6 bytes
        let payload_len = if id == 0x0009 { 6 } else { size };
        let payload_start = pos + 6;
        if payload_start + payload_len > dir.len() {
            break;
        }

        if id == 0x0003 && payload_len >= 2 {
            result.code_page = read_u16(dir, payload_start);
        } else if id == 0x0004 && payload_len > 0 {
            result.project_name = decode_mbcs(&dir[payload_start..payload_start + payload_len], result.code_page);
        }

        pos = payload_start + payload_len;
    }

    let info_end = refs_start.unwrap_or(modules_start);
    result.info_bytes = dir[..info_end].to_vec();

    // Phase 2: Parse PROJECTREFERENCES one reference group at a time until 0x000F
    if let Some(start) = refs_start {
        pos = start;
        while pos + 6 <= dir.len() {
            let id = read_u16(dir, pos);
            if id == 0x000F {
                modules_start = pos;
                break;
            }
            let rec_start = pos;
            let mut ref_name = String::new();
            let mut ref_kind = String::from("registered");
            let mut ref_libid = String::new();

            // Optional REFERENCENAME (0x0016) + Unicode (0x003E)
            if id == 0x0016 {
                let sz = read_u32(dir, pos + 2) as usize;
                pos += 6;
                if pos + sz <= dir.len() {
                    ref_name = decode_mbcs(&dir[pos..pos + sz], result.code_page);
                }
                pos = (pos + sz).min(dir.len());
                if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x003E {
                    let usz = read_u32(dir, pos + 2) as usize;
                    pos += 6;
                    if pos + usz <= dir.len() {
                        ref_name = decode_utf16le(&dir[pos..pos + usz]);
                    }
                    pos = (pos + usz).min(dir.len());
                }
            }

            if pos + 6 > dir.len() {
                break;
            }
            let body_id = read_u16(dir, pos);
            let body_sz = read_u32(dir, pos + 2) as usize;
            pos += 6;

            match body_id {
                0x000D => {
                    // REFERENCEREGISTERED
                    ref_kind = "registered".into();
                    let end = (pos + body_sz).min(dir.len());
                    if pos + 4 <= end {
                        let lib_len = read_u32(dir, pos) as usize;
                        if pos + 4 + lib_len <= end {
                            ref_libid = decode_mbcs(&dir[pos + 4..pos + 4 + lib_len], result.code_page);
                        }
                    }
                    pos = end;
                }
                0x000E => {
                    // REFERENCEPROJECT
                    ref_kind = "project".into();
                    let end = (pos + body_sz).min(dir.len());
                    if pos + 4 <= end {
                        let lib_len = read_u32(dir, pos) as usize;
                        if pos + 4 + lib_len <= end {
                            ref_libid = decode_mbcs(&dir[pos + 4..pos + 4 + lib_len], result.code_page);
                        }
                    }
                    pos = end;
                }
                0x0033 | 0x002F => {
                    // REFERENCEORIGINAL (0x0033) optionally precedes REFERENCECONTROL (0x002F)
                    ref_kind = "control".into();
                    if body_id == 0x0033 {
                        let end = (pos + body_sz).min(dir.len());
                        ref_libid = decode_mbcs(&dir[pos..end], result.code_page);
                        pos = end;
                        if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x002F {
                            let csz = read_u32(dir, pos + 2) as usize;
                            pos = (pos + 6 + csz).min(dir.len());
                        }
                    } else {
                        let end = (pos + body_sz).min(dir.len());
                        if pos + 4 <= end {
                            let lib_len = read_u32(dir, pos) as usize;
                            if pos + 4 + lib_len <= end {
                                ref_libid = decode_mbcs(&dir[pos + 4..pos + 4 + lib_len], result.code_page);
                            }
                        }
                        pos = end;
                    }
                    // REFERENCECONTROL is followed by optional NameRecordExtended (0x0016 + 0x003E) and Reserved3=0x0030
                    if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x0016 {
                        let nsz = read_u32(dir, pos + 2) as usize;
                        pos = (pos + 6 + nsz).min(dir.len());
                        if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x003E {
                            let usz = read_u32(dir, pos + 2) as usize;
                            pos = (pos + 6 + usz).min(dir.len());
                        }
                    }
                    if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x0030 {
                        let esz = read_u32(dir, pos + 2) as usize;
                        let ext_end = (pos + 6 + esz).min(dir.len());
                        if ref_libid.is_empty() && pos + 10 <= ext_end {
                            let lib_len = read_u32(dir, pos + 6) as usize;
                            if pos + 10 + lib_len <= ext_end {
                                ref_libid = decode_mbcs(&dir[pos + 10..pos + 10 + lib_len], result.code_page);
                            }
                        }
                        pos = ext_end;
                    }
                }
                _ => {
                    pos = (pos + body_sz).min(dir.len());
                }
            }

            let raw_bytes = dir[rec_start..pos].to_vec();
            let guid = extract_guid_from_libid(&ref_libid);
            let is_win = is_windows_only_reference(&ref_name, &ref_libid);
            result.references.push(VbaReference {
                name: ref_name,
                kind: ref_kind,
                libid: ref_libid,
                guid,
                is_windows_only: is_win,
                raw_bytes,
            });
        }
    }

    // Phase 3: Parse PROJECTMODULES (0x000F)
    if modules_start + 6 > dir.len() {
        return result;
    }
    pos = modules_start;
    let mod_sec_id = read_u16(dir, pos);
    let mod_sec_sz = read_u32(dir, pos + 2) as usize;
    pos += 6;
    if mod_sec_id != 0x000F || pos + mod_sec_sz > dir.len() {
        return result;
    }
    pos += mod_sec_sz;

    if pos + 6 <= dir.len() && read_u16(dir, pos) == 0x0013 {
        let csz = read_u32(dir, pos + 2) as usize;
        pos += 6;
        if csz >= 2 && pos + csz <= dir.len() {
            result.project_cookie = read_u16(dir, pos);
        }
        pos = (pos + csz).min(dir.len());
    }

    let mut current: Option<DirModuleRecord> = None;
    while pos + 6 <= dir.len() {
        let id = read_u16(dir, pos);
        let sz = read_u32(dir, pos + 2) as usize;
        pos += 6;
        if id == 0x0010 {
            break;
        }
        if pos + sz > dir.len() {
            break;
        }
        let slice = &dir[pos..pos + sz];
        pos += sz;

        if id == 0x0019 {
            if let Some(m) = current.take() {
                result.modules.push(m);
            }
            let n = decode_mbcs(slice, result.code_page);
            current = Some(DirModuleRecord {
                stream_name: n.clone(),
                name: n,
                doc_string: String::new(),
                text_offset: 0,
                help_context: 0,
                cookie: 0xFFFF,
                is_procedural: true,
                is_read_only: false,
                is_private: false,
            });
        } else if let Some(ref mut cur) = current {
            match id {
                0x0047 => cur.name = decode_utf16le(slice),
                0x001A => cur.stream_name = decode_mbcs(slice, result.code_page),
                0x0032 => cur.stream_name = decode_utf16le(slice),
                0x001C => cur.doc_string = decode_mbcs(slice, result.code_page),
                0x0048 => cur.doc_string = decode_utf16le(slice),
                0x0031 if slice.len() >= 4 => cur.text_offset = read_u32(slice, 0),
                0x001E if slice.len() >= 4 => cur.help_context = read_u32(slice, 0),
                0x002C if slice.len() >= 2 => cur.cookie = read_u16(slice, 0),
                0x0021 => cur.is_procedural = true,
                0x0022 => cur.is_procedural = false,
                0x0025 => cur.is_read_only = true,
                0x0028 => cur.is_private = true,
                0x002B => {
                    if cur.stream_name.is_empty() {
                        cur.stream_name = cur.name.clone();
                    }
                    result.modules.push(current.take().unwrap());
                }
                _ => {}
            }
        }
    }
    if let Some(mut cur) = current {
        if cur.stream_name.is_empty() {
            cur.stream_name = cur.name.clone();
        }
        result.modules.push(cur);
    }

    result
}

/// Builds a `REFERENCEREGISTERED` record group for a standard cross-platform Office library.
pub fn build_registered_reference_bytes(name: &str, libid: &str, code_page: u16) -> Vec<u8> {
    let mut out = Vec::new();
    let name_mbcs = encode_mbcs(name, code_page);
    let name_utf16 = encode_utf16le(name);
    write_record_bytes(&mut out, 0x0016, &name_mbcs);
    write_record_bytes(&mut out, 0x003E, &name_utf16);

    let lib_mbcs = encode_mbcs(libid, code_page);
    let mut reg_payload = Vec::with_capacity(4 + lib_mbcs.len() + 6);
    reg_payload.extend_from_slice(&(lib_mbcs.len() as u32).to_le_bytes());
    reg_payload.extend_from_slice(&lib_mbcs);
    reg_payload.extend_from_slice(&0u32.to_le_bytes()); // Reserved1
    reg_payload.extend_from_slice(&0u16.to_le_bytes()); // Reserved2
    write_record_bytes(&mut out, 0x000D, &reg_payload);
    out
}

/// Returns standard cross-platform Office references for compiling a project from scratch.
/// Emits authentic MS-OVBA `REFERENCECONTROL` (0x0033 + 0x002F + 0x0030) for `MSForms` so Office
/// natively binds `MSForms.UserForm` / `MSForms.Frame` / `MSForms.Label` on both Windows and macOS!
pub fn standard_references_for(names: &[String], host: HostApp, code_page: u16) -> Vec<VbaReference> {
    let mut list = Vec::new();
    let wanted: Vec<String> = if names.is_empty() {
        vec!["stdole".into(), "Office".into(), "MSForms".into()]
    } else {
        names.to_vec()
    };

    for raw in wanted {
        let lower = raw.to_ascii_lowercase();
        // Host app itself (PowerPoint / Excel / Word) is implicit in its own host VBA project
        if (host == HostApp::PowerPoint && lower == "powerpoint")
            || (host == HostApp::Excel && lower == "excel")
            || (host == HostApp::Word && lower == "word")
        {
            continue;
        }
        if lower == "msforms" {
            let libid = r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\Windows\system32\FM20.DLL#Microsoft Forms 2.0 Object Library";
            let raw_bytes = build_msforms_control_reference_bytes(code_page);
            list.push(VbaReference {
                name: "MSForms".into(),
                kind: "control".into(),
                libid: libid.into(),
                guid: "{0D452EE1-E08F-101A-852E-02608C4D0BB4}".into(),
                is_windows_only: false,
                raw_bytes,
            });
            continue;
        }

        let (canonical, libid) = match lower.as_str() {
            "stdole" => (
                "stdole",
                r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation",
            ),
            "office" => (
                "Office",
                r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library",
            ),
            "powerpoint" => (
                "PowerPoint",
                r"*\G{91493440-5A91-11CF-8700-00AA0060263B}#2.12#0#C:\Program Files\Microsoft Office\Root\Office16\MSPPT.OLB#Microsoft PowerPoint 16.0 Object Library",
            ),
            "excel" => (
                "Excel",
                r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE#Microsoft Excel 16.0 Object Library",
            ),
            "word" => (
                "Word",
                r"*\G{00020905-0000-0000-C000-000000000046}#8.7#0#C:\Program Files\Microsoft Office\Root\Office16\MSWORD.OLB#Microsoft Word 16.0 Object Library",
            ),
            _ => continue,
        };
        let raw_bytes = build_registered_reference_bytes(canonical, libid, code_page);
        list.push(VbaReference {
            name: canonical.into(),
            kind: "registered".into(),
            libid: libid.into(),
            guid: extract_guid_from_libid(libid),
            is_windows_only: false,
            raw_bytes,
        });
    }
    list
}

/// Builds authentic MS-OVBA `REFERENCEORIGINAL` + `REFERENCECONTROL` + `REFERENCEEXTENDED` for `MSForms`.
fn build_msforms_control_reference_bytes(code_page: u16) -> Vec<u8> {
    let mut out = Vec::new();
    let name_mbcs = encode_mbcs("MSForms", code_page);
    let name_u16 = encode_utf16le("MSForms");

    // 1. REFERENCENAME (0x0016 + 0x003E)
    write_record_bytes(&mut out, 0x0016, &name_mbcs);
    write_record_bytes(&mut out, 0x003E, &name_u16);

    // 2. REFERENCEORIGINAL (0x0033)
    let orig_lib = encode_mbcs(
        r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\Windows\system32\FM20.DLL#Microsoft Forms 2.0 Object Library",
        code_page,
    );
    write_record_bytes(&mut out, 0x0033, &orig_lib);

    // 3. REFERENCECONTROL (0x002F) with null twiddled libid
    let twiddled = encode_mbcs(r"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##", code_page);
    let mut ctrl_payload = Vec::new();
    ctrl_payload.extend_from_slice(&(twiddled.len() as u32).to_le_bytes());
    ctrl_payload.extend_from_slice(&twiddled);
    ctrl_payload.extend_from_slice(&0u32.to_le_bytes());
    ctrl_payload.extend_from_slice(&0u16.to_le_bytes());
    write_record_bytes(&mut out, 0x002F, &ctrl_payload);

    // 4. NameRecordExtended (0x0016 + 0x003E)
    write_record_bytes(&mut out, 0x0016, &name_mbcs);
    write_record_bytes(&mut out, 0x003E, &name_u16);

    // 5. REFERENCEEXTENDED (0x0030)
    let ext_guid = format!("{{{}}}", uuid::Uuid::new_v4().to_string().to_ascii_uppercase());
    let ext_lib = encode_mbcs(
        &format!(r"*\G{}#2.0#0#MSForms.exd#Microsoft Forms 2.0 Object Library", ext_guid),
        code_page,
    );
    let mut ext_payload = Vec::new();
    ext_payload.extend_from_slice(&(ext_lib.len() as u32).to_le_bytes());
    ext_payload.extend_from_slice(&ext_lib);
    ext_payload.extend_from_slice(&0u32.to_le_bytes()); // Reserved4
    ext_payload.extend_from_slice(&0u16.to_le_bytes()); // Reserved5
    // OriginalTypeLib GUID {0D452EE1-E08F-101A-852E-02608C4D0BB4} in little-endian
    ext_payload.extend_from_slice(&[
        0xE1, 0x2E, 0x45, 0x0D, 0x8F, 0xE0, 0x1A, 0x10,
        0x85, 0x2E, 0x02, 0x60, 0x8C, 0x4D, 0x0B, 0xB4,
    ]);
    ext_payload.extend_from_slice(&1u32.to_le_bytes()); // Cookie
    write_record_bytes(&mut out, 0x0030, &ext_payload);

    out
}

/// Builds a fresh `PROJECTINFORMATION` header block for compiling a VBA project from pure source.
pub fn build_project_info_bytes(project_name: &str, code_page: u16) -> Vec<u8> {
    let mut out = Vec::new();
    write_record_u32(&mut out, 0x0001, 0x0000_0003); // PROJECTSYSKIND = Win64 (universal on modern Office Win & Mac)
    write_record_u32(&mut out, 0x004A, 0x0000_0006); // PROJECTCOMPATVERSION
    write_record_u32(&mut out, 0x0002, 0x0000_0409); // PROJECTLCID
    write_record_u32(&mut out, 0x0014, 0x0000_0409); // PROJECTLCIDINVOKE
    write_record_u16(&mut out, 0x0003, code_page);   // PROJECTCODEPAGE
    write_record_bytes(&mut out, 0x0004, &encode_mbcs(project_name, code_page));
    write_empty_record(&mut out, 0x0005);            // PROJECTDOCSTRING
    write_empty_record(&mut out, 0x0040);            // PROJECTDOCSTRINGUNICODE
    write_empty_record(&mut out, 0x0006);            // PROJECTHELPFILEPATH1
    write_empty_record(&mut out, 0x003D);            // PROJECTHELPFILEPATH2
    write_record_u32(&mut out, 0x0007, 0);           // PROJECTHELPCONTEXT
    write_record_u32(&mut out, 0x0008, 0);           // PROJECTLIBFLAGS
    // PROJECTVERSION (0x0009): Reserved=4, followed by u32 Major + u16 Minor (6 bytes)
    out.extend_from_slice(&0x0009u16.to_le_bytes());
    out.extend_from_slice(&4u32.to_le_bytes());
    out.extend_from_slice(&0x6D3DF1E9u32.to_le_bytes());
    out.extend_from_slice(&0x0064u16.to_le_bytes());
    write_empty_record(&mut out, 0x000C);            // PROJECTCONSTANTS
    write_empty_record(&mut out, 0x003C);            // PROJECTCONSTANTSUNICODE
    out
}

/// Serializes `ParsedDirStream` back into uncompressed `VBA/dir` bytes.
pub fn build_dir_stream(parsed: &ParsedDirStream) -> Vec<u8> {
    let mut out = Vec::new();
    if !parsed.info_bytes.is_empty() {
        out.extend_from_slice(&parsed.info_bytes);
    } else {
        out.extend_from_slice(&build_project_info_bytes(&parsed.project_name, parsed.code_page));
    }

    for r in &parsed.references {
        if !r.raw_bytes.is_empty() {
            out.extend_from_slice(&r.raw_bytes);
        } else if !r.libid.is_empty() {
            out.extend_from_slice(&build_registered_reference_bytes(&r.name, &r.libid, parsed.code_page));
        }
    }

    write_record_u16(&mut out, 0x000F, parsed.modules.len() as u16);
    write_record_u16(&mut out, 0x0013, parsed.project_cookie);

    for m in &parsed.modules {
        let name = m.name.as_str();
        let stream_name = if m.stream_name.is_empty() { name } else { m.stream_name.as_str() };
        write_record_bytes(&mut out, 0x0019, &encode_mbcs(name, parsed.code_page));
        write_record_bytes(&mut out, 0x0047, &encode_utf16le(name));
        write_record_bytes(&mut out, 0x001A, &encode_mbcs(stream_name, parsed.code_page));
        write_record_bytes(&mut out, 0x0032, &encode_utf16le(stream_name));
        write_record_bytes(&mut out, 0x001C, &encode_mbcs(&m.doc_string, parsed.code_page));
        write_record_bytes(&mut out, 0x0048, &encode_utf16le(&m.doc_string));
        write_record_u32(&mut out, 0x0031, m.text_offset);
        write_record_u32(&mut out, 0x001E, m.help_context);
        write_record_u16(&mut out, 0x002C, m.cookie);
        write_empty_record(&mut out, if m.is_procedural { 0x0021 } else { 0x0022 });
        if m.is_read_only {
            write_empty_record(&mut out, 0x0025);
        }
        if m.is_private {
            write_empty_record(&mut out, 0x0028);
        }
        write_empty_record(&mut out, 0x002B);
    }

    write_empty_record(&mut out, 0x0010);
    out
}
