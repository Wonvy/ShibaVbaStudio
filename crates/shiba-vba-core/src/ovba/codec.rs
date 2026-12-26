use crate::error::{Result, ShibaError};
use crate::model::{ComponentKind, HostApp, VbaComponent, VbaProjectModel, VbaReference};
use crate::oforms;
use crate::ovba::charset::make_code_page_safe;
use crate::ovba::compression::{compress, decompress};
use crate::ovba::dir_stream::{
    build_dir_stream, build_project_info_bytes, decode_mbcs, encode_mbcs, format_code_page_name,
    parse_dir_stream, standard_references_for, DirModuleRecord, ParsedDirStream,
};
use crate::ovba::project_stream::{
    build_project_stream, build_project_wm_stream, parse_project_stream, ProjectStreamMeta,
};
use regex::Regex;
use std::collections::HashMap;
use std::io::{Cursor, Read, Write};
use uuid::Uuid;

pub const CLEAN_VBA_PROJECT_HEADER: &[u8] = &[0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

/// Reads a complete `vbaProject.bin` (CFB) including all components, references, and UserForm layouts.
pub fn read_vba_project(
    vba_project_bytes: &[u8],
    host: HostApp,
    has_custom_ui: bool,
    has_digital_signature: bool,
) -> Result<VbaProjectModel> {
    let cursor = Cursor::new(vba_project_bytes);
    let mut comp = cfb::CompoundFile::open(cursor)
        .map_err(|e| ShibaError::InvalidFormat(format!("Failed to open vbaProject.bin CFB: {}", e)))?;

    let dir_compressed = read_stream_bytes(&mut comp, "/VBA/dir")
        .ok_or_else(|| ShibaError::InvalidFormat("vbaProject.bin missing /VBA/dir stream".into()))?;
    let dir_decompressed = decompress(&dir_compressed, 0)?;
    let parsed_dir = parse_dir_stream(&dir_decompressed);

    let code_page = if parsed_dir.code_page > 0 { parsed_dir.code_page } else { 936 };
    let project_text = read_stream_bytes(&mut comp, "/PROJECT")
        .map(|b| decode_mbcs(&b, code_page))
        .unwrap_or_default();
    let project_meta = parse_project_stream(&project_text);

    let project_name = if !project_meta.project_name.is_empty() {
        project_meta.project_name.clone()
    } else {
        parsed_dir.project_name.clone()
    };

    let mut components = Vec::new();
    for m in &parsed_dir.modules {
        let comp_name = if !m.name.is_empty() { &m.name } else { &m.stream_name };
        let kind = resolve_component_kind(comp_name, m, &project_meta, &comp);

        let stream_path = format!("/VBA/{}", m.stream_name);
        let fallback_path = format!("/VBA/{}", comp_name);
        let mod_bytes = read_stream_bytes(&mut comp, &stream_path)
            .or_else(|| read_stream_bytes(&mut comp, &fallback_path))
            .unwrap_or_default();

        let raw_source = if !mod_bytes.is_empty() {
            let start = (m.text_offset as usize).min(mod_bytes.len());
            if start < mod_bytes.len() {
                decompress(&mod_bytes, start)
                    .map(|b| decode_mbcs(&b, code_page))
                    .unwrap_or_else(|_| try_fallback_decompress(&mod_bytes, code_page))
            } else {
                String::new()
            }
        } else {
            String::new()
        };

        let (header, body) = split_attribute_header(&raw_source);
        let subs = if kind == ComponentKind::Module {
            extract_sub_names(&body)
        } else {
            Vec::new()
        };

        let form_layout = if kind == ComponentKind::Form {
            oforms::reader::parse_form_from_cfb(&mut comp, comp_name, code_page).ok()
        } else {
            None
        };

        components.push(VbaComponent {
            name: comp_name.to_string(),
            stream_name: m.stream_name.clone(),
            kind,
            attribute_header: header,
            code: body,
            subs,
            relative_path: None,
            form_layout,
        });
    }

    Ok(VbaProjectModel {
        project_name,
        host,
        code_page,
        encoding_name: format_code_page_name(code_page),
        is_password_protected: project_meta.is_locked_for_viewing,
        has_custom_ui,
        has_digital_signature,
        references: parsed_dir.references,
        components,
    })
}

/// Input component for compiling a fresh `vbaProject.bin` from modular source files.
#[derive(Debug, Clone)]
pub struct CompileComponentInput {
    pub name: String,
    pub kind: ComponentKind,
    pub code: String,
    pub attribute_header: Option<String>,
    pub form_layout: Option<crate::model::UserFormLayout>,
    /// Optional binary image assets referenced by `picture_asset` in form controls (asset name -> raw bytes).
    pub form_assets: HashMap<String, Vec<u8>>,
}

/// Compiles a complete, Office-ready `vbaProject.bin` (MS-CFB + MS-OVBA + MS-OFORMS) purely in Rust!
/// Works identically on Windows, macOS, and Linux with ZERO Office COM dependency.
pub fn compile_vba_project_bin(
    project_name: &str,
    host: HostApp,
    code_page: u16,
    reference_names: &[String],
    existing_references: Option<&[VbaReference]>,
    components: &[CompileComponentInput],
) -> Result<Vec<u8>> {
    let cursor = Cursor::new(Vec::new());
    // MS-OVBA 2.2.1 STRICTLY requires Compound File Binary Version 3 (512-byte sectors);
    // CFB v4 (4096-byte sectors) is rejected by Office VBE with "Errors during load".
    let mut comp = cfb::CompoundFile::create_with_version(cfb::Version::V3, cursor)
        .map_err(|e| ShibaError::Build(format!("Failed to create CFB v3 container: {}", e)))?;

    comp.create_storage("/VBA")
        .map_err(|e| ShibaError::Build(format!("Failed to create /VBA storage: {}", e)))?;

    // Clean _VBA_PROJECT header (strips old P-code so Win & Mac Office cleanly recompile on load)
    write_stream_bytes(&mut comp, "/VBA/_VBA_PROJECT", CLEAN_VBA_PROJECT_HEADER)?;

    let mut dir_modules = Vec::new();
    let mut proj_entries = Vec::new();
    let mut wm_names = Vec::new();
    let mut has_forms = false;

    for item in components {
        let full_source = build_binary_module_source(
            &item.name,
            item.kind,
            item.attribute_header.as_deref(),
            &item.code,
        );
        let (safe_source, _) = make_code_page_safe(&full_source.replace("\r\n", "\n"), code_page);
        let mbcs = encode_mbcs(&safe_source.replace('\n', "\r\n"), code_page);
        let compressed = compress(&mbcs);
        let stream_path = format!("/VBA/{}", item.name);
        write_stream_bytes(&mut comp, &stream_path, &compressed)?;

        if item.kind == ComponentKind::Form {
            has_forms = true;
            if let Some(ref layout) = item.form_layout {
                oforms::writer::write_form_to_cfb(
                    &mut comp,
                    layout,
                    &item.form_assets,
                    code_page,
                )?;
            } else {
                // Default blank form layout if none provided
                let blank = crate::model::UserFormLayout {
                    name: item.name.clone(),
                    caption: item.name.clone(),
                    width: 320.0,
                    height: 240.0,
                    back_color: "#F0F0F0".into(),
                    fore_color: "#000000".into(),
                    font_name: "Microsoft YaHei UI".into(),
                    font_size: 9.0,
                    source: "source".into(),
                    warning: String::new(),
                    controls: Vec::new(),
                };
                oforms::writer::write_form_to_cfb(&mut comp, &blank, &item.form_assets, code_page)?;
            }
        }

        dir_modules.push(DirModuleRecord {
            name: item.name.clone(),
            stream_name: item.name.clone(),
            doc_string: String::new(),
            text_offset: 0,
            help_context: 0,
            cookie: 0xFFFF,
            is_procedural: item.kind == ComponentKind::Module,
            is_read_only: false,
            is_private: item.kind == ComponentKind::Form,
        });
        proj_entries.push((item.name.clone(), item.kind));
        wm_names.push(item.name.clone());
    }

    // Build References (strip any Windows-only references automatically)
    let references: Vec<VbaReference> = if let Some(existing) = existing_references {
        let filtered: Vec<VbaReference> = existing
            .iter()
            .filter(|r| !r.is_windows_only)
            .cloned()
            .collect();
        if filtered.is_empty() {
            standard_references_for(reference_names, host, code_page)
        } else {
            filtered
        }
    } else {
        standard_references_for(reference_names, host, code_page)
    };

    let parsed_dir = ParsedDirStream {
        info_bytes: build_project_info_bytes(project_name, code_page),
        code_page,
        project_name: project_name.to_string(),
        project_cookie: 0xFFFF,
        references,
        modules: dir_modules,
    };

    let dir_uncompressed = build_dir_stream(&parsed_dir);
    let dir_compressed = compress(&dir_uncompressed);
    write_stream_bytes(&mut comp, "/VBA/dir", &dir_compressed)?;

    let project_guid = format!("{{{}}}", Uuid::new_v4().to_string().to_ascii_uppercase());
    let project_text = build_project_stream(project_name, &project_guid, host, &proj_entries, has_forms);
    write_stream_bytes(&mut comp, "/PROJECT", &encode_mbcs(&project_text, code_page))?;

    let wm_bytes = build_project_wm_stream(&wm_names, |s| encode_mbcs(s, code_page));
    write_stream_bytes(&mut comp, "/PROJECTwm", &wm_bytes)?;

    comp.flush()
        .map_err(|e| ShibaError::Build(format!("Failed to flush CFB: {}", e)))?;
    Ok(comp.into_inner().into_inner())
}

/// Splits leading `Attribute VB_*` lines from VBA code body, normalizing line endings to `\n`.
pub fn split_attribute_header(raw: &str) -> (String, String) {
    let norm = raw.replace("\r\n", "\n").replace('\r', "\n");
    let mut header_lines = Vec::new();
    let mut body_start = 0usize;
    let lines: Vec<&str> = norm.split('\n').collect();

    for (i, line) in lines.iter().enumerate() {
        let trimmed = line.trim();
        if trimmed.starts_with("Attribute VB_")
            || trimmed.starts_with("VERSION ")
            || trimmed == "BEGIN"
            || trimmed == "END"
            || trimmed.starts_with("MultiUse =")
        {
            header_lines.push(*line);
            body_start = i + 1;
        } else if trimmed.is_empty() && header_lines.is_empty() {
            body_start = i + 1;
        } else {
            break;
        }
    }

    let body = lines[body_start..].join("\n").trim_start_matches('\n').to_string();
    (header_lines.join("\n"), body)
}

/// Rebuilds full MS-OVBA source stream with proper `Attribute VB_*` header and CRLF line endings.
pub fn build_binary_module_source(
    name: &str,
    kind: ComponentKind,
    existing_header: Option<&str>,
    body: &str,
) -> String {
    let mut header_lines = Vec::new();
    header_lines.push(format!("Attribute VB_Name = \"{}\"", name));

    match kind {
        ComponentKind::Module => {}
        ComponentKind::Class => {
            // MS-OVBA requires CLSID_VBClassModule in Attribute VB_Base inside vbaProject.bin!
            header_lines.push("Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"".into());
            header_lines.push("Attribute VB_GlobalNameSpace = False".into());
            header_lines.push("Attribute VB_Creatable = False".into());
            header_lines.push("Attribute VB_PredeclaredId = False".into());
            header_lines.push("Attribute VB_Exposed = False".into());
            header_lines.push("Attribute VB_TemplateDerived = False".into());
            header_lines.push("Attribute VB_Customizable = False".into());
        }
        ComponentKind::Form => {
            let base_guid = existing_header
                .and_then(|h| {
                    h.lines()
                        .find(|l| l.trim().starts_with("Attribute VB_Base ="))
                        .map(|l| l.trim().to_string())
                })
                .unwrap_or_else(|| {
                    let g1 = Uuid::new_v4().to_string().to_ascii_uppercase();
                    let g2 = Uuid::new_v4().to_string().to_ascii_uppercase();
                    format!("Attribute VB_Base = \"0{{{}}}{{{}}}\"", g1, g2)
                });
            header_lines.push(base_guid);
            header_lines.push("Attribute VB_GlobalNameSpace = False".into());
            header_lines.push("Attribute VB_Creatable = False".into());
            header_lines.push("Attribute VB_PredeclaredId = True".into());
            header_lines.push("Attribute VB_Exposed = False".into());
            header_lines.push("Attribute VB_TemplateDerived = False".into());
            header_lines.push("Attribute VB_Customizable = False".into());
        }
        ComponentKind::Document => {
            if let Some(h) = existing_header {
                for l in h.lines() {
                    let t = l.trim();
                    if t.starts_with("Attribute VB_") && !t.starts_with("Attribute VB_Name") {
                        header_lines.push(t.to_string());
                    }
                }
            }
        }
    }

    // Preserve extra custom attributes (e.g. VB_UserMemId / VB_Description) if present in body or header
    let clean_body = body.replace("\r\n", "\n").replace('\r', "\n");
    let mut full = header_lines.join("\r\n");
    full.push_str("\r\n");
    full.push_str(&clean_body.replace('\n', "\r\n"));
    if !full.ends_with("\r\n") {
        full.push_str("\r\n");
    }
    full
}

/// Extracts runnable `Sub` procedure names from a VBA module body.
pub fn extract_sub_names(body: &str) -> Vec<String> {
    let re = Regex::new(
        r"(?im)^\s*(?:(?:Public|Friend)\s+)?(?:Static\s+)?Sub\s+([A-Za-z_\u{4e00}-\u{9fff}][\w\u{4e00}-\u{9fff}]*)\s*\(\s*\)",
    )
    .unwrap();
    let mut out = Vec::new();
    for cap in re.captures_iter(body) {
        if let Some(m) = cap.get(1) {
            let name = m.as_str().to_string();
            if !out.iter().any(|x: &String| x.eq_ignore_ascii_case(&name)) {
                out.push(name);
            }
        }
    }
    out
}

fn resolve_component_kind<R: Read + std::io::Seek>(
    comp_name: &str,
    m: &DirModuleRecord,
    meta: &ProjectStreamMeta,
    cfb: &cfb::CompoundFile<R>,
) -> ComponentKind {
    let lower = comp_name.to_ascii_lowercase();
    if meta.modules.contains(&lower) {
        return ComponentKind::Module;
    }
    if meta.classes.contains(&lower) {
        return ComponentKind::Class;
    }
    if meta.forms.contains(&lower) {
        return ComponentKind::Form;
    }
    if meta.documents.contains(&lower) {
        return ComponentKind::Document;
    }
    if cfb.is_storage(format!("/{}", comp_name)) && cfb.is_stream(format!("/{}/f", comp_name)) {
        return ComponentKind::Form;
    }
    if m.is_procedural {
        ComponentKind::Module
    } else {
        ComponentKind::Class
    }
}

fn try_fallback_decompress(data: &[u8], code_page: u16) -> String {
    for i in (0..data.len().saturating_sub(3)).rev() {
        if data[i] == 0x01 {
            let hdr = u16::from_le_bytes([data[i + 1], data[i + 2]]);
            if ((hdr >> 12) & 0x07) == 3 {
                if let Ok(dec) = decompress(data, i) {
                    let txt = decode_mbcs(&dec, code_page);
                    if txt.contains("Attribute VB_") {
                        return txt;
                    }
                }
            }
        }
    }
    String::new()
}

pub(crate) fn read_stream_bytes<R: Read + std::io::Seek>(
    comp: &mut cfb::CompoundFile<R>,
    path: &str,
) -> Option<Vec<u8>> {
    let mut stream = comp.open_stream(path).ok()?;
    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).ok()?;
    Some(buf)
}

pub(crate) fn write_stream_bytes<RW: Read + Write + std::io::Seek>(
    comp: &mut cfb::CompoundFile<RW>,
    path: &str,
    data: &[u8],
) -> Result<()> {
    let mut stream = comp
        .create_stream(path)
        .map_err(|e| ShibaError::Build(format!("Failed to create CFB stream {}: {}", path, e)))?;
    stream
        .write_all(data)
        .map_err(|e| ShibaError::Build(format!("Failed to write CFB stream {}: {}", path, e)))?;
    Ok(())
}
