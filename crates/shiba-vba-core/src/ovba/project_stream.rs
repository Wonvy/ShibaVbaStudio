use crate::model::ComponentKind;
use std::collections::HashSet;

#[derive(Debug, Default, Clone)]
pub struct ProjectStreamMeta {
    pub project_name: String,
    pub project_id: String,
    pub is_locked_for_viewing: bool,
    pub has_protection_bits: bool,
    pub modules: HashSet<String>,
    pub classes: HashSet<String>,
    pub forms: HashSet<String>,
    pub documents: HashSet<String>,
}

/// Parses the OLE `PROJECT` stream text to classify components and detect password protection.
pub fn parse_project_stream(project_text: &str) -> ProjectStreamMeta {
    let mut meta = ProjectStreamMeta::default();
    let mut current_section = String::new();

    for raw_line in project_text.lines() {
        let line = raw_line.trim();
        if line.is_empty() {
            continue;
        }
        if line.starts_with('[') && line.ends_with(']') {
            current_section = line.to_ascii_uppercase();
            continue;
        }
        if !current_section.is_empty() {
            continue;
        }
        let Some(eq) = line.find('=') else {
            continue;
        };
        let key = line[..eq].trim();
        let val = line[eq + 1..].trim();

        if key.eq_ignore_ascii_case("Name") {
            meta.project_name = val.trim_matches('"').to_string();
        } else if key.eq_ignore_ascii_case("ID") {
            meta.project_id = val.trim_matches('"').to_string();
        } else if key.eq_ignore_ascii_case("Module") {
            meta.modules.insert(val.to_ascii_lowercase());
        } else if key.eq_ignore_ascii_case("Class") {
            meta.classes.insert(val.to_ascii_lowercase());
        } else if key.eq_ignore_ascii_case("BaseClass") {
            meta.forms.insert(val.to_ascii_lowercase());
        } else if key.eq_ignore_ascii_case("Document") {
            let doc_name = val.split('/').next().unwrap_or(val).trim();
            if !doc_name.is_empty() {
                meta.documents.insert(doc_name.to_ascii_lowercase());
            }
        } else if key.eq_ignore_ascii_case("GC") {
            let dec = decrypt_protection_field(val);
            if !dec.is_empty() && dec[0] == 0x00 {
                meta.is_locked_for_viewing = true;
            }
        } else if key.eq_ignore_ascii_case("CMG") {
            let dec = decrypt_protection_field(val);
            if dec.len() >= 4 {
                let state = u32::from_le_bytes([dec[0], dec[1], dec[2], dec[3]]);
                if (state & 0x07) != 0 {
                    meta.has_protection_bits = true;
                }
            }
        }
    }

    meta
}

/// MS-OVBA 2.4.3.3 decryption for CMG / DPB / GC hex values.
pub fn decrypt_protection_field(hex_value: &str) -> Vec<u8> {
    let clean = hex_value.trim().trim_matches('"');
    if clean.len() < 6 || clean.len() % 2 != 0 {
        return Vec::new();
    }
    let mut enc = Vec::with_capacity(clean.len() / 2);
    for i in (0..clean.len()).step_by(2) {
        let Ok(b) = u8::from_str_radix(&clean[i..i + 2], 16) else {
            return Vec::new();
        };
        enc.push(b);
    }

    let seed = enc[0];
    let version = enc[1] ^ seed;
    let proj_key = enc[2] ^ seed;
    let ignored_len = ((seed & 0x06) / 2) as usize;

    let mut unenc1 = proj_key;
    let mut enc1 = enc[2];
    let mut enc2 = enc[1];
    let mut idx = 3usize;

    let mut next_byte = |cur_idx: &mut usize| -> u8 {
        if *cur_idx >= enc.len() {
            return 0;
        }
        let b_enc = enc[*cur_idx];
        *cur_idx += 1;
        let b = b_enc ^ enc2.wrapping_add(unenc1);
        enc2 = enc1;
        enc1 = b_enc;
        unenc1 = b;
        b
    };

    for _ in 0..ignored_len {
        if idx >= enc.len() {
            break;
        }
        next_byte(&mut idx);
    }
    if idx + 4 > enc.len() || version == 0 {
        return Vec::new();
    }

    let b0 = next_byte(&mut idx);
    let b1 = next_byte(&mut idx);
    let b2 = next_byte(&mut idx);
    let b3 = next_byte(&mut idx);
    let data_len = u32::from_le_bytes([b0, b1, b2, b3]) as usize;
    if data_len > enc.len().saturating_sub(idx) {
        return Vec::new();
    }

    let mut res = Vec::with_capacity(data_len);
    for _ in 0..data_len {
        res.push(next_byte(&mut idx));
    }
    res
}

/// Computes the MS-OVBA 2.4.3.1 `ProjectKey` (sum of bytes in ProjectId modulo 256).
pub fn compute_project_key(project_id: &str) -> u8 {
    let clean = project_id.trim().trim_matches('"');
    let mut sum: u8 = 0;
    for b in clean.bytes() {
        sum = sum.wrapping_add(b);
    }
    sum
}

/// MS-OVBA 2.4.3.2 encryption for `CMG`, `DPB`, and `GC` hex fields in the `PROJECT` stream.
/// Office VBE validates `ProjectKey`, `Version=2`, `IgnoredLength`, and `DataLength` on load;
/// invalid hex strings cause Office to reject the entire `vbaProject.bin` ("Errors during load").
pub fn encrypt_protection_field(project_id: &str, seed: u8, data: &[u8]) -> String {
    let proj_key = compute_project_key(project_id);
    let version_enc = 2u8 ^ seed;
    let proj_key_enc = proj_key ^ seed;
    let ignored_len = ((seed & 0x06) / 2) as usize;

    let mut out = Vec::with_capacity(3 + ignored_len + 4 + data.len());
    out.push(seed);
    out.push(version_enc);
    out.push(proj_key_enc);

    let mut unenc1 = proj_key;
    let mut enc1 = proj_key_enc;
    let mut enc2 = version_enc;

    let mut push_plain = |plain: u8| {
        let enc = plain ^ enc2.wrapping_add(unenc1);
        out.push(enc);
        enc2 = enc1;
        enc1 = enc;
        unenc1 = plain;
    };

    for _ in 0..ignored_len {
        push_plain(seed);
    }
    for b in (data.len() as u32).to_le_bytes() {
        push_plain(b);
    }
    for &b in data {
        push_plain(b);
    }

    let mut hex = String::with_capacity(out.len() * 2);
    for b in out {
        use std::fmt::Write;
        let _ = write!(&mut hex, "{:02X}", b);
    }
    hex
}

/// Builds a clean, spec-compliant `PROJECT` stream from scratch for a compiled VBA project.
pub fn build_project_stream(
    project_name: &str,
    project_guid: &str,
    host: crate::model::HostApp,
    components: &[(String, ComponentKind)],
    has_forms: bool,
) -> String {
    let mut lines = Vec::new();
    lines.push(format!("ID=\"{}\"", project_guid));
    if has_forms {
        lines.push("Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}".into());
    }
    for (name, kind) in components {
        match kind {
            ComponentKind::Module => lines.push(format!("Module={}", name)),
            ComponentKind::Class => lines.push(format!("Class={}", name)),
            ComponentKind::Form => lines.push(format!("BaseClass={}", name)),
            ComponentKind::Document => lines.push(format!("Document={}/&H00000000", name)),
        }
    }
    lines.push("HelpFile=\"\"".into());
    lines.push(format!("Name=\"{}\"", project_name));
    lines.push("HelpContextID=\"0\"".into());
    lines.push("VersionCompatible32=\"393222000\"".into());
    // Spec-exact MS-OVBA 2.4.3.2 unprotected CMG (0x00000000), DPB (0x00), GC (0xFF = unlocked)
    let cmg = encrypt_protection_field(project_guid, 0xCE, &[0x00, 0x00, 0x00, 0x00]);
    let dpb = encrypt_protection_field(project_guid, 0xC3, &[0x00]);
    let gc = encrypt_protection_field(project_guid, 0xB8, &[0xFF]);
    lines.push(format!("CMG=\"{}\"", cmg));
    lines.push(format!("DPB=\"{}\"", dpb));
    lines.push(format!("GC=\"{}\"", gc));
    lines.push(String::new());
    lines.push("[Host Extender Info]".into());
    lines.push("&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000".into());
    match host {
        crate::model::HostApp::PowerPoint => {
            lines.push("&H00000002={91493446-5A91-11CF-8700-00AA0060263B};PPT11.0;&H00000000".into());
        }
        crate::model::HostApp::Excel => {
            lines.push("&H00000002={00020813-0000-0000-C000-000000000046};Excel8.0;&H00000000".into());
        }
        crate::model::HostApp::Word => {
            lines.push("&H00000002={00020905-0000-0000-C000-000000000046};Word8.0;&H00000000".into());
        }
    }
    lines.push(String::new());
    lines.push("[Workspace]".into());
    for (name, kind) in components {
        match kind {
            ComponentKind::Form => lines.push(format!("{}=0, 0, 0, 0, C, 0, 0, 0, 0, C", name)),
            _ => lines.push(format!("{}=0, 0, 0, 0, C", name)),
        }
    }
    lines.join("\r\n") + "\r\n"
}

/// Builds the `PROJECTwm` stream mapping MBCS and UTF-16LE module names.
pub fn build_project_wm_stream(names: &[String], encode_mbcs: impl Fn(&str) -> Vec<u8>) -> Vec<u8> {
    let mut out = Vec::new();
    for name in names {
        out.extend_from_slice(&encode_mbcs(name));
        out.push(0x00);
        for unit in name.encode_utf16() {
            out.extend_from_slice(&unit.to_le_bytes());
        }
        out.extend_from_slice(&[0x00, 0x00]);
    }
    out.extend_from_slice(&[0x00, 0x00]);
    out
}

/// Updates an existing `PROJECT` stream text for add/rename/delete operations.
pub fn add_component_to_project_text(text: &str, name: &str, kind: ComponentKind) -> String {
    let entry_line = match kind {
        ComponentKind::Class => format!("Class={}", name),
        ComponentKind::Form => format!("BaseClass={}", name),
        ComponentKind::Document => format!("Document={}/&H00000000", name),
        ComponentKind::Module => format!("Module={}", name),
    };
    let mut lines: Vec<String> = text.replace("\r\n", "\n").replace('\r', "\n")
        .trim_end_matches('\n')
        .split('\n')
        .map(|s| s.to_string())
        .collect();

    let mut insert_idx = 0usize;
    let mut has_forms_pkg = false;
    for (i, l) in lines.iter().enumerate() {
        let t = l.trim();
        if t.starts_with('[') {
            break;
        }
        if t.to_ascii_uppercase().contains("AC9F2F90-E877-11CE-9F68-00AA00574A4F") {
            has_forms_pkg = true;
        }
        if t.starts_with("Document=")
            || t.starts_with("Module=")
            || t.starts_with("Class=")
            || t.starts_with("BaseClass=")
            || t.starts_with("ID=")
        {
            insert_idx = i + 1;
        }
    }
    lines.insert(insert_idx, entry_line);
    if kind == ComponentKind::Form && !has_forms_pkg {
        lines.insert(
            insert_idx + 1,
            "Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}".into(),
        );
    }
    if lines.iter().any(|l| l.trim().eq_ignore_ascii_case("[Workspace]")) {
        if kind == ComponentKind::Form {
            lines.push(format!("{}=0, 0, 0, 0, C, 0, 0, 0, 0, C", name));
        } else {
            lines.push(format!("{}=0, 0, 0, 0, C", name));
        }
    }
    lines.join("\r\n") + "\r\n"
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn protection_field_matches_real_office_bytes() {
        let id = "{26EA96EE-24DC-4DB3-895B-FC966B0F1249}";
        assert_eq!(compute_project_key(id), 0x0B);
        let gc = encrypt_protection_field(id, 0xB8, &[0xFF]);
        assert_eq!(gc, "B8BAB3C4B4C4B43B");
        assert_eq!(decrypt_protection_field(&gc), vec![0xFF]);

        let cmg = encrypt_protection_field(id, 0xCE, &[0x00, 0x00, 0x00, 0x00]);
        assert_eq!(decrypt_protection_field(&cmg), vec![0x00, 0x00, 0x00, 0x00]);

        let dpb = encrypt_protection_field(id, 0xC3, &[0x00]);
        assert_eq!(decrypt_protection_field(&dpb), vec![0x00]);
    }
}
