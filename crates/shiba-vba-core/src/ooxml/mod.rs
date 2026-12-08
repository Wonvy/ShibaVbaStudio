pub mod skeleton;

use crate::error::{Result, ShibaError};
use crate::model::HostApp;
use std::collections::BTreeMap;
use std::fs::File;
use std::io::{Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone)]
pub struct OoxmlInspection {
    pub host: HostApp,
    pub package_type: String,
    pub is_addin: bool,
    pub has_custom_ui: bool,
    pub custom_ui_path: Option<String>,
    pub custom_ui_xml: Option<String>,
    pub custom_ui_images: BTreeMap<String, Vec<u8>>,
    pub has_digital_signature: bool,
    pub vba_entry_path: String,
    pub vba_project_bytes: Option<Vec<u8>>,
}

/// Reads metadata, `vbaProject.bin`, `customUI14.xml`, and Ribbon images from any `.pptm`/`.ppam`/`.xlsm`/`.xlam`/`.docm`.
pub fn inspect_package(path: &Path) -> Result<OoxmlInspection> {
    let ext = path
        .extension()
        .and_then(|s| s.to_str())
        .unwrap_or("pptm")
        .to_ascii_lowercase();
    let host = HostApp::from_extension(&ext);
    let mut is_addin = matches!(ext.as_str(), "ppam" | "xlam");

    let file = File::open(path)?;
    let mut zip = ZipArchive::new(file)?;

    let mut has_custom_ui = false;
    let mut custom_ui_path = None;
    let mut custom_ui_xml = None;
    let mut custom_ui_images = BTreeMap::new();
    let mut has_digital_signature = false;
    let mut vba_entry_path = host.default_vba_entry_path().to_string();
    let mut vba_project_bytes = None;

    for i in 0..zip.len() {
        let mut entry = zip.by_index(i)?;
        let name = entry.name().replace('\\', "/");
        let lower = name.to_ascii_lowercase();

        if lower == "[content_types].xml" {
            let mut s = String::new();
            let _ = entry.read_to_string(&mut s);
            if s.contains("addin.macroEnabled.main+xml") {
                is_addin = true;
            }
        } else if lower.ends_with("vbaproject.bin") {
            let mut buf = Vec::new();
            entry.read_to_end(&mut buf)?;
            vba_entry_path = name;
            vba_project_bytes = Some(buf);
        } else if lower.ends_with("vbaprojectsignature.bin") {
            has_digital_signature = true;
        } else if lower.starts_with("customui/") && lower.ends_with(".xml") && !lower.contains("_rels/") {
            let mut s = String::new();
            let _ = entry.read_to_string(&mut s);
            has_custom_ui = true;
            custom_ui_path = Some(name);
            custom_ui_xml = Some(s);
        } else if lower.starts_with("customui/images/") && !entry.is_dir() {
            let mut buf = Vec::new();
            entry.read_to_end(&mut buf)?;
            if let Some(fname) = name.rsplit('/').next() {
                custom_ui_images.insert(fname.to_string(), buf);
            }
        }
    }

    Ok(OoxmlInspection {
        host,
        package_type: if is_addin && host == HostApp::PowerPoint {
            "ppam".into()
        } else {
            ext
        },
        is_addin,
        has_custom_ui,
        custom_ui_path,
        custom_ui_xml,
        custom_ui_images,
        has_digital_signature,
        vba_entry_path,
        vba_project_bytes,
    })
}

/// Packages a brand-new `.pptm` / `.ppam` from either a clean built-in skeleton OR an optional host template,
/// injecting `vbaProject.bin`, optional `customUI14.xml`, and optional rendered Ribbon PNG icons!
pub fn write_compiled_package(
    output_path: &Path,
    host: HostApp,
    is_addin: bool,
    vba_project_bytes: &[u8],
    custom_ui_xml: Option<&str>,
    ribbon_images: &BTreeMap<String, Vec<u8>>,
    host_template: Option<&Path>,
) -> Result<()> {
    if let Some(parent) = output_path.parent() {
        std::fs::create_dir_all(parent)?;
    }

    let vba_entry = host.default_vba_entry_path();
    let has_custom_ui = custom_ui_xml.is_some();

    let mut entries: BTreeMap<String, Vec<u8>> = BTreeMap::new();

    if let Some(tpl_path) = host_template {
        let tpl_file = File::open(tpl_path)?;
        let mut src_zip = ZipArchive::new(tpl_file)?;
        for i in 0..src_zip.len() {
            let mut entry = src_zip.by_index(i)?;
            if entry.is_dir() {
                continue;
            }
            let name = entry.name().replace('\\', "/");
            let lower = name.to_ascii_lowercase();
            // Strip old signature & old vbaProject.bin (and customUI if overridden)
            if lower.ends_with("vbaprojectsignature.bin") || lower.ends_with("vbaproject.bin") {
                continue;
            }
            if has_custom_ui && lower.starts_with("customui/") {
                continue;
            }
            let mut data = Vec::new();
            entry.read_to_end(&mut data)?;
            if lower == "[content_types].xml" {
                let text = String::from_utf8_lossy(&data).to_string();
                let patched = patch_content_types(&text, host, is_addin, vba_entry);
                entries.insert(name, patched.into_bytes());
            } else if lower == "_rels/.rels" && has_custom_ui {
                let text = String::from_utf8_lossy(&data).to_string();
                let patched = ensure_custom_ui_root_rel(&text);
                entries.insert(name, patched.into_bytes());
            } else if lower == "ppt/_rels/presentation.xml.rels"
                || lower == "xl/_rels/workbook.xml.rels"
                || lower == "word/_rels/document.xml.rels"
            {
                let text = String::from_utf8_lossy(&data).to_string();
                let patched = skeleton::ensure_vba_rel(&text);
                entries.insert(name, patched.into_bytes());
            } else {
                entries.insert(name, data);
            }
        }
    } else {
        for (k, v) in skeleton::minimal_powerpoint_skeleton(is_addin, has_custom_ui) {
            entries.insert(k, v);
        }
    }

    entries.insert(vba_entry.to_string(), vba_project_bytes.to_vec());

    if let Some(xml) = custom_ui_xml {
        entries.insert("customUI/customUI14.xml".into(), xml.as_bytes().to_vec());
        if !ribbon_images.is_empty() {
            let mut rels = String::from(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n",
            );
            for (img_name, img_bytes) in ribbon_images {
                let id_stem = img_name
                    .strip_suffix(".png")
                    .or_else(|| img_name.strip_suffix(".PNG"))
                    .unwrap_or(img_name);
                rels.push_str(&format!(
                    "  <Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"images/{}\"/>\n",
                    id_stem, img_name
                ));
                entries.insert(format!("customUI/images/{}", img_name), img_bytes.clone());
            }
            rels.push_str("</Relationships>");
            entries.insert("customUI/_rels/customUI14.xml.rels".into(), rels.into_bytes());
        }
    }

    // Write atomically via temp file
    let tmp_path = output_path.with_extension(format!("shibatmp.{}", uuid::Uuid::new_v4().simple()));
    {
        let out_file = File::create(&tmp_path)?;
        let mut zip = ZipWriter::new(out_file);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for (name, bytes) in &entries {
            zip.start_file(name, opts)?;
            zip.write_all(bytes)?;
        }
        zip.finish()?;
    }

    if output_path.exists() {
        let _ = std::fs::remove_file(output_path);
    }
    std::fs::rename(&tmp_path, output_path).map_err(|e| {
        let _ = std::fs::remove_file(&tmp_path);
        ShibaError::Io(e)
    })?;

    Ok(())
}

/// Atomically replaces `vbaProject.bin` inside an existing `.pptm` / `.ppam` / `.xlsm` while preserving all other parts.
pub fn replace_vba_project_bin(package_path: &Path, new_vba_bytes: &[u8]) -> Result<()> {
    let inspection = inspect_package(package_path)?;
    let tmp_path = package_path.with_extension(format!("shibatmp.{}", uuid::Uuid::new_v4().simple()));
    {
        let src_file = File::open(package_path)?;
        let mut src_zip = ZipArchive::new(src_file)?;
        let out_file = File::create(&tmp_path)?;
        let mut dst_zip = ZipWriter::new(out_file);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

        let target_norm = inspection.vba_entry_path.to_ascii_lowercase();
        let mut wrote_vba = false;

        for i in 0..src_zip.len() {
            let mut entry = src_zip.by_index(i)?;
            if entry.is_dir() {
                continue;
            }
            let name = entry.name().replace('\\', "/");
            let lower = name.to_ascii_lowercase();
            if lower.ends_with("vbaprojectsignature.bin") {
                continue;
            }
            if lower == target_norm {
                dst_zip.start_file(&name, opts)?;
                dst_zip.write_all(new_vba_bytes)?;
                wrote_vba = true;
                continue;
            }
            let mut data = Vec::new();
            entry.read_to_end(&mut data)?;
            dst_zip.start_file(&name, opts)?;
            dst_zip.write_all(&data)?;
        }
        if !wrote_vba {
            dst_zip.start_file(&inspection.vba_entry_path, opts)?;
            dst_zip.write_all(new_vba_bytes)?;
        }
        dst_zip.finish()?;
    }

    if package_path.exists() {
        let _ = std::fs::remove_file(package_path);
    }
    std::fs::rename(&tmp_path, package_path)?;
    Ok(())
}

fn patch_content_types(xml: &str, host: HostApp, is_addin: bool, vba_entry: &str) -> String {
    let target_ct = skeleton::default_main_content_type(host, is_addin);
    let mut out = xml
        .replace(
            "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
            target_ct,
        )
        .replace(
            "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml",
            target_ct,
        )
        .replace(
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
            target_ct,
        );
    let vba_part = format!("/{}", vba_entry.trim_start_matches('/'));
    if !out.contains(&vba_part) {
        out = out.replace(
            "</Types>",
            &format!(
                "  <Override PartName=\"{}\" ContentType=\"application/vnd.ms-office.vbaProject\"/>\n</Types>",
                vba_part
            ),
        );
    }
    if !out.contains("Extension=\"png\"") {
        out = out.replace(
            "</Types>",
            "  <Default Extension=\"png\" ContentType=\"image/png\"/>\n</Types>",
        );
    }
    out
}

fn ensure_custom_ui_root_rel(xml: &str) -> String {
    if xml.contains("customUI/customUI14.xml") {
        return xml.to_string();
    }
    xml.replace(
        "</Relationships>",
        "  <Relationship Id=\"rIdShibaUI14\" Type=\"http://schemas.microsoft.com/office/2007/relationships/ui/extensibility\" Target=\"customUI/customUI14.xml\"/>\n</Relationships>",
    )
}
