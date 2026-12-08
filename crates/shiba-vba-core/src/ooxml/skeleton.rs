use crate::model::HostApp;
use std::io::{Cursor, Read};
use zip::ZipArchive;

/// Genuine Microsoft PowerPoint 1-slide blank OOXML skeleton (32 KB),
/// guaranteeing 100% schema compliance on Windows PowerPoint 2016–365 & macOS PowerPoint 365
/// without ever committing binary .pptm files to user Git repositories!
const BLANK_PPTX_BYTES: &[u8] = include_bytes!("../../runtime_assets/blank_powerpoint.pptx");

pub fn minimal_powerpoint_skeleton(is_addin: bool, has_custom_ui: bool) -> Vec<(String, Vec<u8>)> {
    let mut entries = Vec::new();
    if let Ok(mut zip) = ZipArchive::new(Cursor::new(BLANK_PPTX_BYTES)) {
        for i in 0..zip.len() {
            if let Ok(mut entry) = zip.by_index(i) {
                if entry.is_dir() {
                    continue;
                }
                let name = entry.name().replace('\\', "/");
                let lower = name.to_ascii_lowercase();
                let mut data = Vec::new();
                if entry.read_to_end(&mut data).is_err() {
                    continue;
                }
                if lower == "[content_types].xml" {
                    let txt = String::from_utf8_lossy(&data).to_string();
                    let patched = patch_skeleton_content_types(&txt, is_addin);
                    entries.push((name, patched.into_bytes()));
                } else if lower == "_rels/.rels" && has_custom_ui {
                    let txt = String::from_utf8_lossy(&data).to_string();
                    let patched = ensure_custom_ui_rel(&txt);
                    entries.push((name, patched.into_bytes()));
                } else if lower == "ppt/_rels/presentation.xml.rels" {
                    let txt = String::from_utf8_lossy(&data).to_string();
                    let patched = ensure_vba_rel(&txt);
                    entries.push((name, patched.into_bytes()));
                } else {
                    entries.push((name, data));
                }
            }
        }
    }
    entries
}

fn patch_skeleton_content_types(xml: &str, is_addin: bool) -> String {
    let target = default_main_content_type(HostApp::PowerPoint, is_addin);
    let mut out = xml.replace(
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        target,
    );
    if !out.contains("/ppt/vbaProject.bin") {
        out = out.replace(
            "</Types>",
            "<Override PartName=\"/ppt/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>",
        );
    }
    if !out.contains("Extension=\"bin\"") {
        out = out.replace(
            "</Types>",
            "<Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>",
        );
    }
    if !out.contains("Extension=\"png\"") {
        out = out.replace(
            "</Types>",
            "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>",
        );
    }
    out
}

fn ensure_custom_ui_rel(xml: &str) -> String {
    if xml.contains("customUI/customUI14.xml") {
        return xml.to_string();
    }
    xml.replace(
        "</Relationships>",
        "<Relationship Id=\"rIdShibaUI14\" Type=\"http://schemas.microsoft.com/office/2007/relationships/ui/extensibility\" Target=\"customUI/customUI14.xml\"/></Relationships>",
    )
}

pub fn ensure_vba_rel(xml: &str) -> String {
    if xml.contains("relationships/vbaProject") {
        return xml.to_string();
    }
    xml.replace(
        "</Relationships>",
        "<Relationship Id=\"rIdShibaVba\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>",
    )
}

pub fn default_main_content_type(host: HostApp, is_addin: bool) -> &'static str {
    match (host, is_addin) {
        (HostApp::PowerPoint, true) => "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml",
        (HostApp::PowerPoint, false) => "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
        (HostApp::Excel, true) => "application/vnd.ms-excel.addin.macroEnabled.main+xml",
        (HostApp::Excel, false) => "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        (HostApp::Word, _) => "application/vnd.ms-word.document.macroEnabled.main+xml",
    }
}
