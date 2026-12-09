use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;
use std::path::{Path, PathBuf};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanguagePackMeta {
    pub code: String,
    pub name: String,
    #[serde(default)]
    pub native_name: String,
    #[serde(default)]
    pub author: String,
    #[serde(default = "default_pack_version")]
    pub version: String,
    #[serde(default = "default_base_locale")]
    pub base_locale: String,
}

fn default_pack_version() -> String {
    "1.0.0".to_string()
}

fn default_base_locale() -> String {
    "zh-CN".to_string()
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanguagePackFile {
    pub meta: LanguagePackMeta,
    pub messages: BTreeMap<String, String>,
}

fn sanitize_code(raw: &str) -> String {
    let cleaned: String = raw
        .trim()
        .chars()
        .filter(|c| c.is_ascii_alphanumeric() || *c == '-' || *c == '_')
        .collect();
    if cleaned.is_empty() {
        "custom".to_string()
    } else {
        cleaned
    }
}

pub fn lang_packs_dir(base_data_dir: &Path) -> PathBuf {
    base_data_dir.join("lang_packs")
}

/// Validates and normalizes an imported JSON language pack.
/// Supports both full `{ meta, messages }` schema AND flat `{ "key": "value" }` dictionaries!
pub fn parse_language_pack_json(raw_json: &str, fallback_code: Option<&str>) -> Result<LanguagePackFile, String> {
    let val: serde_json::Value =
        serde_json::from_str(raw_json).map_err(|e| format!("语言包 JSON 格式无效: {}", e))?;

    if let Some(obj) = val.as_object() {
        if obj.contains_key("messages") {
            let mut pack: LanguagePackFile =
                serde_json::from_value(val).map_err(|e| format!("语言包结构无效: {}", e))?;
            pack.meta.code = sanitize_code(&pack.meta.code);
            if pack.meta.name.trim().is_empty() {
                pack.meta.name = pack.meta.code.clone();
            }
            if pack.meta.native_name.trim().is_empty() {
                pack.meta.native_name = pack.meta.name.clone();
            }
            if pack.messages.is_empty() {
                return Err("语言包 messages 字典不能为空".to_string());
            }
            return Ok(pack);
        }

        // Also gracefully accept a flat key-value JSON map so users can translate plain JSON directly!
        let mut messages = BTreeMap::new();
        for (k, v) in obj {
            if let Some(s) = v.as_str() {
                messages.insert(k.clone(), s.to_string());
            }
        }
        if messages.is_empty() {
            return Err("未在 JSON 中找到有效的翻译条目".to_string());
        }
        let code = sanitize_code(fallback_code.unwrap_or("custom"));
        return Ok(LanguagePackFile {
            meta: LanguagePackMeta {
                code: code.clone(),
                name: code.clone(),
                native_name: code,
                author: String::new(),
                version: "1.0.0".to_string(),
                base_locale: "zh-CN".to_string(),
            },
            messages,
        });
    }

    Err("语言包根节点必须是 JSON 对象".to_string())
}

pub fn list_language_packs_in_dir(dir: &Path) -> Result<Vec<LanguagePackFile>, String> {
    if !dir.exists() {
        return Ok(Vec::new());
    }
    let mut out = Vec::new();
    let entries = std::fs::read_dir(dir).map_err(|e| format!("读取语言包目录失败: {}", e))?;
    for entry in entries.flatten() {
        let p = entry.path();
        if p.extension().and_then(|s| s.to_str()) != Some("json") {
            continue;
        }
        if let Ok(raw) = std::fs::read_to_string(&p) {
            let stem = p.file_stem().and_then(|s| s.to_str());
            if let Ok(pack) = parse_language_pack_json(&raw, stem) {
                out.push(pack);
            }
        }
    }
    out.sort_by(|a, b| a.meta.code.cmp(&b.meta.code));
    Ok(out)
}

pub fn save_language_pack_in_dir(
    dir: &Path,
    raw_json: &str,
    fallback_code: Option<&str>,
) -> Result<LanguagePackFile, String> {
    let pack = parse_language_pack_json(raw_json, fallback_code)?;
    std::fs::create_dir_all(dir).map_err(|e| format!("创建语言包目录失败: {}", e))?;
    let dest = dir.join(format!("{}.json", sanitize_code(&pack.meta.code)));
    let serialized =
        serde_json::to_string_pretty(&pack).map_err(|e| format!("序列化语言包失败: {}", e))? + "\n";
    std::fs::write(&dest, serialized).map_err(|e| format!("保存语言包失败: {}", e))?;
    Ok(pack)
}

pub fn delete_language_pack_in_dir(dir: &Path, code: &str) -> Result<(), String> {
    let target = dir.join(format!("{}.json", sanitize_code(code)));
    if target.exists() {
        std::fs::remove_file(&target).map_err(|e| format!("删除语言包失败: {}", e))?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn roundtrip_import_list_delete_language_pack() {
        let tmp = std::env::temp_dir().join(format!("shiba_lang_test_{}", uuid::Uuid::new_v4()));
        let dir = lang_packs_dir(&tmp);

        let full_json = r#"{
            "meta": {
                "code": "ja-JP",
                "name": "Japanese",
                "nativeName": "日本語",
                "author": "Wonvy",
                "version": "1.0.0",
                "baseLocale": "en-US"
            },
            "messages": {
                "topbar.save": "保存",
                "topbar.build": "ビルド"
            }
        }"#;

        let saved = save_language_pack_in_dir(&dir, full_json, None).unwrap();
        assert_eq!(saved.meta.code, "ja-JP");
        assert_eq!(saved.meta.native_name, "日本語");
        assert_eq!(saved.messages.get("topbar.build").map(String::as_str), Some("ビルド"));

        // Flat JSON import fallback
        let flat_json = r#"{ "topbar.save": "Guardar", "topbar.build": "Compilar" }"#;
        let saved2 = save_language_pack_in_dir(&dir, flat_json, Some("es-ES")).unwrap();
        assert_eq!(saved2.meta.code, "es-ES");

        let list = list_language_packs_in_dir(&dir).unwrap();
        assert_eq!(list.len(), 2);

        delete_language_pack_in_dir(&dir, "ja-JP").unwrap();
        let list2 = list_language_packs_in_dir(&dir).unwrap();
        assert_eq!(list2.len(), 1);
        assert_eq!(list2[0].meta.code, "es-ES");

        let _ = std::fs::remove_dir_all(&tmp);
    }
}
