use serde::{Deserialize, Serialize};
use std::cmp::Ordering;
use std::io::{Read, Write};
use std::path::PathBuf;
use std::time::Duration;
use tauri::{AppHandle, Emitter};

pub const DEFAULT_GITHUB_RELEASES_API: &str =
    "https://api.github.com/repos/Wonvy/ShibaVbaStudio/releases/latest";
pub const DEFAULT_GITHUB_RELEASES_PAGE: &str =
    "https://github.com/Wonvy/ShibaVbaStudio/releases";

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UpdateCheckResult {
    pub current_version: String,
    pub latest_version: String,
    pub has_update: bool,
    pub is_skipped: bool,
    pub should_prompt: bool,
    pub release_name: String,
    pub release_notes: String,
    pub published_at: String,
    pub html_url: String,
    pub download_url: Option<String>,
    pub asset_name: Option<String>,
    pub asset_size: Option<u64>,
    pub no_releases_yet: bool,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DownloadProgressEvent {
    pub downloaded: u64,
    pub total: Option<u64>,
    pub percent: u8,
}

#[derive(Debug, Deserialize)]
struct GithubRelease {
    tag_name: Option<String>,
    name: Option<String>,
    body: Option<String>,
    published_at: Option<String>,
    html_url: Option<String>,
    #[serde(default)]
    assets: Vec<GithubAsset>,
}

#[derive(Debug, Deserialize, Clone)]
struct GithubAsset {
    name: String,
    browser_download_url: String,
    #[serde(default)]
    size: u64,
}

#[derive(Debug, Deserialize)]
struct GenericManifest {
    version: String,
    #[serde(default)]
    name: Option<String>,
    #[serde(default)]
    notes: Option<String>,
    #[serde(default)]
    pub_date: Option<String>,
    #[serde(default)]
    html_url: Option<String>,
    #[serde(default)]
    url: Option<String>,
    #[serde(default)]
    platforms: std::collections::BTreeMap<String, GenericPlatformAsset>,
}

#[derive(Debug, Deserialize)]
struct GenericPlatformAsset {
    url: String,
    #[serde(default)]
    size: Option<u64>,
}

pub fn current_app_version() -> String {
    env!("CARGO_PKG_VERSION").to_string()
}

/// Parses a semantic version string such as `"v1.2.3"`, `"0.2.0-beta.1"` into `(major, minor, patch, pre)`.
pub fn parse_semver(raw: &str) -> (u64, u64, u64, String) {
    let trimmed = raw.trim().trim_start_matches(|c| c == 'v' || c == 'V');
    let (core, pre) = match trimmed.split_once('-') {
        Some((c, p)) => (c, p.to_string()),
        None => (trimmed, String::new()),
    };
    let mut parts = core.split('.');
    let major = parts.next().and_then(|s| s.parse::<u64>().ok()).unwrap_or(0);
    let minor = parts.next().and_then(|s| s.parse::<u64>().ok()).unwrap_or(0);
    let patch = parts.next().and_then(|s| s.parse::<u64>().ok()).unwrap_or(0);
    (major, minor, patch, pre)
}

/// Compares two semantic version strings (`a` vs `b`). Stable releases outrank pre-releases of the same core version.
pub fn compare_semver(a: &str, b: &str) -> Ordering {
    let (ma, mia, pa, prea) = parse_semver(a);
    let (mb, mib, pb, preb) = parse_semver(b);
    match (ma, mia, pa).cmp(&(mb, mib, pb)) {
        Ordering::Equal => match (prea.is_empty(), preb.is_empty()) {
            (true, true) => Ordering::Equal,
            (true, false) => Ordering::Greater,
            (false, true) => Ordering::Less,
            (false, false) => prea.cmp(&preb),
        },
        ord => ord,
    }
}

pub fn normalize_version_str(raw: &str) -> String {
    raw.trim().trim_start_matches(|c| c == 'v' || c == 'V').to_string()
}

fn select_platform_asset(assets: &[GithubAsset], os: &str, arch: &str) -> Option<GithubAsset> {
    let candidates: Vec<&GithubAsset> = assets.iter().collect();
    if candidates.is_empty() {
        return None;
    }
    let find_first = |pred: &dyn Fn(&str) -> bool| -> Option<GithubAsset> {
        candidates
            .iter()
            .find(|a| pred(&a.name.to_ascii_lowercase()))
            .map(|a| (*a).clone())
    };

    match os {
        "windows" => find_first(&|n| n.ends_with("-setup.exe") || n.ends_with(".exe"))
            .or_else(|| find_first(&|n| n.ends_with(".msi")))
            .or_else(|| find_first(&|n| n.contains("win") && n.ends_with(".zip"))),
        "macos" => {
            let is_arm = arch == "aarch64";
            find_first(&|n| {
                n.ends_with(".dmg")
                    && ((is_arm && (n.contains("aarch64") || n.contains("arm64") || n.contains("universal")))
                        || (!is_arm && (n.contains("x64") || n.contains("x86_64") || n.contains("universal"))))
            })
            .or_else(|| find_first(&|n| n.ends_with(".dmg")))
            .or_else(|| find_first(&|n| n.ends_with(".app.tar.gz")))
        }
        _ => find_first(&|n| n.ends_with(".appimage"))
            .or_else(|| find_first(&|n| n.ends_with(".deb")))
            .or_else(|| find_first(&|n| n.ends_with(".tar.gz"))),
    }
}

pub fn parse_release_payload(
    raw_json: &str,
    current_ver: &str,
    skipped_version: Option<&str>,
    force: bool,
    os: &str,
    arch: &str,
) -> Result<UpdateCheckResult, String> {
    let val: serde_json::Value =
        serde_json::from_str(raw_json).map_err(|e| format!("更新响应解析失败: {}", e))?;

    // Format 1: GitHub Releases API JSON (`tag_name` field present)
    if val.get("tag_name").is_some() {
        let gh: GithubRelease =
            serde_json::from_value(val).map_err(|e| format!("GitHub Release JSON 解析失败: {}", e))?;
        let latest = normalize_version_str(gh.tag_name.as_deref().unwrap_or(current_ver));
        let has_update = compare_semver(&latest, current_ver) == Ordering::Greater;
        let is_skipped = skipped_version
            .map(|s| !s.trim().is_empty() && compare_semver(s, &latest) == Ordering::Equal)
            .unwrap_or(false);
        let should_prompt = has_update && (force || !is_skipped);
        let picked = select_platform_asset(&gh.assets, os, arch);

        return Ok(UpdateCheckResult {
            current_version: normalize_version_str(current_ver),
            latest_version: latest.clone(),
            has_update,
            is_skipped,
            should_prompt,
            release_name: gh
                .name
                .filter(|s| !s.trim().is_empty())
                .unwrap_or_else(|| format!("ShibaVBA Studio v{}", latest)),
            release_notes: gh.body.unwrap_or_default(),
            published_at: gh.published_at.unwrap_or_default(),
            html_url: gh
                .html_url
                .unwrap_or_else(|| DEFAULT_GITHUB_RELEASES_PAGE.to_string()),
            download_url: picked.as_ref().map(|a| a.browser_download_url.clone()),
            asset_name: picked.as_ref().map(|a| a.name.clone()),
            asset_size: picked.as_ref().map(|a| a.size),
            no_releases_yet: false,
        });
    }

    // Format 2: Generic / Tauri-style `latest.json` manifest (`version` field present)
    if val.get("version").is_some() {
        let mf: GenericManifest =
            serde_json::from_value(val).map_err(|e| format!("更新清单 JSON 解析失败: {}", e))?;
        let latest = normalize_version_str(&mf.version);
        let has_update = compare_semver(&latest, current_ver) == Ordering::Greater;
        let is_skipped = skipped_version
            .map(|s| !s.trim().is_empty() && compare_semver(s, &latest) == Ordering::Equal)
            .unwrap_or(false);
        let should_prompt = has_update && (force || !is_skipped);

        let plat_key = format!("{}-{}", if os == "macos" { "darwin" } else { os }, arch);
        let plat_asset = mf
            .platforms
            .get(&plat_key)
            .or_else(|| mf.platforms.get(os));
        let dl_url = plat_asset
            .map(|p| p.url.clone())
            .or(mf.url);
        let asset_name = dl_url.as_ref().and_then(|u| {
            u.split('/').last().map(|s| s.split('?').next().unwrap_or(s).to_string())
        });
        let asset_size = plat_asset.and_then(|p| p.size);

        return Ok(UpdateCheckResult {
            current_version: normalize_version_str(current_ver),
            latest_version: latest.clone(),
            has_update,
            is_skipped,
            should_prompt,
            release_name: mf
                .name
                .filter(|s| !s.trim().is_empty())
                .unwrap_or_else(|| format!("ShibaVBA Studio v{}", latest)),
            release_notes: mf.notes.unwrap_or_default(),
            published_at: mf.pub_date.unwrap_or_default(),
            html_url: mf
                .html_url
                .unwrap_or_else(|| DEFAULT_GITHUB_RELEASES_PAGE.to_string()),
            download_url: dl_url,
            asset_name,
            asset_size,
            no_releases_yet: false,
        });
    }

    Err("无法识别的更新元数据格式".to_string())
}

pub fn check_for_updates(
    feed_url: Option<&str>,
    skipped_version: Option<&str>,
    force: bool,
) -> Result<UpdateCheckResult, String> {
    let cur = current_app_version();
    let url = feed_url
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .unwrap_or(DEFAULT_GITHUB_RELEASES_API);

    let agent = ureq::AgentBuilder::new()
        .timeout_connect(Duration::from_secs(8))
        .timeout_read(Duration::from_secs(12))
        .build();

    let resp = agent
        .get(url)
        .set("User-Agent", &format!("ShibaVBA-Studio/{}", cur))
        .set("Accept", "application/vnd.github+json, application/json")
        .call();

    match resp {
        Ok(r) => {
            let body = r
                .into_string()
                .map_err(|e| format!("读取更新信息失败: {}", e))?;
            parse_release_payload(
                &body,
                &cur,
                skipped_version,
                force,
                std::env::consts::OS,
                std::env::consts::ARCH,
            )
        }
        Err(ureq::Error::Status(404, _)) => Ok(UpdateCheckResult {
            current_version: cur.clone(),
            latest_version: cur,
            has_update: false,
            is_skipped: false,
            should_prompt: false,
            release_name: String::new(),
            release_notes: String::new(),
            published_at: String::new(),
            html_url: DEFAULT_GITHUB_RELEASES_PAGE.to_string(),
            download_url: None,
            asset_name: None,
            asset_size: None,
            no_releases_yet: true,
        }),
        Err(e) => Err(format!("检查更新失败: {}", e)),
    }
}

pub fn download_and_install_update(
    app: &AppHandle,
    download_url: &str,
    asset_name: Option<&str>,
) -> Result<String, String> {
    let cur = current_app_version();
    let agent = ureq::AgentBuilder::new()
        .timeout_connect(Duration::from_secs(15))
        .timeout_read(Duration::from_secs(120))
        .build();

    let resp = agent
        .get(download_url)
        .set("User-Agent", &format!("ShibaVBA-Studio/{}", cur))
        .call()
        .map_err(|e| format!("下载更新包失败: {}", e))?;

    let total: Option<u64> = resp
        .header("Content-Length")
        .and_then(|s| s.parse::<u64>().ok());

    let raw_name = asset_name
        .filter(|s| !s.trim().is_empty())
        .map(|s| s.to_string())
        .or_else(|| {
            download_url
                .split('/')
                .last()
                .map(|s| s.split('?').next().unwrap_or("ShibaVBAStudio-update.exe").to_string())
        })
        .unwrap_or_else(|| "ShibaVBAStudio-update.exe".to_string());

    let safe_name: String = raw_name
        .chars()
        .map(|c| {
            if c.is_ascii_alphanumeric() || matches!(c, '.' | '-' | '_' | ' ') {
                c
            } else {
                '_'
            }
        })
        .collect();

    let update_dir: PathBuf = std::env::temp_dir().join("ShibaVBAStudio_Updates");
    std::fs::create_dir_all(&update_dir).map_err(|e| format!("创建临时更新目录失败: {}", e))?;
    let dest_path = update_dir.join(&safe_name);

    let mut reader = resp.into_reader();
    let mut file = std::fs::File::create(&dest_path)
        .map_err(|e| format!("写入更新包失败: {}", e))?;

    let mut buf = [0u8; 32 * 1024];
    let mut downloaded: u64 = 0;
    let mut last_percent: u8 = 255;

    loop {
        let n = reader
            .read(&mut buf)
            .map_err(|e| format!("读取更新数据流失败: {}", e))?;
        if n == 0 {
            break;
        }
        file.write_all(&buf[..n])
            .map_err(|e| format!("保存更新数据失败: {}", e))?;
        downloaded += n as u64;

        let pct = match total {
            Some(t) if t > 0 => ((downloaded.saturating_mul(100)) / t).min(100) as u8,
            _ => 0,
        };
        if pct != last_percent || total.is_none() {
            last_percent = pct;
            let _ = app.emit(
                "update-download-progress",
                DownloadProgressEvent {
                    downloaded,
                    total,
                    percent: pct,
                },
            );
        }
    }
    file.flush().map_err(|e| format!("刷新更新文件失败: {}", e))?;
    drop(file);

    if downloaded == 0 {
        return Err("下载的更新包为空文件".to_string());
    }

    let _ = app.emit(
        "update-download-progress",
        DownloadProgressEvent {
            downloaded,
            total: Some(downloaded),
            percent: 100,
        },
    );

    launch_installer(&dest_path)?;
    Ok(dest_path.to_string_lossy().to_string())
}

fn launch_installer(path: &std::path::Path) -> Result<(), String> {
    #[cfg(target_os = "windows")]
    {
        std::process::Command::new("cmd")
            .args(["/C", "start", "", &path.to_string_lossy()])
            .spawn()
            .map_err(|e| format!("启动安装程序失败: {}", e))?;
        Ok(())
    }
    #[cfg(target_os = "macos")]
    {
        std::process::Command::new("open")
            .arg(path)
            .spawn()
            .map_err(|e| format!("打开安装包失败: {}", e))?;
        Ok(())
    }
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    {
        std::process::Command::new("xdg-open")
            .arg(path)
            .spawn()
            .map_err(|e| format!("打开安装包失败: {}", e))?;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn semver_ordering_works() {
        assert_eq!(compare_semver("v0.2.0", "0.1.0"), Ordering::Greater);
        assert_eq!(compare_semver("1.0.0", "1.0.0-beta.1"), Ordering::Greater);
        assert_eq!(compare_semver("0.1.0", "v0.1.0"), Ordering::Equal);
        assert_eq!(compare_semver("0.1.9", "0.1.10"), Ordering::Less);
    }

    #[test]
    fn parses_github_release_and_respects_skip_version() {
        let sample = r###"{
            "tag_name": "v0.2.0",
            "name": "ShibaVBA Studio v0.2.0",
            "body": "## 更新内容\n- 新增自动更新\n- 支持多语言包导入",
            "published_at": "2026-12-10T01:00:00Z",
            "html_url": "https://github.com/Wonvy/ShibaVbaStudio/releases/tag/v0.2.0",
            "assets": [
                { "name": "ShibaVBA_Studio_0.2.0_x64_en-US.msi", "browser_download_url": "https://example.com/app.msi", "size": 9000000 },
                { "name": "ShibaVBA_Studio_0.2.0_x64-setup.exe", "browser_download_url": "https://example.com/setup.exe", "size": 7500000 },
                { "name": "ShibaVBA_Studio_0.2.0_aarch64.dmg", "browser_download_url": "https://example.com/mac.dmg", "size": 8200000 }
            ]
        }"###;

        let res = parse_release_payload(sample, "0.1.0", None, false, "windows", "x86_64").unwrap();
        assert!(res.has_update);
        assert!(res.should_prompt);
        assert!(!res.is_skipped);
        assert_eq!(res.latest_version, "0.2.0");
        assert_eq!(res.download_url.as_deref(), Some("https://example.com/setup.exe"));

        // When user skipped 0.2.0, auto-check should NOT prompt, while forced manual check SHOULD prompt
        let skipped = parse_release_payload(sample, "0.1.0", Some("0.2.0"), false, "windows", "x86_64").unwrap();
        assert!(skipped.has_update);
        assert!(skipped.is_skipped);
        assert!(!skipped.should_prompt);

        let forced = parse_release_payload(sample, "0.1.0", Some("0.2.0"), true, "macos", "aarch64").unwrap();
        assert!(forced.should_prompt);
        assert_eq!(forced.download_url.as_deref(), Some("https://example.com/mac.dmg"));
    }

    #[test]
    fn parses_tauri_style_latest_json() {
        let sample = r#"{
            "version": "0.3.0",
            "notes": "Hotfix release",
            "pub_date": "2026-12-12T00:00:00Z",
            "platforms": {
                "windows-x86_64": { "url": "https://example.com/ShibaVBA-0.3.0-setup.exe", "size": 6543210 }
            }
        }"#;
        let res = parse_release_payload(sample, "0.2.0", None, false, "windows", "x86_64").unwrap();
        assert!(res.has_update);
        assert_eq!(res.asset_name.as_deref(), Some("ShibaVBA-0.3.0-setup.exe"));
        assert_eq!(res.asset_size, Some(6543210));
    }
}
