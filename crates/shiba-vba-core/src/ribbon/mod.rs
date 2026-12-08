use crate::error::{Result, ShibaError};
use regex::Regex;
use std::collections::BTreeMap;
use std::path::Path;

/// Cross-platform Ribbon SVG -> PNG compiler using pure Rust `resvg` + `tiny-skia`.
/// Completely replaces Windows-only WPF icon scripts, running identically on macOS, Windows, and Linux CI!
pub fn render_ribbon_icons_from_svg(
    svg_path: &Path,
    icon_map_path: Option<&Path>,
    theme: &str,
    line_color_override: Option<&str>,
    accent_color_override: Option<&str>,
) -> Result<BTreeMap<String, Vec<u8>>> {
    let svg_raw = std::fs::read_to_string(svg_path)?;

    let line_color = line_color_override.unwrap_or(match theme {
        "light" => "#787878",
        "dark" => "#DDDDDD",
        _ => "#8E8E8E", // neutral: works across both light & dark Office themes
    });
    let accent_color = accent_color_override.unwrap_or("#E39123");

    // Extract individual `<g id="...">...</g>` icon definitions from the ShibaPPT SVG sprite sheet
    let icons_by_id = extract_svg_icon_groups(&svg_raw);

    // Optional mapping: ribbonControlId -> svgIconId
    let mapping: BTreeMap<String, String> = if let Some(mp) = icon_map_path {
        if mp.exists() {
            let txt = std::fs::read_to_string(mp)?;
            serde_json::from_str(&txt).unwrap_or_default()
        } else {
            BTreeMap::new()
        }
    } else {
        BTreeMap::new()
    };

    let mut rendered_cache: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut out: BTreeMap<String, Vec<u8>> = BTreeMap::new();

    if !mapping.is_empty() {
        for (ctrl_id, icon_id) in &mapping {
            let png = if let Some(cached) = rendered_cache.get(icon_id) {
                cached.clone()
            } else if let Some(group_svg) = icons_by_id.get(icon_id) {
                let bytes = rasterize_single_icon(group_svg, line_color, accent_color, 64)?;
                rendered_cache.insert(icon_id.clone(), bytes.clone());
                bytes
            } else {
                continue;
            };
            out.insert(format!("{}.png", ctrl_id), png);
        }
    } else {
        for (icon_id, group_svg) in &icons_by_id {
            let bytes = rasterize_single_icon(group_svg, line_color, accent_color, 64)?;
            out.insert(format!("{}.png", icon_id), bytes);
        }
    }

    Ok(out)
}

fn extract_svg_icon_groups(svg: &str) -> BTreeMap<String, String> {
    let mut map = BTreeMap::new();
    // Balanced <g> scanner: cleanly supports nested <g> transforms inside an icon group!
    let open_re = Regex::new(r#"<g\b([^>]*)>"#).unwrap();
    let id_re = Regex::new(r#"\bid\s*=\s*"([^"]+)""#).unwrap();
    let tag_re = Regex::new(r#"(?s)</?g\b[^>]*>"#).unwrap();

    let mut search_pos = 0usize;
    while let Some(m) = open_re.find_at(svg, search_pos) {
        let tag_str = m.as_str();
        let after_open = m.end();
        search_pos = after_open;

        // Skip self-closing <g .../>
        if tag_str.ends_with("/>") {
            continue;
        }
        let Some(id_cap) = id_re.captures(tag_str) else {
            continue;
        };
        let id = id_cap.get(1).map(|x| x.as_str()).unwrap_or("");
        if id.is_empty() || matches!(id, "guides" | "labels" | "icons" | "grid") {
            continue;
        }

        // Walk forward tracking nested <g> depth until matching </g>
        let mut depth = 1i32;
        let mut inner_end = None;
        for tm in tag_re.find_iter(&svg[after_open..]) {
            let s = tm.as_str();
            if s.starts_with("</g") {
                depth -= 1;
                if depth == 0 {
                    inner_end = Some(after_open + tm.start());
                    search_pos = after_open + tm.end();
                    break;
                }
            } else if !s.ends_with("/>") {
                depth += 1;
            }
        }

        if let Some(end_idx) = inner_end {
            let inner = &svg[after_open..end_idx];
            if !inner.trim().is_empty() {
                map.insert(id.to_string(), inner.to_string());
            }
        }
    }
    map
}

fn rasterize_single_icon(
    inner_group: &str,
    line_color: &str,
    accent_color: &str,
    size_px: u32,
) -> Result<Vec<u8>> {
    let themed = inner_group
        .replace("#DDDDDD", line_color)
        .replace("#dddddd", line_color)
        .replace("#E39123", accent_color)
        .replace("#e39123", accent_color);

    let doc = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 128 128" width="{0}" height="{0}"><g fill="none" stroke-width="6.5" stroke-linecap="round" stroke-linejoin="round">{1}</g></svg>"#,
        size_px, themed
    );

    let opts = resvg::usvg::Options::default();
    let tree = resvg::usvg::Tree::from_str(&doc, &opts)
        .map_err(|e| ShibaError::Build(format!("SVG parse error: {}", e)))?;

    let mut pixmap = tiny_skia::Pixmap::new(size_px, size_px)
        .ok_or_else(|| ShibaError::Build("Failed to allocate PNG pixmap".into()))?;
    let sx = size_px as f32 / tree.size().width().max(1.0);
    let sy = size_px as f32 / tree.size().height().max(1.0);
    resvg::render(&tree, tiny_skia::Transform::from_scale(sx, sy), &mut pixmap.as_mut());

    pixmap
        .encode_png()
        .map_err(|e| ShibaError::Build(format!("PNG encode error: {}", e)))
}

/// Extracts all Ribbon control `id="..."` attributes from a `customUI14.xml` file.
pub fn extract_ribbon_control_ids(xml: &str) -> Vec<String> {
    let re = Regex::new(r#"\bid\s*=\s*"([^"]+)""#).unwrap();
    let mut ids = Vec::new();
    for cap in re.captures_iter(xml) {
        if let Some(m) = cap.get(1) {
            let s = m.as_str().to_string();
            if !ids.contains(&s) {
                ids.push(s);
            }
        }
    }
    ids
}
