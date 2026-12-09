use crate::model::{FormControl, UserFormLayout};
use crate::widgets::{migrate_activex_in_form, FLAT_BTN_TAG_PREFIX};
use serde::{Deserialize, Serialize};
use serde_json::json;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ModernizeOptions {
    /// Target runtime theme mode: "auto" (follows PowerPoint light/dark), "light", or "dark".
    #[serde(default = "default_auto_theme")]
    pub theme: String,
    /// Convert legacy Windows ActiveX controls (Slider/ListView/ProgressBar) into pure MSForms Shiba widgets.
    #[serde(default = "default_true")]
    pub migrate_activex: bool,
    /// Convert legacy 3D CommandButtons into semantic flat ShibaFlatButtons (primary / secondary / danger).
    #[serde(default = "default_true")]
    pub convert_buttons: bool,
    /// Restyle legacy Win95/Win10 grays & #0078D7 surfaces/frames into modern flat card surfaces.
    #[serde(default = "default_true")]
    pub restyle_surfaces: bool,
    /// Upgrade legacy fonts (宋体/SimSun/MS Sans Serif/Tahoma/Arial) to Microsoft YaHei UI.
    #[serde(default = "default_true")]
    pub upgrade_typography: bool,
}

fn default_auto_theme() -> String {
    "auto".to_string()
}

fn default_true() -> bool {
    true
}

impl Default for ModernizeOptions {
    fn default() -> Self {
        Self {
            theme: "auto".into(),
            migrate_activex: true,
            convert_buttons: true,
            restyle_surfaces: true,
            upgrade_typography: true,
        }
    }
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ModernizeReport {
    pub forms_modernized: usize,
    pub activex_migrated: usize,
    pub buttons_converted: usize,
    pub controls_flattened: usize,
    pub containers_restyled: usize,
    pub legacy_colors_upgraded: usize,
    pub fonts_upgraded: usize,
    pub theme_mode: String,
    pub form_names: Vec<String>,
}

impl ModernizeReport {
    pub fn merge(&mut self, other: ModernizeReport) {
        self.forms_modernized += other.forms_modernized;
        self.activex_migrated += other.activex_migrated;
        self.buttons_converted += other.buttons_converted;
        self.controls_flattened += other.controls_flattened;
        self.containers_restyled += other.containers_restyled;
        self.legacy_colors_upgraded += other.legacy_colors_upgraded;
        self.fonts_upgraded += other.fonts_upgraded;
        if self.theme_mode.is_empty() {
            self.theme_mode = other.theme_mode;
        }
        self.form_names.extend(other.form_names);
    }
}

#[derive(Clone, Copy)]
struct Palette {
    is_dark: bool,
    bg: &'static str,
    card: &'static str,
    bar: &'static str,
    dark_bar: &'static str,
    fg: &'static str,
    muted: &'static str,
    border: &'static str,
    input_border: &'static str,
    primary: &'static str,
    danger_bg: &'static str,
    danger_fg: &'static str,
    danger_border: &'static str,
}

const LIGHT_PALETTE: Palette = Palette {
    is_dark: false,
    bg: "#FAFAFA",
    card: "#FFFFFF",
    bar: "#F4F4F5",
    dark_bar: "#1E1E24",
    fg: "#27272A",
    muted: "#71717A",
    border: "#E4E4E7",
    input_border: "#D4D4D8",
    primary: "#E39123",
    danger_bg: "#FEF2F2",
    danger_fg: "#DC2626",
    danger_border: "#FECACA",
};

const DARK_PALETTE: Palette = Palette {
    is_dark: true,
    bg: "#1C1C1F",
    card: "#26262A",
    bar: "#2E2E34",
    dark_bar: "#18181B",
    fg: "#F4F4F6",
    muted: "#A1A1AA",
    border: "#3F3F46",
    input_border: "#4B4B54",
    primary: "#E39123",
    danger_bg: "#3B181A",
    danger_fg: "#F87171",
    danger_border: "#7F2929",
};

/// Automatically upgrades a legacy UserForm layout (Win95/Win10 3D controls, ActiveX widgets,
/// `#F0F0F0` / `#0078D7` colors, SimSun/Tahoma fonts) into a clean modern flat UI layout
/// while preserving exact positions, dimensions, control names, and VBA event compatibility!
pub fn modernize_form_layout(layout: &mut UserFormLayout, opts: &ModernizeOptions) -> ModernizeReport {
    let mode = match opts.theme.to_ascii_lowercase().as_str() {
        "dark" => "dark",
        "light" => "light",
        _ => "auto",
    };
    // Note: "auto" writes the crisp modern Light base into `.form.json` so that `mod_ShibaUI`
    // (`SHIBA_THEME_MODE = "auto"`) dynamically renders Light on Light PowerPoint and Dark on Dark PowerPoint!
    let pal = if mode == "dark" {
        DARK_PALETTE
    } else {
        LIGHT_PALETTE
    };

    let mut report = ModernizeReport {
        forms_modernized: 1,
        theme_mode: mode.to_string(),
        form_names: vec![layout.name.clone()],
        ..Default::default()
    };

    // 1. Migrate legacy Windows ActiveX controls first so subsequent styling polishes them too.
    if opts.migrate_activex {
        report.activex_migrated = migrate_activex_in_form(layout);
    }

    // 2. Modernize root UserForm surface & typography.
    if opts.restyle_surfaces {
        if layout.back_color.is_empty()
            || is_legacy_gray(&layout.back_color)
            || is_legacy_win_blue(&layout.back_color)
            || is_pure_white(&layout.back_color)
            || (pal.is_dark && !is_dark_surface(&layout.back_color))
            || (!pal.is_dark && is_dark_surface(&layout.back_color))
        {
            if !layout.back_color.eq_ignore_ascii_case(pal.bg) {
                layout.back_color = pal.bg.into();
                report.legacy_colors_upgraded += 1;
            }
        }
        if layout.fore_color.is_empty()
            || is_pure_black(&layout.fore_color)
            || is_legacy_gray(&layout.fore_color)
            || (pal.is_dark && is_dark_surface(&layout.fore_color))
            || (!pal.is_dark && is_near_white(&layout.fore_color))
        {
            if !layout.fore_color.eq_ignore_ascii_case(pal.fg) {
                layout.fore_color = pal.fg.into();
            }
        }
    }

    if opts.upgrade_typography {
        if is_legacy_font(&layout.font_name) {
            layout.font_name = "Microsoft YaHei UI".into();
            report.fonts_upgraded += 1;
        }
        if layout.font_size <= 0.0 || layout.font_size < 8.5 {
            layout.font_size = 9.0;
        }
    }

    // 3. Recursively modernize all controls inside the form.
    visit_controls(&mut layout.controls, pal, opts, false, &mut report);

    report
}

fn visit_controls(
    controls: &mut [FormControl],
    pal: Palette,
    opts: &ModernizeOptions,
    on_dark_surface: bool,
    report: &mut ModernizeReport,
) {
    for c in controls.iter_mut() {
        modernize_control(c, pal, opts, on_dark_surface, report);
    }
}

fn modernize_control(
    c: &mut FormControl,
    pal: Palette,
    opts: &ModernizeOptions,
    on_dark_surface: bool,
    report: &mut ModernizeReport,
) {
    let lower_name = c.name.to_ascii_lowercase();
    if lower_name.starts_with("__sb") {
        return;
    }

    if opts.upgrade_typography {
        if is_legacy_font(&c.font_name) {
            c.font_name = "Microsoft YaHei UI".into();
            report.fonts_upgraded += 1;
        }
        if c.font_size > 0.0 && c.font_size < 8.5 && !matches!(c.control_type.as_str(), "SpinButton" | "ScrollBar") {
            c.font_size = 9.0;
        }
    }

    match c.control_type.as_str() {
        "CommandButton" => {
            let role = classify_button_role(&c.name, &c.caption, &c.back_color);
            c.special_effect = 0;
            if opts.convert_buttons {
                c.control_type = "ShibaFlatButton".into();
                c.back_style = 1;
                c.border_style = 1;
                c.text_align = "center".into();
                c.tag = format!("{}{}", FLAT_BTN_TAG_PREFIX, role);
                c.widget_props.insert("role".into(), json!(role));
                apply_button_role_colors(c, role, pal);
                report.buttons_converted += 1;
            } else {
                c.back_style = 1;
                c.border_style = 1;
                apply_button_role_colors(c, role, pal);
                report.controls_flattened += 1;
            }
        }

        "ShibaFlatButton" => {
            let role = c
                .widget_props
                .get("role")
                .and_then(|v| v.as_str())
                .map(|s| s.to_string())
                .unwrap_or_else(|| classify_button_role(&c.name, &c.caption, &c.back_color).to_string());
            c.special_effect = 0;
            c.back_style = 1;
            c.border_style = 1;
            c.text_align = "center".into();
            if !c.tag.starts_with(FLAT_BTN_TAG_PREFIX) {
                c.tag = format!("{}{}", FLAT_BTN_TAG_PREFIX, role);
            }
            c.widget_props.insert("role".into(), json!(role));
            if opts.restyle_surfaces {
                apply_button_role_colors(c, &role, pal);
            }
            report.controls_flattened += 1;
        }

        "Frame" => {
            c.special_effect = 0;
            let mut child_dark = on_dark_surface || pal.is_dark;
            if opts.restyle_surfaces {
                if c.caption.trim().is_empty() && (is_pure_black(&c.back_color) || is_dark_surface(&c.back_color)) {
                    // Preserve intentional dark top navbar / sidebar, softening pure #000000 into sleek dark slate
                    if is_pure_black(&c.back_color) {
                        c.back_color = pal.dark_bar.into();
                        report.legacy_colors_upgraded += 1;
                    }
                    c.border_style = 0;
                    c.fore_color = "#FFFFFF".into();
                    child_dark = true;
                } else if is_legacy_win_blue(&c.back_color) {
                    c.back_color = pal.bar.into();
                    c.border_style = 1;
                    c.border_color = pal.border.into();
                    c.fore_color = pal.fg.into();
                    report.legacy_colors_upgraded += 1;
                    child_dark = pal.is_dark;
                } else if c.caption.trim().is_empty() {
                    // Captionless container -> clean modern flat card surface with 1px hairline border
                    c.back_color = pal.card.into();
                    c.border_style = 1;
                    c.border_color = pal.border.into();
                    c.fore_color = pal.fg.into();
                    child_dark = pal.is_dark;
                } else {
                    // Captioned group box -> clean flat card with subtle muted section title
                    c.back_color = pal.card.into();
                    c.border_style = 1;
                    c.border_color = pal.border.into();
                    c.fore_color = pal.muted.into();
                    child_dark = pal.is_dark;
                }
                report.containers_restyled += 1;
            }
            visit_controls(&mut c.children, pal, opts, child_dark, report);
        }

        "MultiPage" => {
            c.special_effect = 0;
            if opts.restyle_surfaces {
                c.back_color = pal.bg.into();
                c.fore_color = pal.fg.into();
                c.border_color = pal.border.into();
            }
            report.controls_flattened += 1;
            visit_controls(&mut c.children, pal, opts, pal.is_dark, report);
        }

        "Page" => {
            c.special_effect = 0;
            if opts.restyle_surfaces {
                c.back_color = pal.bg.into();
                c.fore_color = pal.fg.into();
            }
            visit_controls(&mut c.children, pal, opts, pal.is_dark, report);
        }

        "TabStrip" => {
            c.special_effect = 0;
            if opts.restyle_surfaces {
                c.back_color = pal.bar.into();
                c.fore_color = pal.fg.into();
                c.border_color = pal.border.into();
            }
            report.controls_flattened += 1;
        }

        "TextBox" | "ComboBox" | "ListBox" => {
            c.special_effect = 0;
            c.border_style = 1;
            if opts.restyle_surfaces {
                c.back_color = pal.card.into();
                c.fore_color = pal.fg.into();
                c.border_color = if c.control_type == "ListBox" {
                    pal.border.into()
                } else {
                    pal.input_border.into()
                };
            }
            report.controls_flattened += 1;
        }

        "CheckBox" | "OptionButton" => {
            c.special_effect = 0;
            c.back_style = 0;
            if opts.restyle_surfaces {
                c.fore_color = if on_dark_surface {
                    "#FFFFFF".into()
                } else {
                    pal.fg.into()
                };
            }
            report.controls_flattened += 1;
        }

        "ToggleButton" | "SpinButton" | "ScrollBar" => {
            c.special_effect = 0;
            c.border_style = 1;
            if opts.restyle_surfaces {
                c.back_color = pal.card.into();
                c.fore_color = pal.fg.into();
                c.border_color = pal.input_border.into();
            }
            report.controls_flattened += 1;
        }

        "Image" => {
            c.special_effect = 0;
            if opts.restyle_surfaces {
                c.border_color = pal.border.into();
                if c.back_style == 1
                    && (c.back_color.is_empty()
                        || is_legacy_gray(&c.back_color)
                        || is_pure_white(&c.back_color))
                {
                    c.back_color = pal.card.into();
                }
            }
            report.controls_flattened += 1;
        }

        "Label" => {
            c.special_effect = 0;
            if c.tag.starts_with(FLAT_BTN_TAG_PREFIX) {
                let role = c.tag[FLAT_BTN_TAG_PREFIX.len()..].trim().to_ascii_lowercase();
                let role = if role.is_empty() { "secondary" } else { role.as_str() };
                if opts.restyle_surfaces {
                    apply_button_role_colors(c, role, pal);
                }
                report.controls_flattened += 1;
                return;
            }
            if is_decorative_badge_or_swatch(&lower_name) {
                return;
            }
            if opts.restyle_surfaces {
                // Empty opaque legacy blue/gray separator or banner bar
                if c.caption.trim().is_empty() && c.back_style == 1 {
                    if is_legacy_win_blue(&c.back_color) || is_legacy_gray(&c.back_color) {
                        c.back_color = pal.bar.into();
                        c.border_style = 1;
                        c.border_color = pal.border.into();
                        report.legacy_colors_upgraded += 1;
                    } else if is_pure_white(&c.back_color) && pal.is_dark {
                        c.back_color = pal.card.into();
                    }
                    return;
                }

                // Make gray-boxed labels transparent so they blend onto modern cards cleanly
                if c.back_style == 1 && (c.back_color.is_empty() || is_legacy_gray(&c.back_color)) {
                    c.back_style = 0;
                    report.legacy_colors_upgraded += 1;
                } else if c.back_style == 1 && is_pure_white(&c.back_color) && pal.is_dark {
                    c.back_color = pal.card.into();
                }

                // Upgrade harsh pure black / legacy Win blue foreground text
                if is_legacy_win_blue(&c.fore_color) {
                    c.fore_color = pal.primary.into();
                    report.legacy_colors_upgraded += 1;
                } else if is_red_accent(&c.fore_color) {
                    c.fore_color = pal.danger_fg.into();
                } else if c.fore_color.is_empty()
                    || is_pure_black(&c.fore_color)
                    || (on_dark_surface && is_dark_surface(&c.fore_color))
                    || (!on_dark_surface && !pal.is_dark && is_near_white(&c.fore_color))
                {
                    c.fore_color = if on_dark_surface {
                        "#FFFFFF".into()
                    } else {
                        pal.fg.into()
                    };
                }
            }
        }

        "ShibaSlider" | "ShibaListView" | "ShibaProgressBar" | "ShibaSwitch" => {
            c.special_effect = 0;
            if opts.restyle_surfaces {
                c.back_color = if c.control_type == "ShibaListView" {
                    pal.card.into()
                } else {
                    pal.bg.into()
                };
                c.fore_color = pal.fg.into();
                c.border_color = pal.border.into();
            }
            report.controls_flattened += 1;
        }

        _ => {
            c.special_effect = 0;
        }
    }
}

fn apply_button_role_colors(c: &mut FormControl, role: &str, pal: Palette) {
    match role {
        "primary" => {
            c.back_color = pal.primary.into();
            c.fore_color = "#FFFFFF".into();
            c.border_color = pal.primary.into();
            c.font_bold = true;
        }
        "danger" => {
            c.back_color = pal.danger_bg.into();
            c.fore_color = pal.danger_fg.into();
            c.border_color = pal.danger_border.into();
        }
        _ => {
            c.back_color = pal.card.into();
            c.fore_color = pal.fg.into();
            c.border_color = pal.input_border.into();
        }
    }
}

/// Classifies a button's semantic role (`primary`, `danger`, `secondary`) matching `mod_ShibaUI.bas`.
pub fn classify_button_role(name: &str, caption: &str, back_color: &str) -> &'static str {
    let n = name.to_ascii_lowercase();
    let cap = caption.trim().to_ascii_lowercase();

    // 1. Danger / destructive actions
    if cap.contains("删除")
        || cap.contains("清空")
        || cap.contains("移除")
        || cap.contains("清除")
        || cap.contains("重置")
        || cap.contains("销毁")
        || cap.contains("delete")
        || cap.contains("remove")
        || cap.contains("clear")
        || cap.contains("reset")
        || n.contains("delete")
        || n.contains("del")
        || n.contains("clear")
        || n.contains("remove")
        || n.contains("danger")
        || is_red_accent(back_color)
    {
        return "danger";
    }

    // 2. Primary CTA actions
    if cap.contains("确定")
        || cap.contains("确认")
        || cap.contains("应用")
        || cap.contains("执行")
        || cap.contains("开始")
        || cap.contains("生成")
        || cap.contains("导出")
        || cap.contains("保存")
        || cap.contains("运行")
        || cap.contains("插入")
        || cap.contains("创建")
        || cap.contains("提交")
        || cap.contains("一键")
        || cap == "ok"
        || cap.contains("apply")
        || cap.contains("run")
        || cap.contains("export")
        || cap.contains("save")
        || cap.contains("submit")
        || cap.contains("confirm")
        || n.contains("ok")
        || n.contains("apply")
        || n.contains("confirm")
        || n.contains("run")
        || n.contains("submit")
        || n.contains("primary")
        || is_legacy_win_blue(back_color)
        || is_brand_orange(back_color)
    {
        return "primary";
    }

    "secondary"
}

fn is_decorative_badge_or_swatch(lower_name: &str) -> bool {
    lower_name.contains("uithemecolor")
        || lower_name.contains("fonttest")
        || lower_name.starts_with("label_slide")
        || lower_name.starts_with("lblbadge")
        || lower_name.starts_with("lbllogo")
        || lower_name.starts_with("lblpill")
        || lower_name.starts_with("lblchip")
        || lower_name.starts_with("lblswatch")
        || lower_name.starts_with("lblaccent")
}

fn is_legacy_font(name: &str) -> bool {
    let t = name.trim();
    if t.is_empty() {
        return true;
    }
    let low = t.to_ascii_lowercase();
    matches!(
        low.as_str(),
        "宋体"
            | "新宋体"
            | "simsun"
            | "nsimsun"
            | "黑体"
            | "simhei"
            | "ms sans serif"
            | "microsoft sans serif"
            | "tahoma"
            | "arial"
            | "verdana"
            | "times new roman"
            | "calibri"
            | "system"
            | "segoe ui"
            | "微软雅黑"
    )
}

fn parse_hex_rgb(hex: &str) -> Option<(u8, u8, u8)> {
    let s = hex.trim().trim_start_matches('#');
    if s.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&s[0..2], 16).ok()?;
    let g = u8::from_str_radix(&s[2..4], 16).ok()?;
    let b = u8::from_str_radix(&s[4..6], 16).ok()?;
    Some((r, g, b))
}

fn is_pure_white(hex: &str) -> bool {
    matches!(parse_hex_rgb(hex), Some((r, g, b)) if r >= 252 && g >= 252 && b >= 252)
}

fn is_near_white(hex: &str) -> bool {
    matches!(parse_hex_rgb(hex), Some((r, g, b)) if r >= 235 && g >= 235 && b >= 235)
}

fn is_pure_black(hex: &str) -> bool {
    matches!(parse_hex_rgb(hex), Some((r, g, b)) if r <= 12 && g <= 12 && b <= 12)
}

fn is_dark_surface(hex: &str) -> bool {
    let Some((r, g, b)) = parse_hex_rgb(hex) else {
        return false;
    };
    let lum = 0.299 * (r as f64) + 0.587 * (g as f64) + 0.114 * (b as f64);
    lum < 72.0
}

fn is_legacy_gray(hex: &str) -> bool {
    let Some((r, g, b)) = parse_hex_rgb(hex) else {
        return false;
    };
    // Exact classic Windows UI grays (#F0F0F0, #D4D0C8, #ECE9D8, #C0C0C0, #E0E0E0, #D9D9D9)
    let exact = matches!(
        (r, g, b),
        (240, 240, 240)
            | (212, 208, 200)
            | (236, 233, 216)
            | (192, 192, 192)
            | (224, 224, 224)
            | (217, 217, 217)
            | (128, 128, 128)
            | (245, 245, 245)
            | (238, 238, 238)
    );
    if exact {
        return true;
    }
    let max_c = r.max(g).max(b);
    let min_c = r.min(g).min(b);
    // Mid-to-light neutral gray (not pure white)
    (max_c - min_c) <= 12 && r >= 185 && r <= 244
}

fn is_legacy_win_blue(hex: &str) -> bool {
    let Some((r, g, b)) = parse_hex_rgb(hex) else {
        return false;
    };
    b >= 165 && r <= 75 && g <= 155 && (b as i16 - r as i16) >= 100
}

fn is_brand_orange(hex: &str) -> bool {
    let Some((r, g, b)) = parse_hex_rgb(hex) else {
        return false;
    };
    r >= 200 && g >= 110 && g <= 180 && b <= 80
}

fn is_red_accent(hex: &str) -> bool {
    let Some((r, g, b)) = parse_hex_rgb(hex) else {
        return false;
    };
    r >= 180 && g <= 80 && b <= 80
}
