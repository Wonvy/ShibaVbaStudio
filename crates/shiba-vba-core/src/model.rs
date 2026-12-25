use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;

/// Supported Office macro container types.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum HostApp {
    PowerPoint,
    Excel,
    Word,
}

impl HostApp {
    pub fn default_vba_entry_path(self) -> &'static str {
        match self {
            HostApp::PowerPoint => "ppt/vbaProject.bin",
            HostApp::Excel => "xl/vbaProject.bin",
            HostApp::Word => "word/vbaProject.bin",
        }
    }

    pub fn from_extension(ext: &str) -> Self {
        match ext.to_ascii_lowercase().as_str() {
            "xlsm" | "xlam" | "xltm" => HostApp::Excel,
            "docm" | "dotm" => HostApp::Word,
            _ => HostApp::PowerPoint,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum ComponentKind {
    Module,
    Class,
    Form,
    Document,
}

impl ComponentKind {
    pub fn label_zh(self) -> &'static str {
        match self {
            ComponentKind::Module => "标准模块",
            ComponentKind::Class => "类模块",
            ComponentKind::Form => "窗体",
            ComponentKind::Document => "文档模块",
        }
    }

    pub fn file_ext(self) -> &'static str {
        match self {
            ComponentKind::Module => "bas",
            ComponentKind::Class => "cls",
            ComponentKind::Form => "vba",
            ComponentKind::Document => "cls",
        }
    }
}

/// A VBA Reference record inside VBA/dir.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct VbaReference {
    pub name: String,
    #[serde(default)]
    pub kind: String, // "registered" | "control" | "project" | "original"
    #[serde(default)]
    pub libid: String,
    #[serde(default)]
    pub guid: String,
    #[serde(default)]
    pub is_windows_only: bool,
    #[serde(skip)]
    pub raw_bytes: Vec<u8>,
}

/// Parsed VBA component (module / class / form / document).
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct VbaComponent {
    pub name: String,
    pub stream_name: String,
    pub kind: ComponentKind,
    #[serde(default)]
    pub attribute_header: String,
    pub code: String,
    #[serde(default)]
    pub subs: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub relative_path: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub form_layout: Option<UserFormLayout>,
}

/// Complete VBA project metadata + components read from vbaProject.bin or a modular workspace.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct VbaProjectModel {
    pub project_name: String,
    pub host: HostApp,
    pub code_page: u16,
    pub encoding_name: String,
    pub is_password_protected: bool,
    pub has_custom_ui: bool,
    pub has_digital_signature: bool,
    #[serde(default)]
    pub references: Vec<VbaReference>,
    pub components: Vec<VbaComponent>,
}

/// Declarative, Git-friendly UserForm layout (.form.json).
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UserFormLayout {
    pub name: String,
    pub caption: String,
    pub width: f64,
    pub height: f64,
    #[serde(default = "default_form_bg")]
    pub back_color: String,
    #[serde(default = "default_fg")]
    pub fore_color: String,
    #[serde(default = "default_font_name")]
    pub font_name: String,
    #[serde(default = "default_font_size")]
    pub font_size: f64,
    #[serde(default = "default_source")]
    pub source: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub warning: String,
    #[serde(default)]
    pub controls: Vec<FormControl>,
}

fn default_form_bg() -> String {
    "#F0F0F0".to_string()
}
fn default_fg() -> String {
    "#000000".to_string()
}
fn default_font_name() -> String {
    "Microsoft YaHei UI".to_string()
}
fn default_font_size() -> f64 {
    9.0
}
fn default_source() -> String {
    "binary".to_string()
}
fn default_true() -> bool {
    true
}
fn default_one_i32() -> i32 {
    1
}
fn default_neg_one_i32() -> i32 {
    -1
}
fn default_left() -> String {
    "left".to_string()
}

/// A single UserForm control (native MSForms, Shiba cross-platform self-drawn widget, or legacy ActiveX).
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormControl {
    pub name: String,
    /// Native: Label, CommandButton, TextBox, ComboBox, ListBox, CheckBox, OptionButton,
    ///         ToggleButton, Frame, MultiPage, Page, TabStrip, SpinButton, ScrollBar, Image
    /// Shiba cross-platform self-drawn: ShibaSlider, ShibaListView, ShibaProgressBar, ShibaSwitch, ShibaFlatButton
    /// Legacy: ActiveX (with activex_info populated)
    #[serde(rename = "type")]
    pub control_type: String,
    #[serde(default)]
    pub id: i32,
    pub left: f64,
    pub top: f64,
    pub width: f64,
    pub height: f64,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub caption: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub value: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub back_color: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub fore_color: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub border_color: String,
    #[serde(default = "default_one_i32")]
    pub back_style: i32,
    #[serde(default)]
    pub border_style: i32,
    #[serde(default)]
    pub special_effect: i32,
    #[serde(default = "default_left")]
    pub text_align: String,
    #[serde(default)]
    pub multi_line: bool,
    #[serde(default = "default_true")]
    pub word_wrap: bool,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub password_char: String,
    #[serde(default = "default_true")]
    pub enabled: bool,
    #[serde(default = "default_true")]
    pub visible: bool,
    #[serde(default)]
    pub tab_index: i32,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub tag: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub control_tip_text: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub group_name: String,
    #[serde(default = "default_neg_one_i32")]
    pub orientation: i32,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub font_name: String,
    #[serde(default)]
    pub font_size: f64,
    #[serde(default)]
    pub font_bold: bool,
    #[serde(default)]
    pub font_italic: bool,
    #[serde(default)]
    pub font_underline: bool,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub picture_data_url: String,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub picture_asset: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tab_captions: Vec<String>,
    #[serde(default)]
    pub active_tab_index: i32,
    /// Structured props for Shiba self-drawn widgets (e.g., min/max/value/smallChange/largeChange/columns/showText/role)
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub widget_props: BTreeMap<String, serde_json::Value>,
    /// Populated when a legacy Windows ActiveX control is detected in MS-OFORMS ClassTable
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub activex_info: Option<ActiveXControlInfo>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub children: Vec<FormControl>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ActiveXControlInfo {
    pub clsid: String,
    pub prog_id: String,
    pub friendly_name: String,
    /// Suggested Shiba cross-platform widget replacement, e.g. "ShibaSlider", "ShibaListView", "ShibaProgressBar"
    pub suggested_widget: Option<String>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub extracted_props: BTreeMap<String, serde_json::Value>,
}

/// Modular Git project manifest (`shiba.project.json`).
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ProjectManifest {
    #[serde(default = "default_schema_version")]
    pub schema_version: u32,
    pub name: String,
    #[serde(default = "default_version")]
    pub version: String,
    #[serde(default = "default_host")]
    pub host: HostApp,
    #[serde(default = "default_vba_proj_name")]
    pub vba_project_name: String,
    #[serde(default = "default_code_page")]
    pub target_code_page: u16,
    #[serde(default = "default_references")]
    pub references: Vec<String>,
    #[serde(default)]
    pub shiba_runtime: ShibaRuntimeConfig,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub ribbon: Option<RibbonConfig>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub host_template: Option<String>,
    #[serde(default)]
    pub build: BuildConfig,
}

fn default_schema_version() -> u32 {
    1
}
fn default_version() -> String {
    "1.0.0".to_string()
}
fn default_host() -> HostApp {
    HostApp::PowerPoint
}
fn default_vba_proj_name() -> String {
    "VBAProject".to_string()
}
fn default_code_page() -> u16 {
    936
}
fn default_references() -> Vec<String> {
    vec![
        "stdole".into(),
        "Office".into(),
        "MSForms".into(),
        "PowerPoint".into(),
    ]
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ShibaRuntimeConfig {
    #[serde(default = "default_theme")]
    pub theme: String,
    #[serde(default = "default_true")]
    pub flat_ui: bool,
    #[serde(default = "default_true")]
    pub mac_compat: bool,
    #[serde(default = "default_true")]
    pub tree_shake: bool,
    #[serde(default)]
    pub convert_command_buttons: bool,
    /// Name of a project `Sub(frm As Object)` woven into every form right before `ShibaUI_Attach`,
    /// e.g. to localize captions before the flat skins copy them.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_attach: Option<String>,
}

fn default_theme() -> String {
    "auto".to_string()
}

impl Default for ShibaRuntimeConfig {
    fn default() -> Self {
        Self {
            theme: "auto".into(),
            flat_ui: true,
            mac_compat: true,
            tree_shake: true,
            convert_command_buttons: false,
            before_attach: None,
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RibbonConfig {
    pub xml: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub icons_svg: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub icon_map: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub images_dir: Option<String>,
    #[serde(default = "default_small_comp")]
    pub small_icon_stroke_compensation: f32,
}

fn default_small_comp() -> f32 {
    1.35
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BuildConfig {
    #[serde(default = "default_out_dir")]
    pub out_dir: String,
    #[serde(default = "default_targets")]
    pub targets: Vec<BuildTarget>,
}

fn default_out_dir() -> String {
    "dist".to_string()
}

fn default_targets() -> Vec<BuildTarget> {
    vec![
        BuildTarget {
            id: "dev".into(),
            format: "pptm".into(),
            file_name: "output_dev.pptm".into(),
            icon_theme: "neutral".into(),
            line_color: None,
            accent_color: None,
        },
        BuildTarget {
            id: "addin".into(),
            format: "ppam".into(),
            file_name: "output_WinMac.ppam".into(),
            icon_theme: "neutral".into(),
            line_color: None,
            accent_color: None,
        },
    ]
}

impl Default for BuildConfig {
    fn default() -> Self {
        Self {
            out_dir: default_out_dir(),
            targets: default_targets(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BuildTarget {
    pub id: String,
    /// "pptm" | "ppam" | "xlsm" | "xlam" | "docm"
    pub format: String,
    pub file_name: String,
    /// "neutral" | "light" | "dark"
    #[serde(default = "default_icon_theme")]
    pub icon_theme: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub line_color: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub accent_color: Option<String>,
}

fn default_icon_theme() -> String {
    "neutral".to_string()
}

/// Mac compatibility / ActiveX diagnostic item.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DiagnosticItem {
    pub code: String,
    pub severity: String, // "error" | "warning" | "info"
    pub component: String,
    pub file_path: String,
    pub line: usize,
    pub column: usize,
    pub message: String,
    pub suggestion: String,
    pub auto_fixable: bool,
}

/// ActiveX finding across a project.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ActiveXFinding {
    pub form_name: String,
    pub control_name: String,
    pub clsid: String,
    pub prog_id: String,
    pub friendly_name: String,
    pub suggested_widget: Option<String>,
    pub left: f64,
    pub top: f64,
    pub width: f64,
    pub height: f64,
    pub extracted_props: BTreeMap<String, serde_json::Value>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BuildReport {
    pub success: bool,
    pub duration_ms: u128,
    pub outputs: Vec<String>,
    pub module_count: usize,
    pub class_count: usize,
    pub form_count: usize,
    pub injected_runtime_components: Vec<String>,
    pub rendered_icons: usize,
    pub warnings: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UnpackReport {
    pub output_dir: String,
    pub modules_written: usize,
    pub classes_written: usize,
    pub forms_written: usize,
    pub activex_detected: Vec<ActiveXFinding>,
    pub activex_migrated: usize,
    pub ribbon_extracted: bool,
    pub images_extracted: usize,
}
