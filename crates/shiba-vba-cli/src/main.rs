use anyhow::Result;
use clap::{Parser, Subcommand};
use shiba_vba_core::model::HostApp;
use shiba_vba_core::{ooxml, ovba, widgets, workspace};
use std::path::PathBuf;

#[derive(Parser)]
#[command(name = "shiba-vba", version, about = "ShibaVBA Studio 跨平台模块化 VBA 编译器与工具链 (Win & Mac)")]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand)]
enum Commands {
    /// 初始化一个全新的 Git 模块化 VBA 工程
    Init {
        /// 目标目录
        dir: PathBuf,
        /// 项目名称
        #[arg(short, long, default_value = "MyShibaPlugin")]
        name: String,
        /// 宿主类型 (powerpoint | excel | word)
        #[arg(long, default_value = "powerpoint")]
        host: String,
    },
    /// 将现有 .pptm / .ppam / .xlsm 一键解包为 Git 友好的模块化 UTF-8 小文件工程
    Unpack {
        /// 源 .pptm / .ppam / .xlsm 文件路径
        package: PathBuf,
        /// 输出模块化工程目录
        #[arg(short, long)]
        out: PathBuf,
        /// 解包时自动将全部 ActiveX 控件（Slider/ListView/ProgressBar）重绘迁移为纯 MSForms 跨平台控件
        #[arg(long)]
        migrate_activex: bool,
        /// 同时提取 customUI/images/*.png
        #[arg(long)]
        extract_images: bool,
    },
    /// 将模块化源码工程编译为 .pptm / .ppam（纯二进制无 COM，Win/Mac/Linux 一致）
    Build {
        /// 工程根目录（包含 shiba.project.json）
        #[arg(default_value = ".")]
        dir: PathBuf,
        /// 仅编译指定 target id（如 dev 或 addin）
        #[arg(short, long)]
        target: Option<String>,
    },
    /// 扫描工程或 .pptm 中的 ActiveX 控件与 Mac 兼容性隐患
    Doctor {
        /// 工程目录或 .pptm/.ppam 文件
        path: PathBuf,
        /// 自动执行安全修复（仅适用于模块化工程目录）
        #[arg(long)]
        fix: bool,
    },
    /// 一键将模块化工程内全部窗体的 ActiveX 控件重绘为纯 MSForms 自绘控件
    MigrateActivex {
        /// 工程根目录
        #[arg(default_value = ".")]
        dir: PathBuf,
    },
    /// 一键将模块化工程内旧版 UserForm 自动改版为现代扁平 UI（并启用亮暗自适应主题）
    Modernize {
        /// 工程根目录
        #[arg(default_value = ".")]
        dir: PathBuf,
        /// 仅改版指定窗体名称（留空则批量改版全部窗体）
        #[arg(short, long)]
        form: Option<String>,
        /// 目标主题模式 (auto | light | dark)
        #[arg(short, long, default_value = "auto")]
        theme: String,
        /// 保留原生 CommandButton（不转为 ShibaFlatButton）
        #[arg(long)]
        keep_native_buttons: bool,
    },
    /// 将在 Office VBE 中修改过的 .pptm 代码反向同步回 Git 模块化源码
    SyncFrom {
        /// 修改过的 .pptm / .ppam 文件
        package: PathBuf,
        /// 模块化工程根目录
        #[arg(default_value = ".")]
        dir: PathBuf,
    },
    /// 检查 .pptm/.ppam 内部模块、窗体、引用和 ActiveX 清单
    Inspect {
        /// .pptm / .ppam / .xlsm 文件
        package: PathBuf,
        /// 输出 JSON
        #[arg(long)]
        json: bool,
    },
}

fn main() -> Result<()> {
    let cli = Cli::parse();
    match cli.command {
        Commands::Init { dir, name, host } => {
            let h = match host.to_ascii_lowercase().as_str() {
                "excel" => HostApp::Excel,
                "word" => HostApp::Word,
                _ => HostApp::PowerPoint,
            };
            let ws = workspace::sync::init_new_workspace(&dir, &name, h)?;
            println!(
                "已初始化模块化 VBA 工程: {} ({} 个组件)",
                ws.root_dir,
                ws.components.len()
            );
        }
        Commands::Unpack {
            package,
            out,
            migrate_activex,
            extract_images,
        } => {
            let opts = workspace::unpack::UnpackOptions {
                auto_migrate_activex: migrate_activex,
                extract_ribbon_images: extract_images,
            };
            let report = workspace::unpack::unpack_package_to_workspace(&package, &out, &opts)?;
            println!(
                "解包完成 -> {}\n  标准模块: {} | 类模块: {} | 窗体: {}\n  检出 ActiveX: {} (已自动重绘迁移: {})\n  Ribbon XML: {} | 提取图片: {}",
                report.output_dir,
                report.modules_written,
                report.classes_written,
                report.forms_written,
                report.activex_detected.len(),
                report.activex_migrated,
                if report.ribbon_extracted { "是" } else { "否" },
                report.images_extracted
            );
        }
        Commands::Build { dir, target } => {
            let report = workspace::build::build_workspace(&dir, target.as_deref())?;
            println!(
                "编译成功 ({} ms)!\n  模块: {} | 类: {} | 窗体: {} | 自动注入跨平台运行库: {:?} | Ribbon图标: {}",
                report.duration_ms,
                report.module_count,
                report.class_count,
                report.form_count,
                report.injected_runtime_components,
                report.rendered_icons
            );
            for o in &report.outputs {
                println!("  产物: {}", o);
            }
            for w in &report.warnings {
                println!("  [警告] {}", w);
            }
        }
        Commands::Doctor { path, fix } => {
            if path.is_dir() {
                if fix {
                    let ax = workspace::sync::migrate_all_activex_in_workspace(&path)?;
                    let mc = workspace::sync::autofix_all_mac_compat_in_workspace(&path)?;
                    println!("自动修复完成: 重绘 ActiveX {} 个，修复 Mac 代码兼容 {} 处。", ax, mc);
                }
                let ws = workspace::sync::load_workspace(&path)?;
                println!(
                    "工程体检 [{}]: ActiveX 控件 {} 个 | 代码诊断 {} 条",
                    ws.manifest.name,
                    ws.activex_findings.len(),
                    ws.diagnostics.len()
                );
                for f in &ws.activex_findings {
                    println!(
                        "  [ActiveX] {}.{} ({} {}) -> 建议重绘为 {:?}",
                        f.form_name, f.control_name, f.prog_id, f.clsid, f.suggested_widget
                    );
                }
                for d in ws.diagnostics.iter().take(40) {
                    println!(
                        "  [{} {}] {}:{} — {}",
                        d.severity.to_uppercase(),
                        d.code,
                        d.file_path,
                        d.line,
                        d.message
                    );
                }
            } else {
                let insp = ooxml::inspect_package(&path)?;
                let vba = insp.vba_project_bytes.as_deref().unwrap_or(&[]);
                let proj = ovba::codec::read_vba_project(vba, insp.host, insp.has_custom_ui, insp.has_digital_signature)?;
                let mut ax_count = 0usize;
                for c in &proj.components {
                    if let Some(ref l) = c.form_layout {
                        for f in widgets::scan_activex_in_form(l) {
                            ax_count += 1;
                            println!(
                                "  [ActiveX] {}.{} ({} {}) -> {:?}",
                                f.form_name, f.control_name, f.prog_id, f.clsid, f.suggested_widget
                            );
                        }
                    }
                }
                let win_refs: Vec<_> = proj.references.iter().filter(|r| r.is_windows_only).collect();
                println!(
                    "包体检完成: 共 {} 个组件, {} 个 Windows 专用引用, {} 个 ActiveX 控件",
                    proj.components.len(),
                    win_refs.len(),
                    ax_count
                );
            }
        }
        Commands::MigrateActivex { dir } => {
            let count = workspace::sync::migrate_all_activex_in_workspace(&dir)?;
            println!("已将 {} 个 ActiveX 控件重绘迁移为纯 MSForms 跨平台自绘控件。", count);
        }
        Commands::Modernize {
            dir,
            form,
            theme,
            keep_native_buttons,
        } => {
            let opts = widgets::modernize::ModernizeOptions {
                theme,
                migrate_activex: true,
                convert_buttons: !keep_native_buttons,
                restyle_surfaces: true,
                upgrade_typography: true,
            };
            let rep = workspace::sync::modernize_workspace_forms(&dir, form.as_deref(), &opts)?;
            println!(
                "现代化改版完成: {} 个窗体 (ActiveX 重绘 {}, 扁平按钮 {}, 卡片容器 {}, 扁平控件 {}, 字体升级 {}, 主题={})",
                rep.forms_modernized,
                rep.activex_migrated,
                rep.buttons_converted,
                rep.containers_restyled,
                rep.controls_flattened,
                rep.fonts_upgraded,
                rep.theme_mode
            );
        }
        Commands::SyncFrom { package, dir } => {
            let files = workspace::sync::sync_from_package(&package, &dir)?;
            println!("反向同步完成，更新了 {} 个文件:", files.len());
            for f in files {
                println!("  M {}", f);
            }
        }
        Commands::Inspect { package, json } => {
            let insp = ooxml::inspect_package(&package)?;
            let vba = insp.vba_project_bytes.as_deref().unwrap_or(&[]);
            let proj = ovba::codec::read_vba_project(vba, insp.host, insp.has_custom_ui, insp.has_digital_signature)?;
            if json {
                println!("{}", serde_json::to_string_pretty(&proj)?);
            } else {
                println!(
                    "工程: {} | 编码: {} | 加密: {} | 引用: {} | 组件: {}",
                    proj.project_name,
                    proj.encoding_name,
                    proj.is_password_protected,
                    proj.references.len(),
                    proj.components.len()
                );
                for r in &proj.references {
                    println!(
                        "  [Ref] {} ({}) win_only={} {}",
                        r.name, r.kind, r.is_windows_only, r.guid
                    );
                }
                for c in &proj.components {
                    if let Some(ref l) = c.form_layout {
                        let ax = widgets::scan_activex_in_form(l).len();
                        println!(
                            "  [Form] {} ({}x{}, {} 控件, {} ActiveX)",
                            c.name,
                            l.width,
                            l.height,
                            l.controls.len(),
                            ax
                        );
                    }
                }
            }
        }
    }
    Ok(())
}
