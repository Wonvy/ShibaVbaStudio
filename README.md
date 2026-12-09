# ShibaVBA Studio — 跨平台 VBA IDE（Windows & macOS）

参考 ShibaPPT VBA 编辑器打造的新一代**跨平台 VBA IDE 与模块化工程编译器**。彻底解决传统 VBA 开发的三大痛点：

1. **Git 版本管理难题（Source-First 模块化）**：仓库里只提交轻量 UTF-8 纯文本小文件（`.bas` / `.cls` / `.form.json` / `.vba` / `customUI14.xml` / `ribbon-icons.svg`），彻底告别体积庞大的二进制 `.pptm` / `.ppam`；支持超大模块 `*.part.bas` 拆分与编译期合并。
2. **macOS 窗体设计与 ActiveX 缺失报错**：内置纯 Rust 跨平台 **MS-OVBA + MS-OFORMS 双向二进制引擎**（零 Office COM 依赖），支持可视化拖拽创建/编辑窗体，内置纯 MSForms 自绘控件库（`ShibaSlider` / `ShibaListView` / `ShibaProgressBar` / `ShibaSwitch` / `ShibaFlatButton`）及 **ActiveX 一键重绘迁移向导**，自动移除 `MSComctlLib` 等 Windows 专用引用。
3. **Win & Mac 双端一键编译与实机预览**：Windows 经 COM 直连运行，macOS 经 `customUI onLoad` 暂存桥接自动拉起 PowerPoint 预览窗体；内置 `resvg` 跨平台渲染 Ribbon SVG 图标，Windows / macOS / Linux CI 均可一条命令打包 `.pptm` 与 `.ppam`。

---

## 快速上手

### 1. 启动跨平台桌面 IDE（Windows & macOS）

```bash
pnpm install
pnpm tauri dev
```

### 2. 打包桌面安装包

```bash
# Windows -> .msi / .exe
# macOS   -> .app / .dmg (支持 Apple Silicon & Intel)
pnpm tauri build
```

### 3. 使用跨平台 CLI 编译器（`shiba-vba`）

```bash
# 编译 CLI
cargo build --release -p shiba-vba-cli

# ① 一键把现有 .pptm/.ppam 解包为模块化 Git 工程（同时自动重绘全部 ActiveX 控件！）
shiba-vba unpack "小顽简报 2027-1.pptm" --out ./xiaowan-src --migrate-activex --extract-images

# ② 从纯文本模块化目录编译出跨平台 .pptm 与 .ppam（无需安装 Office，Win/Mac/Linux 通用）
shiba-vba build ./xiaowan-src

# ③ 扫描并自动修复 Mac 兼容性代码隐患 & ActiveX
shiba-vba doctor ./xiaowan-src --fix

# ④ 若在 PowerPoint VBE 中临时修改了代码，一键反向同步回 Git 小文件
shiba-vba sync-from dist/output_dev.pptm ./xiaowan-src

# ⑤ 从零初始化全新跨平台插件工程
shiba-vba init ./my-plugin --name MyPlugin --host powerpoint
```

---

## 模块化 Git 仓库结构

```text
my-ppt-plugin/
├── .gitignore                 # 忽略 dist/、*.pptm、*.ppam
├── shiba.project.json         # 工程清单、跨平台引用、自绘主题配置、多目标构建
├── src/
│   ├── modules/               # 标准模块 (.bas)，支持子目录与 *.part.bas 拆分合并
│   ├── classes/               # 类模块 (.cls)
│   └── forms/
│       └── frm_HSL/
│           ├── frm_HSL.form.json  # 纯文本声明式窗体布局（含 ShibaSlider 等，无 .frx）
│           ├── frm_HSL.vba        # 纯事件与业务代码（UTF-8）
│           └── assets/            # 可选图片资源
├── ribbon/
│   ├── customUI14.xml         # 功能区 XML
│   ├── ribbon-icons.svg       # 矢量图标源文件（编译期由 resvg 渲染为 PNG）
│   └── icon-map.json          # 按钮 ID -> 图标映射
└── dist/                      # 编译产物（不入 Git）
```

---

## GitHub Actions 自动构建与发布（Win / macOS / Linux）

已配置 `.github/workflows/release.yml` 与 `.github/workflows/ci.yml`，自动构建 Windows（`.exe` / `.msi`）、macOS Universal（Apple Silicon + Intel 通用 `.dmg`）、Linux（`.AppImage` / `.deb`）、各平台 `shiba-vba` CLI 压缩包与 `latest.json`（与软件内置自动更新弹窗直连）。

### 方式一：推送版本号 Tag 自动发布（推荐）

```bash
# 同步版本号到 package.json / Cargo.toml / tauri.conf.json
pnpm sync-version 0.2.0
git add package.json Cargo.toml src-tauri/tauri.conf.json
git commit -m "chore: release v0.2.0"
git tag v0.2.0
git push origin main --tags
```

### 方式二：在 GitHub Actions 页面一键手动发布

打开仓库 **Actions → Release ShibaVBA Studio → Run workflow**，可按需填写版本号、自定义 Markdown 更新说明、是否保持为草稿（Draft）或预发布（Pre-release），点击运行即可全自动打包并发布 Release。

