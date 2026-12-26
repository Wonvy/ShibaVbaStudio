import type {
  BuildReport,
  ComponentKind,
  DiagnosticItem,
  DownloadProgressEvent,
  HostApp,
  LanguagePackFile,
  ModernizeOptions,
  ModernizePreviewResult,
  ModernizeReport,
  PlatformInfo,
  RunResult,
  UnpackReport,
  UpdateCheckResult,
  UserFormLayout,
  WorkspaceState,
} from '../types/ide'

import tplFrmStudioJsonRaw from '../../crates/shiba-vba-core/templates/official_showcase/src/forms/frm_ShibaStudio/frm_ShibaStudio.form.json?raw'
import tplFrmStudioVba from '../../crates/shiba-vba-core/templates/official_showcase/src/forms/frm_ShibaStudio/frm_ShibaStudio.vba?raw'
import tplModMain from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/mod_Main.bas?raw'
import tplLibPptShape from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibPptShape.bas?raw'
import tplLibPptText from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibPptText.bas?raw'
import tplLibColor from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibColor.bas?raw'
import tplLibString from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibString.bas?raw'
import tplLibArray from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibArray.bas?raw'
import tplLibFileIO from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibFileIO.bas?raw'
import tplLibJson from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibJson.bas?raw'
import tplLibHttp from '../../crates/shiba-vba-core/templates/official_showcase/src/modules/lib/mod_LibHttp.bas?raw'
import tplClsTimer from '../../crates/shiba-vba-core/templates/official_showcase/src/classes/cls_ShibaTimer.cls?raw'
import tplCustomUiXml from '../../crates/shiba-vba-core/templates/official_showcase/ribbon/customUI14.xml?raw'

declare global {
  interface Window {
    __TAURI_INTERNALS__?: unknown
  }
}

export function isTauriEnv(): boolean {
  return typeof window !== 'undefined' && Boolean(window.__TAURI_INTERNALS__)
}

async function tauriInvoke<T>(cmd: string, args?: Record<string, unknown>): Promise<T> {
  const { invoke } = await import('@tauri-apps/api/core')
  return invoke<T>(cmd, args)
}

export async function pickFolder(title = '选择文件夹'): Promise<string | null> {
  if (!isTauriEnv()) return null
  const { open } = await import('@tauri-apps/plugin-dialog')
  const res = await open({ directory: true, multiple: false, title })
  return typeof res === 'string' ? res : null
}

export async function pickPackageFile(): Promise<string | null> {
  if (!isTauriEnv()) return null
  const { open } = await import('@tauri-apps/plugin-dialog')
  const res = await open({
    directory: false,
    multiple: false,
    title: '选择 Office 宏文件 (.pptm / .ppam / .xlsm / .docm)',
    filters: [
      {
        name: 'Office 宏文件',
        extensions: ['pptm', 'ppam', 'xlsm', 'xlam', 'docm'],
      },
    ],
  })
  return typeof res === 'string' ? res : null
}

export async function getPlatformInfo(): Promise<PlatformInfo> {
  if (!isTauriEnv()) {
    return {
      os: navigator.platform.toLowerCase().includes('mac') ? 'macos' : 'windows',
      arch: 'web-preview',
      canRunNativeOffice: false,
      runnerDescription: '浏览器演示模式（使用 Tauri 桌面版启用完整编译与实机预览）',
    }
  }
  return tauriInvoke<PlatformInfo>('get_platform_info')
}

export async function loadWorkspace(dir: string): Promise<WorkspaceState> {
  if (!isTauriEnv()) return createDemoWorkspace()
  return tauriInvoke<WorkspaceState>('load_workspace', { dir })
}

export async function initNewWorkspace(
  dir: string,
  name: string,
  host: HostApp
): Promise<WorkspaceState> {
  if (!isTauriEnv()) return createDemoWorkspace()
  return tauriInvoke<WorkspaceState>('init_new_workspace', { dir, name, host })
}

export async function openOrInitOfficialShowcase(): Promise<WorkspaceState> {
  if (!isTauriEnv()) return createDemoWorkspace()
  return tauriInvoke<WorkspaceState>('open_or_init_official_showcase')
}

export async function unpackPackageToWorkspace(
  packagePath: string,
  outputDir: string,
  autoMigrateActivex: boolean,
  extractRibbonImages: boolean
): Promise<UnpackReport> {
  return tauriInvoke<UnpackReport>('unpack_package', {
    packagePath,
    outputDir,
    autoMigrateActivex,
    extractRibbonImages,
  })
}

export async function saveWorkspaceCode(
  workspaceDir: string,
  relativePath: string,
  code: string
): Promise<DiagnosticItem[]> {
  if (!isTauriEnv()) return []
  return tauriInvoke<DiagnosticItem[]>('save_workspace_code', {
    workspaceDir,
    relativePath,
    code,
  })
}

export async function saveWorkspaceFormLayout(
  workspaceDir: string,
  formName: string,
  layout: UserFormLayout
): Promise<void> {
  if (!isTauriEnv()) return
  return tauriInvoke<void>('save_workspace_form_layout', {
    workspaceDir,
    formName,
    layout,
  })
}

export async function saveCustomUiXml(workspaceDir: string, xml: string): Promise<void> {
  if (!isTauriEnv()) return
  return tauriInvoke<void>('save_custom_ui_xml', { workspaceDir, xml })
}

export async function createWorkspaceComponent(
  workspaceDir: string,
  name: string,
  kind: ComponentKind,
  subfolder?: string
): Promise<string> {
  if (!isTauriEnv()) return `src/${kind}/${name}`
  return tauriInvoke<string>('create_workspace_component', {
    workspaceDir,
    name,
    kind,
    subfolder: subfolder || null,
  })
}

export async function buildWorkspace(
  workspaceDir: string,
  target?: string
): Promise<BuildReport> {
  if (!isTauriEnv()) {
    return {
      success: true,
      durationMs: 142,
      outputs: [`${workspaceDir}/dist/ShibaDemo_dev.pptm`, `${workspaceDir}/dist/ShibaDemo_WinMac.ppam`],
      moduleCount: 2,
      classCount: 5,
      formCount: 1,
      injectedRuntimeComponents: ['mod_ShibaCompat', 'mod_ShibaUI', 'cls_ShibaFormHost', 'cls_ShibaSlider', 'cls_ShibaSwitch'],
      renderedIcons: 12,
      warnings: [],
    }
  }
  return tauriInvoke<BuildReport>('build_workspace', {
    workspaceDir,
    target: target || null,
  })
}

export async function migrateAllActiveX(workspaceDir: string): Promise<number> {
  if (!isTauriEnv()) return 1
  return tauriInvoke<number>('migrate_all_activex', { workspaceDir })
}

export async function autofixAllMacCompat(workspaceDir: string): Promise<number> {
  if (!isTauriEnv()) return 2
  return tauriInvoke<number>('autofix_all_mac_compat', { workspaceDir })
}

export async function modernizeFormLayoutPreview(
  layout: UserFormLayout,
  options: ModernizeOptions
): Promise<ModernizePreviewResult> {
  if (!isTauriEnv()) {
    const next = JSON.parse(JSON.stringify(layout)) as UserFormLayout
    const isDark = options.theme === 'dark'
    next.backColor = isDark ? '#1C1C1F' : '#FAFAFA'
    next.foreColor = isDark ? '#F4F4F6' : '#27272A'
    next.fontName = 'Microsoft YaHei UI'
    return {
      layout: next,
      report: {
        formsModernized: 1,
        activexMigrated: 0,
        buttonsConverted: 0,
        controlsFlattened: next.controls.length,
        containersRestyled: 0,
        legacyColorsUpgraded: 1,
        fontsUpgraded: 1,
        themeMode: options.theme,
        formNames: [layout.name],
      },
    }
  }
  return tauriInvoke<ModernizePreviewResult>('modernize_form_layout_preview', { layout, options })
}

export async function modernizeWorkspaceForms(
  workspaceDir: string,
  formName: string | null,
  options: ModernizeOptions
): Promise<ModernizeReport> {
  if (!isTauriEnv()) {
    return {
      formsModernized: 1,
      activexMigrated: 0,
      buttonsConverted: 0,
      controlsFlattened: 0,
      containersRestyled: 0,
      legacyColorsUpgraded: 0,
      fontsUpgraded: 0,
      themeMode: options.theme,
      formNames: formName ? [formName] : [],
    }
  }
  return tauriInvoke<ModernizeReport>('modernize_workspace_forms', {
    workspaceDir,
    formName,
    options,
  })
}

export async function setWorkspaceRuntimeTheme(
  workspaceDir: string,
  theme: 'auto' | 'light' | 'dark'
): Promise<string> {
  if (!isTauriEnv()) return theme
  return tauriInvoke<string>('set_workspace_runtime_theme', { workspaceDir, theme })
}

export async function lintCodeSnippet(
  component: string,
  filePath: string,
  code: string,
  host: HostApp
): Promise<DiagnosticItem[]> {
  if (!isTauriEnv()) return []
  return tauriInvoke<DiagnosticItem[]>('lint_code_snippet', { component, filePath, code, host })
}

export async function runInNativeOffice(
  workspaceDir: string,
  entryKind: 'sub' | 'form' | 'snippet',
  targetName: string,
  subName?: string,
  codeSnippet?: string
): Promise<RunResult> {
  if (!isTauriEnv()) {
    const label =
      entryKind === 'snippet'
        ? `${targetName} (选中代码片段)`
        : entryKind === 'form'
        ? `${targetName}.Show`
        : `${targetName}.${subName || ''}`
    return {
      success: true,
      platform: 'web-demo',
      durationMs: 280,
      message: `演示模式：已编译并通过跨平台桥接模拟启动 ${label}`,
      stdout: '[ShibaRunner] Ready for Windows COM & macOS customUI onLoad bridge.',
    }
  }
  return tauriInvoke<RunResult>('run_in_native_office', {
    workspaceDir,
    entryKind,
    targetName,
    subName: subName || null,
    codeSnippet: codeSnippet || null,
  })
}

export async function syncFromPackage(
  packagePath: string,
  workspaceDir: string
): Promise<string[]> {
  return tauriInvoke<string[]>('sync_from_package', { packagePath, workspaceDir })
}

export async function revealInFileManager(path: string): Promise<void> {
  if (!isTauriEnv()) return
  return tauriInvoke<void>('reveal_in_file_manager', { path })
}

export async function getAppVersion(): Promise<string> {
  if (!isTauriEnv()) return '0.1.0'
  return tauriInvoke<string>('get_app_version')
}

export async function checkForUpdates(
  feedUrl?: string | null,
  skippedVersion?: string | null,
  force = false
): Promise<UpdateCheckResult> {
  if (!isTauriEnv()) {
    return {
      currentVersion: '0.1.0',
      latestVersion: '0.1.0',
      hasUpdate: false,
      isSkipped: false,
      shouldPrompt: false,
      releaseName: '',
      releaseNotes: '',
      publishedAt: '',
      htmlUrl: 'https://github.com/Wonvy/ShibaVbaStudio/releases',
      downloadUrl: null,
      assetName: null,
      assetSize: null,
      noReleasesYet: true,
    }
  }
  return tauriInvoke<UpdateCheckResult>('check_for_updates', {
    feedUrl: feedUrl || null,
    skippedVersion: skippedVersion || null,
    force,
  })
}

export async function downloadAndInstallUpdate(
  downloadUrl: string,
  assetName?: string | null
): Promise<string> {
  if (!isTauriEnv()) {
    window.open(downloadUrl, '_blank')
    return downloadUrl
  }
  return tauriInvoke<string>('download_and_install_update', {
    downloadUrl,
    assetName: assetName || null,
  })
}

export async function listenUpdateDownloadProgress(
  cb: (ev: DownloadProgressEvent) => void
): Promise<() => void> {
  if (!isTauriEnv()) return () => {}
  const { listen } = await import('@tauri-apps/api/event')
  return listen<DownloadProgressEvent>('update-download-progress', (event) => {
    cb(event.payload)
  })
}

export async function openExternalUrl(url: string): Promise<void> {
  if (!isTauriEnv()) {
    window.open(url, '_blank')
    return
  }
  return tauriInvoke<void>('open_external_url', { url })
}

export async function listLanguagePacks(): Promise<LanguagePackFile[]> {
  if (!isTauriEnv()) return []
  return tauriInvoke<LanguagePackFile[]>('list_language_packs')
}

export async function pickJsonFile(title = '选择语言包 JSON 文件'): Promise<string | null> {
  if (!isTauriEnv()) return null
  const { open } = await import('@tauri-apps/plugin-dialog')
  const res = await open({
    directory: false,
    multiple: false,
    title,
    filters: [{ name: 'JSON Language Pack', extensions: ['json'] }],
  })
  return typeof res === 'string' ? res : null
}

export async function saveJsonFileDialog(
  defaultFileName: string,
  title = '导出语言包模板'
): Promise<string | null> {
  if (!isTauriEnv()) return null
  const { save } = await import('@tauri-apps/plugin-dialog')
  const res = await save({
    defaultPath: defaultFileName,
    title,
    filters: [{ name: 'JSON Language Pack', extensions: ['json'] }],
  })
  return typeof res === 'string' ? res : null
}

export async function importLanguagePackFile(filePath: string): Promise<LanguagePackFile> {
  return tauriInvoke<LanguagePackFile>('import_language_pack_file', { filePath })
}

export async function saveLanguagePackRaw(
  rawJson: string,
  fallbackCode?: string | null
): Promise<LanguagePackFile> {
  return tauriInvoke<LanguagePackFile>('save_language_pack_raw', {
    rawJson,
    fallbackCode: fallbackCode || null,
  })
}

export async function deleteLanguagePack(code: string): Promise<void> {
  if (!isTauriEnv()) return
  return tauriInvoke<void>('delete_language_pack', { code })
}

export async function exportTextFile(filePath: string, content: string): Promise<void> {
  return tauriInvoke<void>('export_text_file', { filePath, content })
}

export async function windowMinimize(): Promise<void> {
  if (!isTauriEnv()) return
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  await getCurrentWindow().minimize()
}

export async function windowToggleMaximize(): Promise<boolean> {
  if (!isTauriEnv()) return false
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  const win = getCurrentWindow()
  await win.toggleMaximize()
  return win.isMaximized()
}

export async function windowClose(): Promise<void> {
  if (!isTauriEnv()) return
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  await getCurrentWindow().close()
}

/** 拦截窗口关闭；`canClose` 返回 false 时保持窗口打开 */
export async function onWindowCloseRequested(canClose: () => Promise<boolean>): Promise<void> {
  if (!isTauriEnv()) return
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  await getCurrentWindow().onCloseRequested(async (event) => {
    if (!(await canClose())) event.preventDefault()
  })
}

export async function askSaveChanges(text: string): Promise<'save' | 'discard' | 'cancel'> {
  const { message } = await import('@tauri-apps/plugin-dialog')
  const res = await message(text, { kind: 'warning', buttons: 'YesNoCancel' })
  return res === 'Yes' ? 'save' : res === 'No' ? 'discard' : 'cancel'
}

export async function confirmDialog(text: string): Promise<boolean> {
  if (!isTauriEnv()) return window.confirm(text)
  const { ask } = await import('@tauri-apps/plugin-dialog')
  return ask(text, { kind: 'warning' })
}

export async function windowIsMaximized(): Promise<boolean> {
  if (!isTauriEnv()) return false
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  return getCurrentWindow().isMaximized()
}

export async function windowStartDragging(): Promise<void> {
  if (!isTauriEnv()) return
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  await getCurrentWindow().startDragging()
}

export async function listenWindowMaximized(cb: (maximized: boolean) => void): Promise<() => void> {
  if (!isTauriEnv()) return () => {}
  const { getCurrentWindow } = await import('@tauri-apps/api/window')
  const win = getCurrentWindow()
  cb(await win.isMaximized())
  return win.onResized(async () => {
    cb(await win.isMaximized())
  })
}

/** Official ShibaVBA Studio Showcase workspace (Web-Style All-Controls Form + 9 Common Cross-Platform VBA Libraries) */
export function createDemoWorkspace(): WorkspaceState {
  const studioLayout = JSON.parse(tplFrmStudioJsonRaw) as UserFormLayout
  return {
    rootDir: 'Demo://ShibaOfficialShowcase',
    manifest: {
      schemaVersion: 1,
      name: 'ShibaOfficialShowcase',
      version: '1.0.0',
      host: 'powerpoint',
      vbaProjectName: 'VBAProject',
      targetCodePage: 936,
      references: ['stdole', 'Office', 'MSForms', 'PowerPoint'],
      shibaRuntime: {
        theme: 'auto',
        flatUI: true,
        macCompat: true,
        treeShake: true,
        convertCommandButtons: false,
      },
      ribbon: {
        xml: 'ribbon/customUI14.xml',
        smallIconStrokeCompensation: 1.35,
      },
      build: {
        outDir: 'dist',
        targets: [
          { id: 'dev', format: 'pptm', fileName: 'ShibaOfficialShowcase_dev.pptm', iconTheme: 'neutral' },
          { id: 'addin', format: 'ppam', fileName: 'ShibaOfficialShowcase_WinMac.ppam', iconTheme: 'neutral' },
        ],
      },
    },
    customUiXml: tplCustomUiXml,
    activexFindings: [],
    diagnostics: [],
    components: [
      {
        name: 'frm_ShibaStudio',
        streamName: 'frm_ShibaStudio',
        kind: 'form',
        relativePath: 'src/forms/frm_ShibaStudio/frm_ShibaStudio.vba',
        subs: [],
        code: tplFrmStudioVba,
        formLayout: studioLayout,
      },
      {
        name: 'mod_Main',
        streamName: 'mod_Main',
        kind: 'module',
        relativePath: 'src/modules/mod_Main.bas',
        subs: ['ShowShowcaseDashboard', 'QuickDemo_CreateWebCardSlide', 'QuickDemo_RunAllSelfTests'],
        code: tplModMain,
      },
      {
        name: 'mod_LibPptShape',
        streamName: 'mod_LibPptShape',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibPptShape.bas',
        subs: ['PptShape_AlignSelection', 'PptShape_DistributeSelection', 'PptShape_MatchFirstSize'],
        code: tplLibPptShape,
      },
      {
        name: 'mod_LibPptText',
        streamName: 'mod_LibPptText',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibPptText.bas',
        subs: ['PptText_SetSelectionLineSpacing'],
        code: tplLibPptText,
      },
      {
        name: 'mod_LibColor',
        streamName: 'mod_LibColor',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibColor.bas',
        subs: ['Color_RgbToHsl'],
        code: tplLibColor,
      },
      {
        name: 'mod_LibString',
        streamName: 'mod_LibString',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibString.bas',
        subs: [],
        code: tplLibString,
      },
      {
        name: 'mod_LibArray',
        streamName: 'mod_LibArray',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibArray.bas',
        subs: ['Arr_QuickSortStrings', 'Arr_QuickSortNumbers'],
        code: tplLibArray,
      },
      {
        name: 'mod_LibFileIO',
        streamName: 'mod_LibFileIO',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibFileIO.bas',
        subs: ['FileIO_EnsureDir', 'FileIO_WriteText', 'FileIO_AppendLog', 'FileIO_DeleteIfExists'],
        code: tplLibFileIO,
      },
      {
        name: 'mod_LibJson',
        streamName: 'mod_LibJson',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibJson.bas',
        subs: [],
        code: tplLibJson,
      },
      {
        name: 'mod_LibHttp',
        streamName: 'mod_LibHttp',
        kind: 'module',
        relativePath: 'src/modules/lib/mod_LibHttp.bas',
        subs: [],
        code: tplLibHttp,
      },
      {
        name: 'cls_ShibaTimer',
        streamName: 'cls_ShibaTimer',
        kind: 'class',
        relativePath: 'src/classes/cls_ShibaTimer.cls',
        subs: [],
        code: tplClsTimer,
      },
    ],
  }
}
