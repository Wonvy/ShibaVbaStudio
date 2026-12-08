import type {
  BuildReport,
  ComponentKind,
  DiagnosticItem,
  HostApp,
  PlatformInfo,
  RunResult,
  UnpackReport,
  UserFormLayout,
  WorkspaceState,
} from '../types/ide'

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

export async function lintCodeSnippet(
  component: string,
  filePath: string,
  code: string
): Promise<DiagnosticItem[]> {
  if (!isTauriEnv()) return []
  return tauriInvoke<DiagnosticItem[]>('lint_code_snippet', { component, filePath, code })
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

/** Rich demo workspace for standalone browser preview or first-run onboarding */
export function createDemoWorkspace(): WorkspaceState {
  return {
    rootDir: 'Demo://ShibaCrossPlatformAddIn',
    manifest: {
      schemaVersion: 1,
      name: 'ShibaCrossPlatformAddIn',
      version: '2027.1.0',
      host: 'powerpoint',
      vbaProjectName: 'VBAProject',
      targetCodePage: 936,
      references: ['stdole', 'Office', 'MSForms', 'PowerPoint'],
      shibaRuntime: {
        theme: 'light',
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
          { id: 'dev', format: 'pptm', fileName: 'ShibaDemo_dev.pptm', iconTheme: 'neutral' },
          { id: 'addin', format: 'ppam', fileName: 'ShibaDemo_WinMac.ppam', iconTheme: 'neutral' },
        ],
      },
    },
    customUiXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabShiba" label="小柴工具箱">
        <group id="grpLayout" label="跨平台排版">
          <button id="btnOpenHSL" label="色彩调节" size="large" imageMso="ColorPicker" onAction="ShowHslDialog"/>
          <button id="btnBatch" label="批量列表" size="large" imageMso="TableInsert" onAction="ShowBatchDialog"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>`,
    activexFindings: [
      {
        formName: 'frm_HSL',
        controlName: 'LegacySliderL',
        clsid: '{F08DF954-8592-11D1-B16A-00C0F0283628}',
        progId: 'MSComctlLib.Slider.2',
        friendlyName: 'Windows ActiveX 滑块 (Slider)',
        suggestedWidget: 'ShibaSlider',
        left: 96,
        top: 112,
        width: 248,
        height: 26,
        extractedProps: { min: -100, max: 100, value: 0 },
      },
    ],
    diagnostics: [
      {
        code: 'SHIBA004',
        severity: 'error',
        component: 'mod_Align',
        filePath: 'src/modules/mod_Align.bas',
        line: 12,
        column: 18,
        message: '`CreateObject("WScript.Shell")` 仅限 Windows，macOS 运行时将抛出 429 错误',
        suggestion: '改用 `mod_ShibaCompat` 的 `Shiba_RegRead` / `Shiba_RegWrite`',
        autoFixable: true,
      },
    ],
    components: [
      {
        name: 'mod_Align',
        streamName: 'mod_Align',
        kind: 'module',
        relativePath: 'src/modules/mod_Align.bas',
        subs: ['ShowHslDialog', 'AlignCenterHorizontal'],
        code: `Option Explicit

Public Sub ShowHslDialog()
    frm_HSL.Show vbModeless
End Sub

Public Sub AlignCenterHorizontal()
    On Error Resume Next
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub
    Dim shp As Shape
    ' 示例：演示 Mac 兼容性实时诊断
    Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
    For Each shp In ActiveWindow.Selection.ShapeRange
        shp.Left = (ActivePresentation.PageSetup.SlideWidth - shp.Width) / 2
    Next shp
End Sub
`,
      },
      {
        name: 'frm_HSL',
        streamName: 'frm_HSL',
        kind: 'form',
        relativePath: 'src/forms/frm_HSL/frm_HSL.vba',
        subs: [],
        code: `Option Explicit

Private Sub sdrHue_Scroll()
    lblHueVal.Caption = CStr(sdrHue.Value) & "°"
End Sub

Private Sub sdrSat_Scroll()
    lblSatVal.Caption = CStr(sdrSat.Value) & "%"
End Sub

Private Sub btnApply_Click()
    MsgBox "H=" & sdrHue.Value & ", S=" & sdrSat.Value, vbInformation, "ShibaVBA"
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
`,
        formLayout: {
          name: 'frm_HSL',
          caption: 'HSL 色彩调节（跨平台纯 MSForms 示例）',
          width: 420,
          height: 310,
          backColor: '#F4F4F6',
          foreColor: '#27272A',
          fontName: 'Microsoft YaHei UI',
          fontSize: 9,
          source: 'source',
          controls: [
            { name: 'lblH', type: 'Label', id: 1, left: 18, top: 22, width: 72, height: 20, caption: '色相 (H)：', backStyle: 0, visible: true, enabled: true, tabIndex: 0 },
            { name: 'sdrHue', type: 'ShibaSlider', id: 2, left: 96, top: 20, width: 248, height: 24, visible: true, enabled: true, tabIndex: 1, widgetProps: { min: -180, max: 180, value: 35, smallChange: 5, largeChange: 30 } },
            { name: 'lblHueVal', type: 'Label', id: 3, left: 352, top: 22, width: 48, height: 20, caption: '35°', textAlign: 'right', backStyle: 0, visible: true, enabled: true, tabIndex: 2 },
            { name: 'lblS', type: 'Label', id: 4, left: 18, top: 66, width: 72, height: 20, caption: '饱和度：', backStyle: 0, visible: true, enabled: true, tabIndex: 3 },
            { name: 'sdrSat', type: 'ShibaSlider', id: 5, left: 96, top: 64, width: 248, height: 24, visible: true, enabled: true, tabIndex: 4, widgetProps: { min: -100, max: 100, value: 20, smallChange: 5, largeChange: 20 } },
            { name: 'lblSatVal', type: 'Label', id: 6, left: 352, top: 66, width: 48, height: 20, caption: '20%', textAlign: 'right', backStyle: 0, visible: true, enabled: true, tabIndex: 5 },
            { name: 'lblL', type: 'Label', id: 7, left: 18, top: 112, width: 72, height: 20, caption: '亮度 (旧)：', backStyle: 0, visible: true, enabled: true, tabIndex: 6 },
            {
              name: 'LegacySliderL',
              type: 'ActiveX',
              id: 8,
              left: 96,
              top: 110,
              width: 248,
              height: 26,
              visible: true,
              enabled: true,
              tabIndex: 7,
              activexInfo: {
                clsid: '{F08DF954-8592-11D1-B16A-00C0F0283628}',
                progId: 'MSComctlLib.Slider.2',
                friendlyName: 'Windows ActiveX 滑块 (Slider)',
                suggestedWidget: 'ShibaSlider',
                extractedProps: { min: -100, max: 100, value: 0 },
              },
            },
            { name: 'swLive', type: 'ShibaSwitch', id: 9, left: 18, top: 156, width: 180, height: 22, caption: '实时预览图形色彩', visible: true, enabled: true, tabIndex: 8, widgetProps: { value: true } },
            { name: 'pbStatus', type: 'ShibaProgressBar', id: 10, left: 18, top: 194, width: 382, height: 18, visible: true, enabled: true, tabIndex: 9, widgetProps: { min: 0, max: 100, value: 68, showText: true } },
            { name: 'btnApply', type: 'ShibaFlatButton', id: 11, left: 214, top: 256, width: 90, height: 32, caption: '应用配色', textAlign: 'center', visible: true, enabled: true, tabIndex: 10, widgetProps: { role: 'primary' } },
            { name: 'btnCancel', type: 'ShibaFlatButton', id: 12, left: 312, top: 256, width: 88, height: 32, caption: '取消', textAlign: 'center', visible: true, enabled: true, tabIndex: 11, widgetProps: { role: 'secondary' } },
          ],
        },
      },
    ],
  }
}
