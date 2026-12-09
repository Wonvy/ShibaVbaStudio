export type HostApp = 'powerpoint' | 'excel' | 'word'
export type ComponentKind = 'module' | 'class' | 'form' | 'document'

export interface VbaReference {
  name: string
  kind: string
  libid: string
  guid: string
  isWindowsOnly: boolean
}

export interface ActiveXControlInfo {
  clsid: string
  progId: string
  friendlyName: string
  suggestedWidget?: string | null
  extractedProps?: Record<string, unknown>
}

export interface FormControl {
  name: string
  type: string
  id: number
  left: number
  top: number
  width: number
  height: number
  caption?: string
  value?: string
  backColor?: string
  foreColor?: string
  borderColor?: string
  backStyle?: number
  borderStyle?: number
  specialEffect?: number
  textAlign?: string
  multiLine?: boolean
  wordWrap?: boolean
  passwordChar?: string
  enabled?: boolean
  visible?: boolean
  tabIndex?: number
  tag?: string
  controlTipText?: string
  groupName?: string
  orientation?: number
  fontName?: string
  fontSize?: number
  fontBold?: boolean
  fontItalic?: boolean
  fontUnderline?: boolean
  pictureDataUrl?: string
  pictureAsset?: string
  tabCaptions?: string[]
  activeTabIndex?: number
  widgetProps?: Record<string, unknown>
  activexInfo?: ActiveXControlInfo | null
  children?: FormControl[]
}

export interface UserFormLayout {
  name: string
  caption: string
  width: number
  height: number
  backColor: string
  foreColor: string
  fontName: string
  fontSize: number
  source: string
  warning?: string
  controls: FormControl[]
}

export interface VbaComponent {
  name: string
  streamName: string
  kind: ComponentKind
  attributeHeader?: string
  code: string
  subs: string[]
  relativePath?: string | null
  formLayout?: UserFormLayout | null
}

export interface BuildTarget {
  id: string
  format: string
  fileName: string
  iconTheme: string
  lineColor?: string | null
  accentColor?: string | null
}

export interface ShibaRuntimeConfig {
  theme: string
  flatUI: boolean
  macCompat: boolean
  treeShake: boolean
  convertCommandButtons: boolean
}

export interface RibbonConfig {
  xml: string
  iconsSvg?: string | null
  iconMap?: string | null
  imagesDir?: string | null
  smallIconStrokeCompensation: number
}

export interface ProjectManifest {
  schemaVersion: number
  name: string
  version: string
  host: HostApp
  vbaProjectName: string
  targetCodePage: number
  references: string[]
  shibaRuntime: ShibaRuntimeConfig
  ribbon?: RibbonConfig | null
  hostTemplate?: string | null
  build: {
    outDir: string
    targets: BuildTarget[]
  }
}

export interface ActiveXFinding {
  formName: string
  controlName: string
  clsid: string
  progId: string
  friendlyName: string
  suggestedWidget?: string | null
  left: number
  top: number
  width: number
  height: number
  extractedProps?: Record<string, unknown>
}

export interface DiagnosticItem {
  code: string
  severity: 'error' | 'warning' | 'info'
  component: string
  filePath: string
  line: number
  column: number
  message: string
  suggestion: string
  autoFixable: boolean
}

export interface WorkspaceState {
  rootDir: string
  manifest: ProjectManifest
  components: VbaComponent[]
  customUiXml?: string | null
  activexFindings: ActiveXFinding[]
  diagnostics: DiagnosticItem[]
}

export interface BuildReport {
  success: boolean
  durationMs: number
  outputs: string[]
  moduleCount: number
  classCount: number
  formCount: number
  injectedRuntimeComponents: string[]
  renderedIcons: number
  warnings: string[]
}

export interface UnpackReport {
  outputDir: string
  modulesWritten: number
  classesWritten: number
  formsWritten: number
  activexDetected: ActiveXFinding[]
  activexMigrated: number
  ribbonExtracted: boolean
  imagesExtracted: number
}

export interface RunResult {
  success: boolean
  platform: string
  durationMs: number
  message: string
  stdout: string
  error?: string | null
}

export interface PlatformInfo {
  os: string
  arch: string
  canRunNativeOffice: boolean
  runnerDescription: string
}

export interface ModernizeOptions {
  theme: 'auto' | 'light' | 'dark'
  migrateActivex: boolean
  convertButtons: boolean
  restyleSurfaces: boolean
  upgradeTypography: boolean
}

export interface ModernizeReport {
  formsModernized: number
  activexMigrated: number
  buttonsConverted: number
  controlsFlattened: number
  containersRestyled: number
  legacyColorsUpgraded: number
  fontsUpgraded: number
  themeMode: string
  formNames: string[]
}

export interface ModernizePreviewResult {
  layout: UserFormLayout
  report: ModernizeReport
}

export type ThemePreference = 'dark' | 'light' | 'system'

export interface UpdateCheckResult {
  currentVersion: string
  latestVersion: string
  hasUpdate: boolean
  isSkipped: boolean
  shouldPrompt: boolean
  releaseName: string
  releaseNotes: string
  publishedAt: string
  htmlUrl: string
  downloadUrl?: string | null
  assetName?: string | null
  assetSize?: number | null
  noReleasesYet: boolean
}

export interface DownloadProgressEvent {
  downloaded: number
  total?: number | null
  percent: number
}

export interface LanguagePackMeta {
  code: string
  name: string
  nativeName: string
  author: string
  version: string
  baseLocale: string
}

export interface LanguagePackFile {
  meta: LanguagePackMeta
  messages: Record<string, string>
}
