import type { FormControl, UserFormLayout } from '../types/ide'

export interface ToolboxItem {
  type: string
  label: string
  group: 'shiba' | 'msforms'
  defaultWidth: number
  defaultHeight: number
  prefix: string
  caption?: string
  description: string
  widgetProps?: Record<string, unknown>
}

export const TOOLBOX_ITEMS: ToolboxItem[] = [
  // Shiba 跨平台自绘控件（零 ActiveX 依赖，Win & Mac 完美一致）
  {
    type: 'ShibaSlider',
    label: 'Shiba 滑块',
    group: 'shiba',
    defaultWidth: 180,
    defaultHeight: 24,
    prefix: 'sdr',
    description: '纯 MSForms 自绘滑块，替代 ActiveX MSComctlLib.Slider，Mac 完美运行',
    widgetProps: { min: 0, max: 100, value: 50, smallChange: 1, largeChange: 10 },
  },
  {
    type: 'ShibaListView',
    label: 'Shiba 多列表',
    group: 'shiba',
    defaultWidth: 260,
    defaultHeight: 140,
    prefix: 'lv',
    description: '纯 MSForms 自绘多列表格视图，替代 ActiveX ListView',
    widgetProps: { columns: '序号:48,名称:140,状态:68', checkboxes: false },
  },
  {
    type: 'ShibaProgressBar',
    label: 'Shiba 进度条',
    group: 'shiba',
    defaultWidth: 200,
    defaultHeight: 18,
    prefix: 'pb',
    description: '纯 MSForms 自绘进度条，替代 ActiveX ProgressBar',
    widgetProps: { min: 0, max: 100, value: 60, showText: true },
  },
  {
    type: 'ShibaSwitch',
    label: 'Shiba 开关',
    group: 'shiba',
    defaultWidth: 140,
    defaultHeight: 22,
    prefix: 'sw',
    caption: '启用选项',
    description: '现代跨平台 Toggle 开关，零外部依赖',
    widgetProps: { value: true },
  },
  {
    type: 'ShibaFlatButton',
    label: 'Shiba 扁平按钮',
    group: 'shiba',
    defaultWidth: 92,
    defaultHeight: 30,
    prefix: 'btn',
    caption: '确定',
    description: '纯扁平悬停/按下微交互按钮，消除 Win/Mac 立体按钮差异',
    widgetProps: { role: 'primary' },
  },
  // 原生标准 MSForms 控件（Win & Mac 均内置）
  { type: 'Label', label: '标签 (Label)', group: 'msforms', defaultWidth: 96, defaultHeight: 20, prefix: 'lbl', caption: '标签文字', description: '静态文本标签' },
  { type: 'TextBox', label: '文本框 (TextBox)', group: 'msforms', defaultWidth: 160, defaultHeight: 24, prefix: 'txt', description: '单行或多行文本输入框' },
  { type: 'CommandButton', label: '原生按钮', group: 'msforms', defaultWidth: 86, defaultHeight: 28, prefix: 'cmd', caption: '按钮', description: 'MSForms 原生命令按钮' },
  { type: 'CheckBox', label: '复选框', group: 'msforms', defaultWidth: 120, defaultHeight: 22, prefix: 'chk', caption: '选项', description: 'MSForms 复选框' },
  { type: 'OptionButton', label: '单选框', group: 'msforms', defaultWidth: 120, defaultHeight: 22, prefix: 'opt', caption: '单选项', description: 'MSForms 单选框' },
  { type: 'ComboBox', label: '下拉框', group: 'msforms', defaultWidth: 150, defaultHeight: 24, prefix: 'cbo', description: 'MSForms 下拉组合框' },
  { type: 'ListBox', label: '列表框', group: 'msforms', defaultWidth: 160, defaultHeight: 110, prefix: 'lst', description: 'MSForms 列表框' },
  { type: 'Frame', label: '容器框 (Frame)', group: 'msforms', defaultWidth: 220, defaultHeight: 130, prefix: 'fra', caption: '分组容器', description: '可拖入子控件的容器框' },
  { type: 'MultiPage', label: '多页签 (MultiPage)', group: 'msforms', defaultWidth: 260, defaultHeight: 160, prefix: 'mp', description: '带多个子页签的容器' },
  { type: 'SpinButton', label: '微调器', group: 'msforms', defaultWidth: 20, defaultHeight: 24, prefix: 'spn', description: '上下/左右数值微调按钮' },
  { type: 'ScrollBar', label: '滚动条', group: 'msforms', defaultWidth: 140, defaultHeight: 18, prefix: 'scr', description: '原生滚动条' },
  { type: 'Image', label: '图像框', group: 'msforms', defaultWidth: 100, defaultHeight: 80, prefix: 'img', description: '静态图像占位框' },
]

export function getControlTypeLabel(type: string): string {
  const map: Record<string, string> = {
    ShibaSlider: 'Shiba 滑块',
    ShibaListView: 'Shiba 列表',
    ShibaProgressBar: 'Shiba 进度条',
    ShibaSwitch: 'Shiba 开关',
    ShibaFlatButton: 'Shiba 按钮',
    Label: '标签',
    TextBox: '文本框',
    CommandButton: '按钮',
    CheckBox: '复选框',
    OptionButton: '单选框',
    ToggleButton: '切换按钮',
    ComboBox: '下拉框',
    ListBox: '列表框',
    Frame: '容器框',
    MultiPage: '多页签',
    Page: '页签页',
    TabStrip: '选项卡',
    SpinButton: '微调器',
    ScrollBar: '滚动条',
    Image: '图像',
    ActiveX: 'ActiveX (仅Win)',
  }
  return map[type] || type
}

export function flattenControls(
  controls: FormControl[],
  depth = 0,
  parentPath = ''
): Array<{ key: string; depth: number; control: FormControl }> {
  const out: Array<{ key: string; depth: number; control: FormControl }> = []
  for (let i = 0; i < controls.length; i++) {
    const c = controls[i]
    const key = `${parentPath}${c.name}-${i}`
    out.push({ key, depth, control: c })
    if (c.children && c.children.length > 0) {
      out.push(...flattenControls(c.children, depth + 1, `${key}/`))
    }
  }
  return out
}

export function collectAllNames(controls: FormControl[], set = new Set<string>()): Set<string> {
  for (const c of controls) {
    set.add(c.name.toLowerCase())
    if (c.children) collectAllNames(c.children, set)
  }
  return set
}

export function nextUniqueName(layout: UserFormLayout, prefix: string): string {
  const used = collectAllNames(layout.controls)
  let n = 1
  while (used.has(`${prefix}${n}`.toLowerCase())) n++
  return `${prefix}${n}`
}

export function createControlFromToolbox(
  layout: UserFormLayout,
  item: ToolboxItem,
  left: number,
  top: number
): FormControl {
  const name = nextUniqueName(layout, item.prefix)
  const ctrl: FormControl = {
    name,
    type: item.type,
    id: 0,
    left: Math.max(0, Math.round(left)),
    top: Math.max(0, Math.round(top)),
    width: item.defaultWidth,
    height: item.defaultHeight,
    caption: item.caption || '',
    value: '',
    backColor: '',
    foreColor: '',
    borderColor: '',
    backStyle: item.type === 'Label' || item.type === 'CheckBox' || item.type === 'OptionButton' ? 0 : 1,
    borderStyle: 0,
    specialEffect: 0,
    textAlign: item.type === 'ShibaFlatButton' ? 'center' : 'left',
    multiLine: false,
    wordWrap: true,
    enabled: true,
    visible: true,
    tabIndex: flattenControls(layout.controls).length,
    tag: '',
    controlTipText: '',
    widgetProps: item.widgetProps ? JSON.parse(JSON.stringify(item.widgetProps)) : {},
    children: [],
  }
  if (item.type === 'MultiPage') {
    ctrl.tabCaptions = ['Page1', 'Page2']
    ctrl.activeTabIndex = 0
    ctrl.children = [
      { name: `${name}_Page1`, type: 'Page', id: 0, left: 0, top: 0, width: item.defaultWidth, height: item.defaultHeight - 24, caption: 'Page1', visible: true, enabled: true, children: [] },
      { name: `${name}_Page2`, type: 'Page', id: 0, left: 0, top: 0, width: item.defaultWidth, height: item.defaultHeight - 24, caption: 'Page2', visible: true, enabled: true, children: [] },
    ]
  }
  return ctrl
}

export function findControlByName(controls: FormControl[], name: string): FormControl | null {
  const target = name.toLowerCase()
  for (const c of controls) {
    if (c.name.toLowerCase() === target) return c
    if (c.children && c.children.length > 0) {
      const found = findControlByName(c.children, name)
      if (found) return found
    }
  }
  return null
}

export function removeControlByName(controls: FormControl[], name: string): boolean {
  const target = name.toLowerCase()
  for (let i = 0; i < controls.length; i++) {
    if (controls[i].name.toLowerCase() === target) {
      controls.splice(i, 1)
      return true
    }
    if (controls[i].children && removeControlByName(controls[i].children!, name)) {
      return true
    }
  }
  return false
}

export function buildDefaultEventStub(controlName: string, controlType: string): { procName: string; code: string } {
  if (controlName === 'UserForm') {
    return {
      procName: 'UserForm_Initialize',
      code: `\nPrivate Sub UserForm_Initialize()\n    ' 窗体初始化逻辑\nEnd Sub\n`,
    }
  }
  const eventMap: Record<string, string> = {
    ShibaSlider: 'Scroll',
    ShibaListView: 'Click',
    ShibaProgressBar: 'Change',
    ShibaSwitch: 'Change',
    ShibaFlatButton: 'Click',
    CommandButton: 'Click',
    Label: 'Click',
    TextBox: 'Change',
    ComboBox: 'Change',
    ListBox: 'Click',
    CheckBox: 'Click',
    OptionButton: 'Click',
    ToggleButton: 'Click',
    SpinButton: 'Change',
    ScrollBar: 'Change',
    MultiPage: 'Change',
  }
  const ev = eventMap[controlType] || 'Click'
  const procName = `${controlName}_${ev}`
  return {
    procName,
    code: `\nPrivate Sub ${procName}()\n    ' TODO: 处理 ${controlName} 的 ${ev} 事件\nEnd Sub\n`,
  }
}

export function findEventLineInCode(code: string, controlName: string): { found: boolean; line: number; procName: string } {
  const escaped = controlName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const re = new RegExp(`^\\s*(?:(?:Private|Public)\\s+)?Sub\\s+(${escaped}_\\w+)\\s*\\(`, 'im')
  const lines = code.replace(/\r\n/g, '\n').split('\n')
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(re)
    if (m) return { found: true, line: i + 1, procName: m[1] }
  }
  return { found: false, line: 1, procName: '' }
}

export function snapVal(v: number, grid: number): number {
  if (grid <= 1) return Math.round(v)
  return Math.round(v / grid) * grid
}

export function cloneLayout(layout: UserFormLayout): UserFormLayout {
  return JSON.parse(JSON.stringify(layout))
}
