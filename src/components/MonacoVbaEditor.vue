<template>
  <div ref="containerRef" class="monaco-host"></div>
</template>

<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref, watch } from 'vue'
import * as monaco from 'monaco-editor'
import type { DiagnosticItem } from '../types/ide'
import { registerVbaLanguage } from '../utils/vbaMonaco'
import { editorPrefs } from '../utils/editorPrefs'

export interface HighlightRange {
  startLine: number
  endLine: number
  isHover?: boolean
}

export interface SelectionInfo {
  text: string
  startLine: number
  endLine: number
}

export interface ScrollMetrics {
  scrollTop: number
  scrollHeight: number
  viewportHeight: number
  lineHeight: number
}

const props = defineProps<{
  modelValue: string
  language?: string
  theme: 'dark' | 'light'
  diagnostics?: DiagnosticItem[]
  highlightedRange?: HighlightRange | null
  readonly?: boolean
}>()

const emit = defineEmits<{
  (e: 'update:modelValue', val: string): void
  (e: 'save'): void
  (e: 'cursor-change', pos: { line: number; col: number }): void
  (e: 'selection-change', sel: SelectionInfo): void
  (e: 'hover-line', line: number | null): void
  (e: 'run-selection'): void
  (e: 'scroll-metrics', metrics: ScrollMetrics): void
  (e: 'show-help', word: string | null): void
}>()

/** 取光标处的单词（包含 `Debug.Print` 这类带点号的成员访问时返回最后一段） */
function getWordAtCursor(): string | null {
  if (!editor) return null
  const model = editor.getModel()
  const pos = editor.getPosition()
  if (!model || !pos) return null
  const sel = editor.getSelection()
  if (sel && !sel.isEmpty() && sel.startLineNumber === sel.endLineNumber) {
    const text = model.getValueInRange(sel).trim()
    if (/^[\w.$一-鿿 ]{1,60}$/.test(text)) return text
  }
  const w = model.getWordAtPosition(pos)
  return w ? w.word : null
}

const containerRef = ref<HTMLElement | null>(null)
let editor: monaco.editor.IStandaloneCodeEditor | null = null
let macroDecorations: monaco.editor.IEditorDecorationsCollection | null = null
let syncingFromProp = false
let lastHoverLine: number | null = null

function resolveMonacoTheme() {
  return props.theme === 'dark' ? 'shiba-vba-dark' : 'shiba-vba-light'
}

function applyDiagnostics() {
  if (!editor) return
  const model = editor.getModel()
  if (!model) return
  const markers: monaco.editor.IMarkerData[] = (props.diagnostics || []).map((d) => ({
    startLineNumber: Math.max(1, d.line),
    startColumn: Math.max(1, d.column),
    endLineNumber: Math.max(1, d.line),
    endColumn: Math.max(2, model.getLineMaxColumn(Math.min(model.getLineCount(), Math.max(1, d.line)))),
    message: `[${d.code}] ${d.message}\n建议: ${d.suggestion}`,
    severity:
      d.severity === 'error'
        ? monaco.MarkerSeverity.Error
        : d.severity === 'warning'
        ? monaco.MarkerSeverity.Warning
        : monaco.MarkerSeverity.Info,
  }))
  monaco.editor.setModelMarkers(model, 'shiba-mac-compat', markers)
}

function applyHighlightedRange() {
  if (!editor || !macroDecorations) return
  const model = editor.getModel()
  const rng = props.highlightedRange
  if (!model || !rng || rng.startLine < 1) {
    macroDecorations.clear()
    return
  }
  const maxLine = model.getLineCount()
  const s = Math.max(1, Math.min(maxLine, rng.startLine))
  const e = Math.max(s, Math.min(maxLine, rng.endLine))
  // 默认只在行号左侧画一条细竖线，代码背景保持不变；
  // 仅当用户在设置中开启「悬停时高亮代码块」时才给整段加底色。
  const withBlock = editorPrefs.hoverHighlightBlock
  const decos: monaco.editor.IModelDeltaDecoration[] = [
    {
      range: new monaco.Range(s, 1, e, 1),
      options: {
        isWholeLine: true,
        className: withBlock ? (rng.isHover ? 'vsc-macro-body-hover' : 'vsc-macro-body-active') : undefined,
        linesDecorationsClassName: rng.isHover ? 'vsc-macro-gutter-hover' : 'vsc-macro-gutter-active',
      },
    },
  ]
  if (withBlock) {
    decos.push({
      range: new monaco.Range(s, 1, s, 1),
      options: {
        isWholeLine: true,
        className: rng.isHover ? 'vsc-macro-head-hover' : 'vsc-macro-head-active',
      },
    })
  }
  macroDecorations.set(decos)
}

function revealLine(line: number) {
  if (!editor) return
  editor.revealLineInCenter(line)
  editor.setPosition({ lineNumber: line, column: 1 })
  editor.focus()
}

function getSelectedText(): string {
  if (!editor) return ''
  const model = editor.getModel()
  const sel = editor.getSelection()
  if (!model || !sel || sel.isEmpty()) return ''
  return model.getValueInRange(sel)
}

function emitScrollMetrics() {
  if (!editor) return
  const layout = editor.getLayoutInfo()
  emit('scroll-metrics', {
    scrollTop: editor.getScrollTop(),
    scrollHeight: editor.getScrollHeight(),
    viewportHeight: layout.height,
    lineHeight: 20,
  })
}

function setScrollTop(top: number) {
  if (!editor) return
  editor.setScrollTop(Math.max(0, top))
}

/** 在光标处插入文本（帮助面板“插入示例”） */
function insertText(text: string) {
  if (!editor) return
  const sel = editor.getSelection()
  if (!sel) return
  editor.executeEdits('shiba-help', [{ range: sel, text, forceMoveMarkers: true }])
  editor.focus()
}

defineExpose({ revealLine, getSelectedText, setScrollTop, insertText })

onMounted(() => {
  registerVbaLanguage()
  if (!containerRef.value) return
  editor = monaco.editor.create(containerRef.value, {
    value: props.modelValue,
    language: props.language || 'vba',
    theme: resolveMonacoTheme(),
    readOnly: Boolean(props.readonly),
    automaticLayout: true,
    fontFamily: '"Cascadia Code", "JetBrains Mono", "Fira Code", Consolas, Menlo, monospace',
    fontSize: 13,
    lineHeight: 20,
    minimap: { enabled: false },
    smoothScrolling: true,
    scrollBeyondLastLine: false,
    tabSize: 4,
    insertSpaces: true,
    wordWrap: 'off',
    renderLineHighlight: 'all',
  })

  macroDecorations = editor.createDecorationsCollection([])

  editor.onDidChangeModelContent(() => {
    if (syncingFromProp || !editor) return
    emit('update:modelValue', editor.getValue())
    emitScrollMetrics()
  })

  editor.onDidScrollChange(() => {
    emitScrollMetrics()
  })

  editor.onDidLayoutChange(() => {
    emitScrollMetrics()
  })

  editor.onDidChangeCursorPosition((e) => {
    emit('cursor-change', { line: e.position.lineNumber, col: e.position.column })
  })

  editor.onDidChangeCursorSelection((e) => {
    if (!editor) return
    const model = editor.getModel()
    if (!model) return
    const sel = e.selection
    const text = sel.isEmpty() ? '' : model.getValueInRange(sel)
    emit('selection-change', {
      text,
      startLine: sel.startLineNumber,
      endLine: sel.endLineNumber,
    })
  })

  editor.onMouseMove((e) => {
    const line = e.target?.position?.lineNumber ?? null
    if (line !== lastHoverLine) {
      lastHoverLine = line
      emit('hover-line', line)
    }
  })

  editor.onMouseLeave(() => {
    if (lastHoverLine !== null) {
      lastHoverLine = null
      emit('hover-line', null)
    }
  })

  editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, () => {
    emit('save')
  })

  editor.addAction({
    id: 'shiba.runSelectedMacroCode',
    label: '▶ 在 Office 中运行选中 VBA 代码',
    keybindings: [monaco.KeyMod.Shift | monaco.KeyCode.F5],
    contextMenuGroupId: '1_modification',
    contextMenuOrder: 0.5,
    run: () => {
      emit('run-selection')
    },
  })

  // F1：在右侧帮助面板查看光标处函数的帮助（命令面板改到 Ctrl+Shift+P）
  editor.addAction({
    id: 'shiba.showHelpForWord',
    label: 'ShibaVBA: 查看帮助 (F1)',
    keybindings: [monaco.KeyCode.F1],
    contextMenuGroupId: 'navigation',
    contextMenuOrder: 9,
    run: () => {
      emit('show-help', getWordAtCursor())
    },
  })

  applyDiagnostics()
  applyHighlightedRange()
  emitScrollMetrics()
})

watch(
  () => props.modelValue,
  (val) => {
    if (!editor) return
    if (editor.getValue() === val) return
    syncingFromProp = true
    editor.setValue(val)
    syncingFromProp = false
    applyDiagnostics()
    applyHighlightedRange()
    emitScrollMetrics()
  }
)

watch(
  () => props.language,
  (lang) => {
    if (!editor) return
    const model = editor.getModel()
    if (model) monaco.editor.setModelLanguage(model, lang || 'vba')
  }
)

watch(
  () => props.theme,
  () => {
    monaco.editor.setTheme(resolveMonacoTheme())
  }
)

watch(() => props.diagnostics, applyDiagnostics, { deep: true })
watch(() => props.highlightedRange, applyHighlightedRange, { deep: true })
watch(() => editorPrefs.hoverHighlightBlock, applyHighlightedRange)

onBeforeUnmount(() => {
  macroDecorations?.clear()
  editor?.dispose()
  editor = null
})
</script>

<style scoped>
.monaco-host {
  width: 100%;
  height: 100%;
  min-height: 0;
  min-width: 0;
}
</style>
