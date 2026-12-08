<template>
  <div ref="containerRef" class="monaco-host"></div>
</template>

<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref, watch } from 'vue'
import * as monaco from 'monaco-editor'
import type { DiagnosticItem } from '../types/ide'
import { registerVbaLanguage } from '../utils/vbaMonaco'

const props = defineProps<{
  modelValue: string
  language?: string
  theme: 'dark' | 'light'
  diagnostics?: DiagnosticItem[]
  readonly?: boolean
}>()

const emit = defineEmits<{
  (e: 'update:modelValue', val: string): void
  (e: 'save'): void
  (e: 'cursor-change', pos: { line: number; col: number }): void
}>()

const containerRef = ref<HTMLElement | null>(null)
let editor: monaco.editor.IStandaloneCodeEditor | null = null
let syncingFromProp = false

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

function revealLine(line: number) {
  if (!editor) return
  editor.revealLineInCenter(line)
  editor.setPosition({ lineNumber: line, column: 1 })
  editor.focus()
}

defineExpose({ revealLine })

onMounted(() => {
  registerVbaLanguage()
  if (!containerRef.value) return
  editor = monaco.editor.create(containerRef.value, {
    value: props.modelValue,
    language: props.language || 'vba',
    theme: resolveMonacoTheme(),
    readOnly: Boolean(props.readonly),
    automaticLayout: true,
    fontFamily: '"JetBrains Mono", "Cascadia Code", "Fira Code", Menlo, Consolas, monospace',
    fontSize: 13,
    lineHeight: 20,
    minimap: { enabled: true },
    smoothScrolling: true,
    scrollBeyondLastLine: false,
    tabSize: 4,
    insertSpaces: true,
    wordWrap: 'off',
    renderLineHighlight: 'all',
  })

  editor.onDidChangeModelContent(() => {
    if (syncingFromProp || !editor) return
    emit('update:modelValue', editor.getValue())
  })

  editor.onDidChangeCursorPosition((e) => {
    emit('cursor-change', { line: e.position.lineNumber, col: e.position.column })
  })

  editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, () => {
    emit('save')
  })

  applyDiagnostics()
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

onBeforeUnmount(() => {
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
