<template>
  <div
    ref="hostRef"
    class="minimap-root"
    :class="{ dragging: isDragging }"
    title="代码缩略图（点击或拖动快速滚动）"
    @pointerdown="onPointerDown"
    @pointermove="onPointerMove"
    @pointerleave="onPointerLeave"
  >
    <canvas ref="canvasRef" class="minimap-canvas"></canvas>
    <div
      v-if="sliderStyle.height > 0"
      class="minimap-slider"
      :style="{ top: `${sliderStyle.top}px`, height: `${sliderStyle.height}px` }"
    ></div>
  </div>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import type { DiagnosticItem } from '../types/ide'

export interface MinimapHighlightRange {
  startLine: number
  endLine: number
  isHover?: boolean
}

const props = defineProps<{
  code: string
  theme: 'dark' | 'light'
  language?: string
  scrollTop: number
  scrollHeight: number
  viewportHeight: number
  lineHeight: number
  highlightedRange?: MinimapHighlightRange | null
  diagnostics?: DiagnosticItem[]
  cursorLine?: number
}>()

const emit = defineEmits<{
  (e: 'scroll-to', scrollTop: number): void
  (e: 'hover-line', line: number | null): void
}>()

const hostRef = ref<HTMLElement | null>(null)
const canvasRef = ref<HTMLCanvasElement | null>(null)
const hostHeight = ref(400)
const hostWidth = ref(76)
const isDragging = ref(false)

let resizeObs: ResizeObserver | null = null
let rafId: number | null = null

const lines = computed(() => (props.code || '').replace(/\r\n/g, '\n').split('\n'))

const LINE_PITCH_BASE = 2.6

// Computes virtual canvas scale so short files stay crisp and long files scroll proportionally like VS Code
const metrics = computed(() => {
  const totalLines = Math.max(1, lines.value.length)
  const h = Math.max(40, hostHeight.value)
  const naturalH = totalLines * LINE_PITCH_BASE
  const pitch = naturalH <= h ? LINE_PITCH_BASE : Math.max(1.0, h / totalLines)
  const contentPx = totalLines * pitch
  const maxScroll = Math.max(0, props.scrollHeight - props.viewportHeight)
  const scrollRatio = maxScroll > 0 ? Math.max(0, Math.min(1, props.scrollTop / maxScroll)) : 0
  const canvasScrollOffset = contentPx > h ? scrollRatio * (contentPx - h) : 0
  return { totalLines, h, pitch, contentPx, maxScroll, scrollRatio, canvasScrollOffset }
})

const sliderStyle = computed(() => {
  const m = metrics.value
  const lh = Math.max(12, props.lineHeight || 20)
  const visibleLines = Math.max(1, props.viewportHeight / lh)
  const sliderH = Math.max(18, Math.min(m.h, visibleLines * m.pitch))
  const firstVisibleLine = props.scrollTop / lh
  const rawTop = firstVisibleLine * m.pitch - m.canvasScrollOffset
  const clampedTop = Math.max(0, Math.min(m.h - sliderH, rawTop))
  return { top: Math.round(clampedTop), height: Math.round(sliderH) }
})

const VBA_KW_RE =
  /^\s*(?:(?:Public|Private|Friend|Global|Static)\s+)?(?:Sub|Function|Property|Dim|Const|Type|Enum|If|ElseIf|Else|End|For|Next|Do|Loop|While|Wend|Select|Case|With|Set|Let|Exit|On|Error|Option|Declare|Event|Call|Return|GoTo)\b/i

const VBA_PROC_RE =
  /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+/i

function resolveLineColor(line: string, isDark: boolean): string {
  const trimmed = line.trim()
  if (!trimmed) return 'transparent'

  if (props.language === 'xml') {
    if (trimmed.startsWith('<!--')) return isDark ? '#6a9955' : '#008000'
    if (trimmed.startsWith('<')) return isDark ? '#569cd6' : '#800000'
    return isDark ? '#d4d4d4' : '#333333'
  }
  if (props.language === 'json') {
    if (/^"[^"]+"\s*:/.test(trimmed)) return isDark ? '#9cdcfe' : '#0451a5'
    return isDark ? '#ce9178' : '#a31515'
  }

  // VBA lightweight syntax coloring
  if (trimmed.startsWith("'") || /^Rem\b/i.test(trimmed)) {
    return isDark ? '#6a9955' : '#008000'
  }
  if (trimmed.startsWith('#')) {
    return isDark ? '#c586c0' : '#af00db'
  }
  if (VBA_PROC_RE.test(trimmed)) {
    return isDark ? '#dcdcaa' : '#795e26'
  }
  if (VBA_KW_RE.test(trimmed)) {
    return isDark ? '#569cd6' : '#0000ff'
  }
  if (trimmed.includes('"')) {
    return isDark ? '#ce9178' : '#a31515'
  }
  return isDark ? '#b8b8b8' : '#4a4a4a'
}

function drawMinimap() {
  rafId = null
  const canvas = canvasRef.value
  const host = hostRef.value
  if (!canvas || !host) return

  const w = Math.max(40, hostWidth.value)
  const h = Math.max(40, hostHeight.value)
  const dpr = Math.min(2, window.devicePixelRatio || 1)
  if (canvas.width !== Math.round(w * dpr) || canvas.height !== Math.round(h * dpr)) {
    canvas.width = Math.round(w * dpr)
    canvas.height = Math.round(h * dpr)
  }

  const ctx = canvas.getContext('2d')
  if (!ctx) return
  ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
  ctx.clearRect(0, 0, w, h)

  const isDark = props.theme === 'dark'
  const m = metrics.value
  const arr = lines.value
  const offset = m.canvasScrollOffset
  const pitch = m.pitch
  const leftPad = 6
  const maxBarW = w - 14

  // 1. Highlighted active/hovered macro range band
  const rng = props.highlightedRange
  if (rng && rng.startLine >= 1) {
    const y1 = (rng.startLine - 1) * pitch - offset
    const y2 = rng.endLine * pitch - offset
    if (y2 >= 0 && y1 <= h) {
      ctx.fillStyle = rng.isHover
        ? isDark
          ? 'rgba(55, 148, 255, 0.22)'
          : 'rgba(0, 122, 204, 0.16)'
        : isDark
        ? 'rgba(0, 122, 204, 0.16)'
        : 'rgba(0, 122, 204, 0.10)'
      ctx.fillRect(0, Math.max(0, y1), w, Math.max(2, y2 - y1))

      ctx.fillStyle = rng.isHover ? '#3794ff' : '#007acc'
      ctx.fillRect(0, Math.max(0, y1), 2.5, Math.max(2, y2 - y1))
    }
  }

  // 2. Render code lines
  const startIdx = Math.max(0, Math.floor(offset / pitch))
  const endIdx = Math.min(arr.length - 1, Math.ceil((offset + h) / pitch))
  const barH = Math.max(1, Math.min(1.6, pitch * 0.62))

  for (let i = startIdx; i <= endIdx; i++) {
    const raw = arr[i]
    if (!raw || !raw.trim()) continue
    const y = i * pitch - offset
    if (y + barH < 0 || y > h) continue

    // Leading indentation
    let indent = 0
    for (let c = 0; c < raw.length; c++) {
      if (raw[c] === ' ') indent += 1
      else if (raw[c] === '\t') indent += 4
      else break
    }
    const contentLen = raw.trim().length
    const x = leftPad + Math.min(maxBarW * 0.45, indent * 0.72)
    const barW = Math.max(4, Math.min(maxBarW - (x - leftPad), contentLen * 0.78))

    ctx.fillStyle = resolveLineColor(raw, isDark)
    ctx.globalAlpha = VBA_PROC_RE.test(raw) ? 0.95 : 0.72
    ctx.fillRect(x, y, barW, barH)
  }
  ctx.globalAlpha = 1

  // 3. Cursor line marker
  if (props.cursorLine && props.cursorLine >= 1) {
    const cy = (props.cursorLine - 1) * pitch - offset
    if (cy >= 0 && cy <= h) {
      ctx.fillStyle = isDark ? 'rgba(255, 255, 255, 0.55)' : 'rgba(0, 122, 204, 0.65)'
      ctx.fillRect(w - 5, cy, 4, Math.max(2, barH))
    }
  }

  // 4. Diagnostics overview ticks along right edge
  if (props.diagnostics?.length) {
    for (const d of props.diagnostics) {
      const dy = (Math.max(1, d.line) - 1) * pitch - offset
      if (dy < 0 || dy > h) continue
      ctx.fillStyle = d.severity === 'error' ? '#f14c4c' : d.severity === 'warning' ? '#cca700' : '#3794ff'
      ctx.fillRect(w - 5, dy, 4, 2.5)
    }
  }
}

function scheduleDraw() {
  if (rafId !== null) return
  rafId = window.requestAnimationFrame(drawMinimap)
}

function clientYToLine(clientY: number): number {
  const host = hostRef.value
  if (!host) return 1
  const rect = host.getBoundingClientRect()
  const y = Math.max(0, Math.min(rect.height, clientY - rect.top))
  const m = metrics.value
  const line = Math.floor((y + m.canvasScrollOffset) / m.pitch) + 1
  return Math.max(1, Math.min(m.totalLines, line))
}

function scrollToClientY(clientY: number) {
  const host = hostRef.value
  if (!host) return
  const rect = host.getBoundingClientRect()
  const y = Math.max(0, Math.min(rect.height, clientY - rect.top))
  const m = metrics.value
  const lh = Math.max(12, props.lineHeight || 20)
  const targetLine = (y + m.canvasScrollOffset) / m.pitch
  const targetTop = Math.max(0, Math.min(m.maxScroll, targetLine * lh - props.viewportHeight * 0.45))
  emit('scroll-to', targetTop)
}

function onPointerDown(e: PointerEvent) {
  e.preventDefault()
  isDragging.value = true
  scrollToClientY(e.clientY)
  const onMove = (ev: PointerEvent) => {
    scrollToClientY(ev.clientY)
  }
  const onUp = () => {
    isDragging.value = false
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

function onPointerMove(e: PointerEvent) {
  emit('hover-line', clientYToLine(e.clientY))
}

function onPointerLeave() {
  emit('hover-line', null)
}

watch(
  () => [
    props.code,
    props.theme,
    props.language,
    props.scrollTop,
    props.scrollHeight,
    props.viewportHeight,
    props.cursorLine,
    props.highlightedRange?.startLine,
    props.highlightedRange?.endLine,
    props.highlightedRange?.isHover,
    props.diagnostics?.length,
    hostHeight.value,
    hostWidth.value,
  ],
  scheduleDraw
)

onMounted(() => {
  if (hostRef.value) {
    hostHeight.value = hostRef.value.clientHeight || 400
    hostWidth.value = hostRef.value.clientWidth || 76
    resizeObs = new ResizeObserver((entries) => {
      for (const entry of entries) {
        hostHeight.value = Math.round(entry.contentRect.height) || 400
        hostWidth.value = Math.round(entry.contentRect.width) || 76
      }
      scheduleDraw()
    })
    resizeObs.observe(hostRef.value)
  }
  scheduleDraw()
})

onBeforeUnmount(() => {
  resizeObs?.disconnect()
  if (rafId !== null) window.cancelAnimationFrame(rafId)
})
</script>

<style scoped>
.minimap-root {
  position: relative;
  width: 66px;
  height: 100%;
  flex-shrink: 0;
  background: var(--bg-root);
  border-left: 1px solid var(--border);
  overflow: hidden;
  cursor: pointer;
  user-select: none;
}

.minimap-canvas {
  display: block;
  width: 100%;
  height: 100%;
}

.minimap-slider {
  position: absolute;
  left: 0;
  right: 0;
  background: rgba(121, 121, 121, 0.22);
  border-top: 1px solid rgba(121, 121, 121, 0.25);
  border-bottom: 1px solid rgba(121, 121, 121, 0.25);
  pointer-events: none;
  transition: background 0.1s;
}

.minimap-root:hover .minimap-slider,
.minimap-root.dragging .minimap-slider {
  background: rgba(121, 121, 121, 0.34);
}

[data-theme="light"] .minimap-slider {
  background: rgba(100, 100, 100, 0.14);
  border-color: rgba(100, 100, 100, 0.2);
}

[data-theme="light"] .minimap-root:hover .minimap-slider,
[data-theme="light"] .minimap-root.dragging .minimap-slider {
  background: rgba(100, 100, 100, 0.24);
}
</style>
