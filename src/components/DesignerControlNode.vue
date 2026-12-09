<template>
  <div
    class="dc-node"
    :class="[
      `dc-type-${(control.type || 'control').toLowerCase()}`,
      {
        'is-selected': isSelected,
        'is-outlined': showOutlines,
        'is-hidden': control.visible === false,
        'is-disabled': control.enabled === false,
        'is-interactive': interactiveMode,
        'is-shiba-skin': skinMode === 'shiba',
        'is-dark-preview': isDarkPreview,
        'is-mac-font': platformPreview === 'macos',
        'is-drop-target': isDropTarget,
      },
    ]"
    :style="boxStyle"
    :title="tooltip"
    @pointerdown.stop="onPointerDown"
    @dblclick.stop="emit('dblclick-control', control)"
    @dragover.stop="onContainerDragOver"
    @dragleave.stop="isDropTarget = false"
    @drop.stop="onContainerDrop"
  >
    <span v-if="showOutlines || isSelected" class="dc-tag">{{ control.name }}</span>

    <!-- 1. ShibaSlider (纯 MSForms 跨平台自绘滑块 — 交互模式下可直接拖动！) -->
    <div
      v-if="control.type === 'ShibaSlider'"
      class="dc-shiba-slider"
      @pointerdown="onSliderPointerDown"
    >
      <div class="dc-slider-track">
        <div class="dc-slider-fill" :style="{ width: `${sliderPercent}%` }"></div>
        <div class="dc-slider-thumb" :style="{ left: `${sliderPercent}%` }"></div>
      </div>
      <span class="dc-slider-val">{{ sliderValue }}</span>
    </div>

    <!-- 2. ShibaListView (纯 MSForms 跨平台自绘多列表) -->
    <div v-else-if="control.type === 'ShibaListView'" class="dc-shiba-listview">
      <div class="dc-lv-header">
        <span v-if="listViewCheckboxes" class="dc-lv-chk-col">☑</span>
        <span
          v-for="(col, i) in listViewColumns"
          :key="i"
          class="dc-lv-col"
          :style="{ flex: `${Math.max(30, col.width || 90)} 1 0%` }"
        >
          {{ col.title }}
        </span>
      </div>
      <div class="dc-lv-body">
        <div v-for="r in 4" :key="r" class="dc-lv-row" :class="{ active: r === 1, zebra: r % 2 === 0 }">
          <span v-if="listViewCheckboxes" class="dc-lv-chk-col" :class="{ checked: r <= 2 }">
            {{ r <= 2 ? '☑' : '☐' }}
          </span>
          <span
            v-for="(col, i) in listViewColumns"
            :key="i"
            class="dc-lv-cell"
            :style="{ flex: `${Math.max(30, col.width || 90)} 1 0%` }"
          >
            {{ i === 0 ? `0${r}` : `${col.title} #${r}` }}
          </span>
        </div>
        <div class="dc-lv-vscroll"><span class="dc-lv-vthumb"></span></div>
      </div>
    </div>

    <!-- 3. ShibaProgressBar (纯 MSForms 跨平台自绘进度条) -->
    <div v-else-if="control.type === 'ShibaProgressBar'" class="dc-shiba-progress">
      <div class="dc-pb-fill" :style="{ width: `${progressPercent}%` }"></div>
      <span v-if="progressShowText" class="dc-pb-text" :class="{ light: progressPercent >= 55 }">
        {{ Math.round(progressPercent) }}%
      </span>
    </div>

    <!-- 4. ShibaSwitch (纯 MSForms 现代开关 — 交互模式下可直接切换！) -->
    <div
      v-else-if="control.type === 'ShibaSwitch'"
      class="dc-shiba-switch"
      @click="onSwitchClick"
    >
      <span class="dc-sw-track" :class="{ on: switchChecked }">
        <span class="dc-sw-knob"></span>
      </span>
      <span v-if="control.caption" class="dc-sw-label">{{ control.caption }}</span>
    </div>

    <!-- 5. ShibaFlatButton (纯 MSForms 扁平悬停/按下微交互按钮) -->
    <div
      v-else-if="control.type === 'ShibaFlatButton'"
      class="dc-shiba-btn"
      :class="`role-${flatBtnRole}`"
      :style="flatBtnStyle"
    >
      <span>{{ control.caption || control.name }}</span>
    </div>

    <!-- 6. Label -->
    <div v-else-if="control.type === 'Label'" class="dc-label" :style="labelStyle">
      {{ control.caption }}
    </div>

    <!-- 7. CommandButton & ToggleButton -->
    <div
      v-else-if="control.type === 'CommandButton'"
      class="dc-button"
      :class="{ flat: skinMode === 'shiba' }"
      :style="buttonStyle"
    >
      <span>{{ control.caption || control.name }}</span>
    </div>

    <div
      v-else-if="control.type === 'ToggleButton'"
      class="dc-toggle"
      :class="{ flat: skinMode === 'shiba', checked: isChecked }"
      :style="skinMode === 'shiba' ? undefined : buttonStyle"
      @click="onToggleClick"
    >
      <span>{{ control.caption || control.name }}</span>
    </div>

    <!-- 8. TextBox -->
    <div
      v-else-if="control.type === 'TextBox'"
      class="dc-textbox"
      :class="{ multiline: control.multiLine, flat: skinMode === 'shiba' }"
      :style="inputStyle"
    >
      <input
        v-if="interactiveMode && !control.multiLine"
        type="text"
        :value="control.value || ''"
        class="dc-live-input"
        @click.stop
        @input="onLiveTextInput"
      />
      <span v-else>{{ displayTextValue }}</span>
    </div>

    <!-- 9. ComboBox -->
    <div v-else-if="control.type === 'ComboBox'" class="dc-combobox" :class="{ flat: skinMode === 'shiba' }" :style="inputStyle">
      <span class="dc-combo-val">{{ control.value || '' }}</span>
      <span class="dc-combo-arrow">▾</span>
    </div>

    <!-- 10. ListBox -->
    <div v-else-if="control.type === 'ListBox'" class="dc-listbox" :class="{ flat: skinMode === 'shiba' }" :style="inputStyle">
      <div class="dc-lb-content">{{ control.value || '' }}</div>
      <div class="dc-lb-scroll"><span>▴</span><span>▾</span></div>
    </div>

    <!-- 11. CheckBox -->
    <div v-else-if="control.type === 'CheckBox'" class="dc-check" :style="checkStyle">
      <span class="dc-chk-box" :class="{ checked: isChecked }">{{ isChecked ? '✓' : '' }}</span>
      <span>{{ control.caption }}</span>
    </div>

    <!-- 12. OptionButton -->
    <div v-else-if="control.type === 'OptionButton'" class="dc-check" :style="checkStyle">
      <span class="dc-radio-box" :class="{ checked: isChecked }">
        <span v-if="isChecked" class="dc-radio-dot"></span>
      </span>
      <span>{{ control.caption }}</span>
    </div>

    <!-- 13. Frame (支持递归子控件与拖拽放入！) -->
    <div v-else-if="control.type === 'Frame'" class="dc-frame" :class="{ flat: skinMode === 'shiba' }" :style="frameStyle">
      <div v-if="control.caption" class="dc-frame-legend" :style="frameLegendStyle">{{ control.caption }}</div>
      <div class="dc-frame-inner">
        <DesignerControlNode
          v-for="(child, idx) in control.children || []"
          :key="`${child.name}-${idx}`"
          :control="child"
          :selected-names="selectedNames"
          :show-outlines="showOutlines"
          :interactive-mode="interactiveMode"
          :skin-mode="skinMode"
          :canvas-theme="canvasTheme"
          :platform-preview="platformPreview"
          :form-back-color="control.backColor || formBackColor"
          :form-font-name="control.fontName || formFontName"
          :form-font-size="control.fontSize || formFontSize"
          :scale="scale"
          @select-control="(c, shift) => emit('select-control', c, shift)"
          @start-move="(c, e) => emit('start-move', c, e)"
          @start-resize="(c, dir, e) => emit('start-resize', c, dir, e)"
          @dblclick-control="(c) => emit('dblclick-control', c)"
          @drop-in-container="(target, payload, pos) => emit('drop-in-container', target, payload, pos)"
          @update-widget-val="(c, k, v) => emit('update-widget-val', c, k, v)"
        />
      </div>
    </div>

    <!-- 14. MultiPage (可点击切换页签 + 支持往激活页拖入控件！) -->
    <div v-else-if="control.type === 'MultiPage'" class="dc-multipage" :class="{ flat: skinMode === 'shiba' }" :style="frameStyle">
      <div class="dc-mp-tabs">
        <button
          v-for="(cap, idx) in multiPageTabs"
          :key="idx"
          type="button"
          class="dc-mp-tab"
          :class="{ active: idx === activePageIdx }"
          @click.stop="activePageIdx = idx"
        >
          {{ cap }}
        </button>
      </div>
      <div class="dc-mp-page">
        <DesignerControlNode
          v-for="(child, idx) in activePageChildren"
          :key="`${child.name}-${idx}`"
          :control="child"
          :selected-names="selectedNames"
          :show-outlines="showOutlines"
          :interactive-mode="interactiveMode"
          :skin-mode="skinMode"
          :canvas-theme="canvasTheme"
          :platform-preview="platformPreview"
          :form-back-color="control.backColor || formBackColor"
          :form-font-name="control.fontName || formFontName"
          :form-font-size="control.fontSize || formFontSize"
          :scale="scale"
          @select-control="(c, shift) => emit('select-control', c, shift)"
          @start-move="(c, e) => emit('start-move', c, e)"
          @start-resize="(c, dir, e) => emit('start-resize', c, dir, e)"
          @dblclick-control="(c) => emit('dblclick-control', c)"
          @drop-in-container="(target, payload, pos) => emit('drop-in-container', target, payload, pos)"
          @update-widget-val="(c, k, v) => emit('update-widget-val', c, k, v)"
        />
      </div>
    </div>

    <!-- 15. TabStrip (Shiba 皮肤下呈现代分段胶囊选项卡) -->
    <div v-else-if="control.type === 'TabStrip'" class="dc-tabstrip" :class="{ flat: skinMode === 'shiba' }">
      <div class="dc-ts-tabs">
        <button
          v-for="(cap, idx) in control.tabCaptions?.length ? control.tabCaptions : ['Tab1', 'Tab2']"
          :key="idx"
          type="button"
          class="dc-ts-tab"
          :class="{ active: idx === activePageIdx }"
          @click.stop="activePageIdx = idx"
        >
          {{ cap }}
        </button>
      </div>
    </div>

    <!-- 16. SpinButton (Shiba 皮肤下呈极简 1px 扁平微调器) -->
    <div v-else-if="control.type === 'SpinButton'" class="dc-spin" :class="{ horizontal: isHorizontal, flat: skinMode === 'shiba' }">
      <span class="dc-spin-btn">{{ isHorizontal ? '◂' : '▴' }}</span>
      <span class="dc-spin-div"></span>
      <span class="dc-spin-btn">{{ isHorizontal ? '▸' : '▾' }}</span>
    </div>

    <!-- 17. ScrollBar (Shiba 皮肤下呈极简扁平轨道滑块) -->
    <div v-else-if="control.type === 'ScrollBar'" class="dc-scroll" :class="{ horizontal: isHorizontal, flat: skinMode === 'shiba' }">
      <span class="dc-scroll-arr">{{ isHorizontal ? '◂' : '▴' }}</span>
      <span class="dc-scroll-trk"><span class="dc-scroll-thb"></span></span>
      <span class="dc-scroll-arr">{{ isHorizontal ? '▸' : '▾' }}</span>
    </div>

    <!-- 18. Image -->
    <div v-else-if="control.type === 'Image'" class="dc-image" :class="{ flat: skinMode === 'shiba' }">
      <img v-if="control.pictureDataUrl" :src="control.pictureDataUrl" class="dc-img-pic" draggable="false" />
      <span v-else class="dc-img-ph">{{ control.name }}</span>
    </div>

    <!-- 19. Legacy ActiveX Warning Placeholder -->
    <div v-else class="dc-activex">
      <span class="dc-ax-badge">ActiveX 仅Win</span>
      <span class="dc-ax-name">{{ control.name }}</span>
      <span class="dc-ax-sub">{{ control.activexInfo?.progId || control.type }}</span>
    </div>

    <!-- 8-Handle Resize Grips (design mode & selected) -->
    <template v-if="isSelected && !interactiveMode">
      <span
        v-for="dir in resizeDirs"
        :key="dir"
        class="dc-handle"
        :class="`h-${dir}`"
        @pointerdown.stop="emit('start-resize', control, dir, $event)"
      ></span>
    </template>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import type { FormControl } from '../types/ide'
import { getControlTypeLabel } from '../utils/designerHelpers'

defineOptions({ name: 'DesignerControlNode' })

const props = defineProps<{
  control: FormControl
  selectedNames: string[]
  showOutlines: boolean
  interactiveMode: boolean
  skinMode: 'shiba' | 'native'
  canvasTheme?: 'light' | 'dark'
  platformPreview: 'windows' | 'macos'
  formBackColor: string
  formFontName: string
  formFontSize: number
  scale: number
}>()

const emit = defineEmits<{
  (e: 'select-control', ctrl: FormControl, shift: boolean): void
  (e: 'start-move', ctrl: FormControl, ev: PointerEvent): void
  (e: 'start-resize', ctrl: FormControl, dir: string, ev: PointerEvent): void
  (e: 'dblclick-control', ctrl: FormControl): void
  (e: 'drop-in-container', target: FormControl, toolboxType: string, pos: { x: number; y: number }): void
  (e: 'update-widget-val', ctrl: FormControl, key: string, val: unknown): void
}>()

const resizeDirs = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
const activePageIdx = ref(Math.max(0, props.control.activeTabIndex || 0))
const isDropTarget = ref(false)

watch(
  () => props.control.activeTabIndex,
  (v) => {
    activePageIdx.value = Math.max(0, v || 0)
  }
)

const isSelected = computed(() =>
  props.selectedNames.some((n) => n.toLowerCase() === props.control.name.toLowerCase())
)
const isDarkPreview = computed(() => props.skinMode === 'shiba' && props.canvasTheme === 'dark')

function hexLuminance(hex?: string): number | null {
  if (!hex) return null
  const s = hex.trim().replace(/^#/, '')
  if (s.length !== 6) return null
  const r = parseInt(s.slice(0, 2), 16)
  const g = parseInt(s.slice(2, 4), 16)
  const b = parseInt(s.slice(4, 6), 16)
  if (Number.isNaN(r) || Number.isNaN(g) || Number.isNaN(b)) return null
  return 0.299 * r + 0.587 * g + 0.114 * b
}

function isDarkHex(hex?: string): boolean {
  const lum = hexLuminance(hex)
  return lum !== null && lum < 75
}

function isLightNeutralHex(hex?: string): boolean {
  if (!hex) return true
  const s = hex.trim().replace(/^#/, '')
  if (s.length !== 6) return false
  const r = parseInt(s.slice(0, 2), 16)
  const g = parseInt(s.slice(2, 4), 16)
  const b = parseInt(s.slice(4, 6), 16)
  const diff = Math.max(r, g, b) - Math.min(r, g, b)
  return diff <= 16 && r >= 185
}

const tooltip = computed(() => {
  const c = props.control
  const lines = [
    `${c.name} (${getControlTypeLabel(c.type)})`,
    `位置: ${Math.round(c.left)}, ${Math.round(c.top)} | 尺寸: ${Math.round(c.width)}×${Math.round(c.height)} px`,
  ]
  if (c.activexInfo) {
    lines.push(`⚠ Windows ActiveX: ${c.activexInfo.progId} ${c.activexInfo.clsid}`)
    if (c.activexInfo.suggestedWidget) lines.push(`建议一键重绘为: ${c.activexInfo.suggestedWidget}`)
  }
  return lines.join('\n')
})

const resolvedFontFamily = computed(() => {
  if (props.platformPreview === 'macos') {
    return '"PingFang SC", -apple-system, "Helvetica Neue", sans-serif'
  }
  const f = props.control.fontName || props.formFontName || 'Microsoft YaHei UI'
  return `"${f}", "Microsoft YaHei UI", "Segoe UI", sans-serif`
})

const resolvedFontSize = computed(() => {
  const basePt = Number(props.control.fontSize) || Number(props.formFontSize) || 9
  // macOS MSForms renders slightly larger visual glyphs relative to Windows 96dpi
  const factor = props.platformPreview === 'macos' ? 1.42 : 1.333
  return `${Math.round(basePt * factor * 10) / 10}px`
})

const boxStyle = computed(() => ({
  left: `${props.control.left || 0}px`,
  top: `${props.control.top || 0}px`,
  width: `${Math.max(10, props.control.width || 60)}px`,
  height: `${Math.max(10, props.control.height || 20)}px`,
  fontFamily: resolvedFontFamily.value,
  fontSize: resolvedFontSize.value,
  fontWeight: props.control.fontBold ? '700' : '400',
  fontStyle: props.control.fontItalic ? 'italic' : 'normal',
  textDecoration: props.control.fontUnderline ? 'underline' : 'none',
}))

// ShibaSlider helpers
const sliderMin = computed(() => Number(props.control.widgetProps?.min ?? 0))
const sliderMax = computed(() => Number(props.control.widgetProps?.max ?? 100))
const sliderValue = computed(() => Number(props.control.widgetProps?.value ?? 50))
const sliderPercent = computed(() => {
  const span = Math.max(1, sliderMax.value - sliderMin.value)
  return Math.max(0, Math.min(100, ((sliderValue.value - sliderMin.value) / span) * 100))
})

const onSliderPointerDown = (e: PointerEvent) => {
  if (!props.interactiveMode) return
  e.stopPropagation()
  const el = e.currentTarget as HTMLElement
  const updateFromClientX = (clientX: number) => {
    const rect = el.getBoundingClientRect()
    const trackWidth = Math.max(20, rect.width - 34)
    const ratio = Math.max(0, Math.min(1, (clientX - rect.left - 4) / trackWidth))
    const val = Math.round(sliderMin.value + ratio * (sliderMax.value - sliderMin.value))
    emit('update-widget-val', props.control, 'value', val)
  }
  updateFromClientX(e.clientX)
  const onMove = (ev: PointerEvent) => updateFromClientX(ev.clientX)
  const onUp = () => {
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

// ShibaListView helpers
const listViewCheckboxes = computed(() => Boolean(props.control.widgetProps?.checkboxes))
const listViewColumns = computed(() => {
  const raw = String(props.control.widgetProps?.columns || '序号:44,名称:130,状态:64')
  return raw
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean)
    .map((entry) => {
      const [title, w] = entry.split(':')
      return { title: title?.trim() || '列', width: w ? Number(w) : 0 }
    })
})

// ShibaProgressBar helpers
const progressPercent = computed(() => {
  const min = Number(props.control.widgetProps?.min ?? 0)
  const max = Number(props.control.widgetProps?.max ?? 100)
  const val = Number(props.control.widgetProps?.value ?? 50)
  return Math.max(0, Math.min(100, ((val - min) / Math.max(1, max - min)) * 100))
})
const progressShowText = computed(() => props.control.widgetProps?.showText !== false)

// ShibaSwitch helpers
const switchChecked = computed(() => Boolean(props.control.widgetProps?.value))
const onSwitchClick = (e: MouseEvent) => {
  if (!props.interactiveMode) return
  e.stopPropagation()
  emit('update-widget-val', props.control, 'value', !switchChecked.value)
}

// ShibaFlatButton helpers
const flatBtnRole = computed(() => String(props.control.widgetProps?.role || 'secondary'))
const flatBtnStyle = computed(() => {
  if (flatBtnRole.value === 'primary') {
    return { backgroundColor: '#E39123', color: '#FFFFFF', borderColor: '#E39123' }
  }
  if (isDarkPreview.value) {
    if (flatBtnRole.value === 'danger') {
      return { backgroundColor: '#3B181A', color: '#F87171', borderColor: '#7F2929' }
    }
    return { backgroundColor: '#26262A', color: '#F4F4F6', borderColor: '#3F3F46' }
  }
  if (flatBtnRole.value === 'danger') {
    return { backgroundColor: '#FEF2F2', color: '#DC2626', borderColor: '#FECACA' }
  }
  return { backgroundColor: '#FFFFFF', color: '#27272A', borderColor: '#E0E0E6' }
})

const labelStyle = computed(() => {
  const isPill = props.control.backStyle === 1 && props.control.textAlign === 'center'
  let fg = props.control.foreColor || '#27272A'
  let bg = props.control.backStyle === 1 && props.control.backColor ? props.control.backColor : 'transparent'
  let borderCol = props.control.borderColor || '#D4D4D8'

  if (isDarkPreview.value) {
    const n = (props.control.name || '').toLowerCase()
    const bgUp = (props.control.backColor || '').toUpperCase()
    const fgUp = (props.control.foreColor || '').toUpperCase()
    borderCol = '#3F3F46'
    if (bgUp === '#ECFDF5') {
      bg = '#143528'
      fg = '#4ADE80'
    } else if (bgUp === '#FFF6EB' || bgUp === '#FFF7ED') {
      bg = '#3B2814'
      fg = '#F5B041'
    } else if (n.startsWith('lblbadge') || n.startsWith('lblpill') || n.startsWith('lblchip')) {
      if (bg !== 'transparent' && !isDarkHex(bg) && bgUp !== '#E39123') {
        bg = '#2E2E34'
        fg = '#F4F4F6'
      }
    } else if (bg !== 'transparent') {
      if (bgUp === '#E4E4E7' || bgUp === '#E0E0E6') bg = '#3F3F46'
      else if (bgUp === '#F4F4F5' || bgUp === '#EBEBEF') bg = '#2E2E34'
      else if (isLightNeutralHex(bg)) bg = '#26262A'
    }
    if (fgUp === '#71717A' || fgUp === '#52525B') {
      fg = '#A1A1AA'
    } else if (fgUp === '#B86B0A') {
      fg = '#F5B041'
    } else if (fgUp === '#DC2626' || fgUp === '#FF0000') {
      fg = '#F87171'
    } else if (isDarkHex(fg)) {
      fg = '#F4F4F6'
    }
  }

  return {
    color: fg,
    backgroundColor: bg,
    border: props.control.borderStyle === 1 ? `1px solid ${borderCol}` : 'none',
    textAlign: (props.control.textAlign as 'left' | 'center' | 'right') || 'left',
    ...(isPill
      ? {
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          borderRadius: '3px',
          padding: '0 4px',
        }
      : {}),
  }
})

const buttonStyle = computed(() => {
  if (props.skinMode === 'shiba') {
    if (isDarkPreview.value) {
      return {
        color: '#F4F4F6',
        backgroundColor: '#26262A',
        borderColor: '#3F3F46',
      }
    }
    return {
      color: props.control.foreColor || '#27272A',
      backgroundColor: props.control.backColor || '#FFFFFF',
      borderColor: '#E0E0E6',
    }
  }
  return {
    color: props.control.foreColor || '#000000',
    backgroundColor: props.control.backColor || '#E8E8E8',
  }
})

const inputStyle = computed(() => {
  if (isDarkPreview.value) {
    return {
      color: '#F4F4F6',
      backgroundColor: '#26262A',
      borderColor: '#4B4B54',
      textAlign: (props.control.textAlign as 'left' | 'center' | 'right') || 'left',
    }
  }
  return {
    color: props.control.foreColor || '#000000',
    backgroundColor: props.control.backColor || '#FFFFFF',
    textAlign: (props.control.textAlign as 'left' | 'center' | 'right') || 'left',
  }
})

const checkStyle = computed(() => ({
  color: isDarkPreview.value ? '#F4F4F6' : props.control.foreColor || '#27272A',
  backgroundColor:
    !isDarkPreview.value && props.control.backStyle === 1 && props.control.backColor
      ? props.control.backColor
      : 'transparent',
}))

const frameStyle = computed(() => {
  const borderless = props.control.type === 'Frame' && props.control.borderStyle === 0 && !props.control.caption
  if (isDarkPreview.value) {
    const keepDark = props.control.backColor && isDarkHex(props.control.backColor)
    const bg = keepDark
      ? props.control.backColor
      : (props.control.backColor || '').toUpperCase() === '#F4F4F5'
      ? '#2E2E34'
      : '#26262A'
    return {
      color: '#F4F4F6',
      backgroundColor: bg,
      ...(borderless ? { border: 'none', borderRadius: '0' } : { borderColor: '#3F3F46' }),
    }
  }
  return {
    color: props.control.foreColor || '#27272A',
    backgroundColor: props.control.backColor || (props.skinMode === 'shiba' ? '#FFFFFF' : props.formBackColor || '#F0F0F0'),
    ...(borderless
      ? { border: 'none', borderRadius: '0' }
      : props.control.borderColor
      ? { borderColor: props.control.borderColor }
      : {}),
  }
})

const frameLegendStyle = computed(() => ({
  color: isDarkPreview.value ? '#A1A1AA' : props.control.foreColor || '#71717A',
  backgroundColor: isDarkPreview.value
    ? '#26262A'
    : props.control.backColor || (props.skinMode === 'shiba' ? '#FFFFFF' : props.formBackColor || '#F0F0F0'),
}))

const isChecked = computed(() => {
  const v = String(props.control.value || '').toLowerCase()
  return v === '1' || v === 'true' || v === '-1'
})

const displayTextValue = computed(() => {
  const v = String(props.control.value || '')
  if (props.control.passwordChar && v.length > 0) return props.control.passwordChar.repeat(v.length)
  return v
})

const multiPageTabs = computed(() => {
  if (props.control.tabCaptions?.length) return props.control.tabCaptions
  return (props.control.children || []).map((p, i) => p.caption || p.name || `Page${i + 1}`)
})

const activePageChildren = computed(() => {
  const pages = props.control.children || []
  return pages[activePageIdx.value]?.children || []
})

const isHorizontal = computed(() => {
  if (props.control.orientation === 1) return true
  if (props.control.orientation === 0) return false
  return (props.control.width || 0) > (props.control.height || 0)
})

const onPointerDown = (e: PointerEvent) => {
  if (props.interactiveMode) return
  emit('select-control', props.control, e.shiftKey)
  emit('start-move', props.control, e)
}

const onLiveTextInput = (e: Event) => {
  const val = (e.target as HTMLInputElement).value
  emit('update-widget-val', props.control, '__value__', val)
}

const onToggleClick = (e: MouseEvent) => {
  if (!props.interactiveMode) return
  e.stopPropagation()
  emit('update-widget-val', props.control, '__value__', isChecked.value ? '0' : '1')
}

const isContainerType = computed(() => props.control.type === 'Frame' || props.control.type === 'MultiPage')

const onContainerDragOver = (e: DragEvent) => {
  if (!isContainerType.value || props.interactiveMode) return
  e.preventDefault()
  isDropTarget.value = true
}

const onContainerDrop = (e: DragEvent) => {
  if (!isContainerType.value || props.interactiveMode) return
  e.preventDefault()
  isDropTarget.value = false
  const toolboxType = e.dataTransfer?.getData('application/x-shiba-control')
  if (!toolboxType) return
  const rect = (e.currentTarget as HTMLElement).getBoundingClientRect()
  const x = (e.clientX - rect.left) / props.scale
  const y = (e.clientY - rect.top) / props.scale - (props.control.type === 'MultiPage' ? 24 : 0)
  const target =
    props.control.type === 'MultiPage' && props.control.children?.[activePageIdx.value]
      ? props.control.children[activePageIdx.value]
      : props.control
  emit('drop-in-container', target, toolboxType, { x: Math.max(4, x), y: Math.max(4, y) })
}
</script>

<style scoped>
.dc-node {
  position: absolute;
  box-sizing: border-box;
  cursor: move;
  user-select: none;
  line-height: 1.25;
}
.dc-node.is-interactive { cursor: default; }
.dc-node.is-hidden { opacity: 0.35; outline: 1px dashed rgba(0, 0, 0, 0.4); }
.dc-node.is-disabled { opacity: 0.55; }
.dc-node.is-outlined { outline: 1px dashed rgba(0, 122, 204, 0.55); }
.dc-node.is-selected { outline: 2px solid #007acc; z-index: 20; }
.dc-node.is-drop-target { outline: 2px dashed #22c55e; background: rgba(34, 197, 94, 0.08); }

.dc-tag {
  position: absolute;
  left: 0;
  top: -15px;
  padding: 0 4px;
  font-size: 9.5px;
  line-height: 14px;
  border-radius: 2px;
  background: #007acc;
  color: #fff;
  white-space: nowrap;
  pointer-events: none;
  z-index: 30;
}

/* 8 Resize Handles */
.dc-handle {
  position: absolute;
  width: 7px;
  height: 7px;
  background: #fff;
  border: 1.5px solid #007acc;
  border-radius: 1px;
  z-index: 35;
}
.h-nw { left: -4px; top: -4px; cursor: nwse-resize; }
.h-n  { left: calc(50% - 3.5px); top: -4px; cursor: ns-resize; }
.h-ne { right: -4px; top: -4px; cursor: nesw-resize; }
.h-e  { right: -4px; top: calc(50% - 3.5px); cursor: ew-resize; }
.h-se { right: -4px; bottom: -4px; cursor: nwse-resize; }
.h-s  { left: calc(50% - 3.5px); bottom: -4px; cursor: ns-resize; }
.h-sw { left: -4px; bottom: -4px; cursor: nesw-resize; }
.h-w  { left: -4px; top: calc(50% - 3.5px); cursor: ew-resize; }

/* ShibaSlider */
.dc-shiba-slider {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 0 4px;
}
.dc-slider-track {
  position: relative;
  flex: 1;
  height: 4px;
  background: #dcdce2;
  border-radius: 99px;
}
.dc-slider-fill {
  position: absolute;
  left: 0;
  top: 0;
  bottom: 0;
  background: #e39123;
  border-radius: 99px;
}
.dc-slider-thumb {
  position: absolute;
  top: 50%;
  width: 12px;
  height: 12px;
  transform: translate(-50%, -50%);
  border-radius: 50%;
  background: #e39123;
  border: 2px solid #fff;
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.3);
}
.dc-slider-val {
  font-size: 10px;
  color: #71717a;
  min-width: 24px;
  text-align: right;
  font-variant-numeric: tabular-nums;
}

/* ShibaListView */
.dc-shiba-listview {
  width: 100%;
  height: 100%;
  background: #fff;
  border: 1px solid #e0e0e6;
  display: flex;
  flex-direction: column;
  overflow: hidden;
  color: #27272a;
}
.dc-lv-header {
  display: flex;
  align-items: center;
  height: 20px;
  background: #ebebef;
  border-bottom: 1px solid #e0e0e6;
  font-size: 10.5px;
  font-weight: 600;
  color: #52525b;
  padding: 0 4px;
}
.dc-lv-body { position: relative; flex: 1; overflow: hidden; padding-right: 8px; }
.dc-lv-row {
  display: flex;
  align-items: center;
  height: 20px;
  padding: 0 4px;
  font-size: 10.5px;
  border-bottom: 1px solid #f0f0f4;
}
.dc-lv-row.zebra { background: #fafafa; }
.dc-lv-row.active { background: #fff6eb; color: #b86b0a; font-weight: 500; }
.dc-lv-chk-col { width: 18px; flex-shrink: 0; text-align: center; color: #71717a; }
.dc-lv-chk-col.checked { color: #e39123; }
.dc-lv-vscroll {
  position: absolute;
  top: 2px;
  right: 2px;
  bottom: 2px;
  width: 5px;
  border-radius: 99px;
  background: #f0f0f4;
}
.dc-lv-vthumb {
  display: block;
  width: 100%;
  height: 46%;
  border-radius: 99px;
  background: #c8c8d0;
}
.dc-lv-col, .dc-lv-cell { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; padding-right: 4px; min-width: 0; }

/* ShibaProgressBar */
.dc-shiba-progress {
  position: relative;
  width: 100%;
  height: 100%;
  background: #e2e2e8;
  border: 1px solid #d4d4dc;
  border-radius: 3px;
  overflow: hidden;
}
.dc-pb-fill {
  position: absolute;
  left: 0;
  top: 0;
  bottom: 0;
  background: #e39123;
  transition: width 0.15s;
}
.dc-pb-text {
  position: relative;
  z-index: 2;
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 10px;
  font-weight: 600;
  color: #27272a;
}
.dc-pb-text.light { color: #fff; }

/* ShibaSwitch */
.dc-shiba-switch {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  gap: 7px;
  color: #27272a;
}
.dc-sw-track {
  position: relative;
  width: 30px;
  height: 16px;
  border-radius: 99px;
  background: #d4d4dc;
  flex-shrink: 0;
  transition: background 0.15s;
}
.dc-sw-track.on { background: #e39123; }
.dc-sw-knob {
  position: absolute;
  top: 2px;
  left: 2px;
  width: 12px;
  height: 12px;
  border-radius: 50%;
  background: #fff;
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.25);
  transition: left 0.15s;
}
.dc-sw-track.on .dc-sw-knob { left: 16px; }
.dc-sw-label { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

/* ShibaFlatButton */
.dc-shiba-btn {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  border: 1px solid #e0e0e6;
  border-radius: 3px;
  font-weight: 500;
  padding: 0 6px;
}
.is-interactive .dc-shiba-btn:hover { filter: brightness(0.95); cursor: pointer; }

/* Native MSForms Controls */
.dc-label { width: 100%; height: 100%; overflow: hidden; padding: 1px 2px; white-space: pre-line; }
.dc-button {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  border: 1px solid #8c8c8c;
  box-shadow: inset 1px 1px 0 #fff, inset -1px -1px 0 #b0b0b0;
  padding: 0 6px;
}
.dc-button.flat { box-shadow: none; border-radius: 3px; border: 1px solid #e0e0e6; transition: background 0.12s, border-color 0.12s; }
.is-interactive .dc-button.flat:hover { background: #fff6eb !important; border-color: #e39123 !important; color: #b86b0a !important; cursor: pointer; }

.dc-toggle {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  border: 1px solid #8c8c8c;
  box-shadow: inset 1px 1px 0 #fff, inset -1px -1px 0 #b0b0b0;
  padding: 0 6px;
}
.dc-toggle.flat {
  box-shadow: none;
  border-radius: 3px;
  border: 1px solid #e0e0e6;
  background: #ffffff;
  color: #27272a;
  transition: background 0.12s, border-color 0.12s, color 0.12s;
}
.dc-toggle.flat.checked {
  background: #fff6eb;
  border-color: #e39123;
  color: #b86b0a;
  font-weight: 600;
}
.is-interactive .dc-toggle.flat:hover {
  border-color: #e39123;
  background: #fff6eb;
  cursor: pointer;
}

.dc-textbox {
  width: 100%;
  height: 100%;
  border: 1px solid #8e8e8e;
  box-shadow: inset 1px 1px 1px rgba(0, 0, 0, 0.12);
  padding: 2px 5px;
  display: flex;
  align-items: center;
  overflow: hidden;
}
.dc-textbox.multiline { align-items: flex-start; }
.dc-textbox.flat { box-shadow: none; border: 1px solid #dcdce2; border-radius: 2px; }
.dc-live-input {
  width: 100%;
  height: 100%;
  border: none;
  outline: none;
  background: transparent;
  color: inherit;
  font: inherit;
}

.dc-combobox {
  width: 100%;
  height: 100%;
  border: 1px solid #8e8e8e;
  display: flex;
  align-items: center;
  padding-left: 5px;
}
.dc-combobox.flat { border-color: #dcdce2; border-radius: 3px; }
.dc-combo-val { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.dc-combo-arrow {
  width: 18px;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  background: #ececef;
  border-left: 1px solid #d4d4d8;
  font-size: 10px;
}
.dc-combobox.flat .dc-combo-arrow {
  background: transparent;
  border-left: 1px solid #ededf2;
  color: #71717a;
}

.dc-listbox {
  width: 100%;
  height: 100%;
  border: 1px solid #8e8e8e;
  display: flex;
}
.dc-listbox.flat { border-color: #dcdce2; border-radius: 3px; overflow: hidden; }
.dc-lb-content { flex: 1; padding: 3px 5px; overflow: hidden; }
.dc-lb-scroll {
  width: 14px;
  background: #f0f0f3;
  border-left: 1px solid #d4d4d8;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  align-items: center;
  font-size: 8px;
  color: #71717a;
  padding: 2px 0;
}
.dc-listbox.flat .dc-lb-scroll {
  width: 12px;
  background: #f6f6f9;
  border-left: 1px solid #ededf2;
  color: #a1a1aa;
}

.dc-check {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  gap: 5px;
  overflow: hidden;
}
.dc-chk-box {
  width: 13px;
  height: 13px;
  border-radius: 3px;
  border: 1px solid #a1a1aa;
  background: #fff;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  font-size: 10px;
  flex-shrink: 0;
}
.dc-chk-box.checked { background: #e39123; border-color: #e39123; color: #fff; }
.dc-radio-box {
  width: 13px;
  height: 13px;
  border-radius: 50%;
  border: 1px solid #71717a;
  background: #fff;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}
.dc-radio-dot { width: 6px; height: 6px; border-radius: 50%; background: #e39123; }

.dc-frame {
  position: relative;
  width: 100%;
  height: 100%;
  border: 1px solid #c4c4cc;
  border-radius: 2px;
}
.dc-frame.flat { border-color: #e0e0e6; border-radius: 4px; }
.dc-frame-legend {
  position: absolute;
  top: -8px;
  left: 8px;
  padding: 0 4px;
  font-size: 10.5px;
}
.dc-frame-inner { position: relative; width: 100%; height: 100%; }

.dc-multipage {
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  border: 1px solid #c4c4cc;
}
.dc-multipage.flat {
  border: none;
  background: transparent !important;
}
.dc-mp-tabs {
  display: flex;
  background: #e8e8ec;
  border-bottom: 1px solid #c4c4cc;
  height: 22px;
}
.dc-multipage.flat .dc-mp-tabs {
  height: 26px;
  background: transparent;
  border-bottom: 1px solid #e0e0e6;
  gap: 4px;
  padding: 0 2px;
}
.dc-mp-tab {
  border: none;
  border-right: 1px solid #d4d4d8;
  background: transparent;
  padding: 0 10px;
  font-size: 10.5px;
  color: #52525b;
}
.dc-multipage.flat .dc-mp-tab {
  border-right: none;
  border-bottom: 2px solid transparent;
  margin-bottom: -1px;
  padding: 0 12px;
  font-size: 11px;
  color: #71717a;
  border-radius: 3px 3px 0 0;
  transition: color 0.12s, background 0.12s;
}
.dc-multipage.flat .dc-mp-tab:hover:not(.active) {
  background: #ebebef;
  color: #27272a;
}
.dc-mp-tab.active {
  background: #fff;
  color: #18181b;
  font-weight: 600;
}
.dc-multipage.flat .dc-mp-tab.active {
  background: transparent;
  color: #b86b0a;
  border-bottom-color: #e39123;
  font-weight: 600;
}
.dc-mp-page { position: relative; flex: 1; overflow: hidden; }

.dc-tabstrip {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: stretch;
  border: 1px solid #c4c4cc;
  background: #e8e8ec;
}
.dc-tabstrip.flat {
  border: 1px solid #e0e0e6;
  background: #ebebef;
  border-radius: 4px;
  padding: 2px;
}
.dc-ts-tabs {
  display: flex;
  flex: 1;
  gap: 2px;
}
.dc-ts-tab {
  flex: 1;
  border: none;
  background: transparent;
  font-size: 10.5px;
  color: #52525b;
  padding: 0 8px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.dc-tabstrip.flat .dc-ts-tab {
  border-radius: 3px;
  color: #71717a;
  position: relative;
  transition: background 0.12s, color 0.12s;
}
.dc-tabstrip.flat .dc-ts-tab:hover:not(.active) {
  background: #fff6eb;
  color: #27272a;
}
.dc-tabstrip.flat .dc-ts-tab.active {
  background: #ffffff;
  color: #b86b0a;
  font-weight: 600;
  border: 1px solid #e0e0e6;
  box-shadow: inset 0 -2px 0 #e39123;
}

.dc-spin {
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  border: 1px solid #a1a1aa;
  background: #f4f4f6;
}
.dc-spin.flat {
  border: 1px solid #dcdce2;
  border-radius: 3px;
  background: #ffffff;
  overflow: hidden;
}
.dc-spin.horizontal { flex-direction: row; }
.dc-spin-btn {
  flex: 1;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 8.5px;
  line-height: 1;
  color: #71717a;
  transition: background 0.1s, color 0.1s;
}
.dc-spin.flat .dc-spin-btn:hover {
  background: #fff6eb;
  color: #e39123;
}
.dc-spin-div {
  flex: none;
  height: 1px;
  width: 100%;
  background: #e6e6ec;
}
.dc-spin.horizontal .dc-spin-div {
  width: 1px;
  height: 100%;
}

.dc-scroll {
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  border: 1px solid #c4c4cc;
  background: #ececef;
}
.dc-scroll.flat {
  border: 1px solid #e0e0e6;
  border-radius: 3px;
  background: #ebebef;
  overflow: hidden;
}
.dc-scroll.horizontal { flex-direction: row; }
.dc-scroll-arr { width: 14px; height: 100%; display: flex; align-items: center; justify-content: center; font-size: 8px; color: #71717a; flex-shrink: 0; }
.dc-scroll:not(.horizontal) .dc-scroll-arr { width: 100%; height: 14px; }
.dc-scroll-trk { flex: 1; display: flex; align-items: center; justify-content: flex-start; padding: 3px 2px; }
.dc-scroll.flat .dc-scroll-thb {
  width: 34%;
  height: 100%;
  min-width: 18px;
  background: #c4c4cc;
  border-radius: 99px;
}
.dc-scroll:not(.horizontal).flat .dc-scroll-thb {
  width: 100%;
  height: 34%;
  min-height: 18px;
}
.dc-scroll:not(.flat) .dc-scroll-thb { width: 65%; height: 65%; background: #c4c4cc; border-radius: 2px; }

.dc-image {
  width: 100%;
  height: 100%;
  border: 1px dashed #a1a1aa;
  display: flex;
  align-items: center;
  justify-content: center;
  overflow: hidden;
  background: rgba(255, 255, 255, 0.5);
}
.dc-image.flat {
  border: 1px solid #e0e0e6;
  border-radius: 4px;
  background: #ffffff;
}
.dc-img-pic { width: 100%; height: 100%; object-fit: cover; }
.dc-img-ph { font-size: 10px; color: #71717a; }

/* Legacy Windows ActiveX Warning Box */
.dc-activex {
  width: 100%;
  height: 100%;
  background: repeating-linear-gradient(
    -45deg,
    rgba(239, 68, 68, 0.12),
    rgba(239, 68, 68, 0.12) 6px,
    rgba(245, 158, 11, 0.14) 6px,
    rgba(245, 158, 11, 0.14) 12px
  );
  border: 1.5px dashed #ef4444;
  border-radius: 3px;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  padding: 0 6px;
  overflow: hidden;
  color: #991b1b;
}
.dc-ax-badge {
  background: #ef4444;
  color: #fff;
  font-size: 9px;
  padding: 1px 4px;
  border-radius: 3px;
  flex-shrink: 0;
  font-weight: 600;
}
.dc-ax-name { font-weight: 600; font-size: 10.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.dc-ax-sub { font-size: 9.5px; opacity: 0.75; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

/* ---- PowerPoint Dark Theme Preview (mirrors mod_ShibaUI.bas Dark Palette across all 19 controls) ---- */
.is-dark-preview .dc-slider-track { background: #383840; }
.is-dark-preview .dc-slider-thumb { border-color: #26262a; }
.is-dark-preview .dc-slider-val { color: #a1a1aa; }

.is-dark-preview .dc-shiba-listview { background: #26262a; border-color: #3f3f46; color: #f4f4f6; }
.is-dark-preview .dc-lv-header { background: #2e2e34; border-bottom-color: #3f3f46; color: #a1a1aa; }
.is-dark-preview .dc-lv-row { border-bottom-color: #32323a; }
.is-dark-preview .dc-lv-row.zebra { background: #2b2b31; }
.is-dark-preview .dc-lv-row.active { background: #3b2814; color: #f5b041; }
.is-dark-preview .dc-lv-vscroll { background: #2e2e34; }
.is-dark-preview .dc-lv-vthumb { background: #585864; }

.is-dark-preview .dc-shiba-progress { background: #383840; border-color: #3f3f46; }
.is-dark-preview .dc-pb-text { color: #f4f4f6; }

.is-dark-preview .dc-shiba-switch { color: #f4f4f6; }
.is-dark-preview .dc-sw-track { background: #4b4b54; }

.is-dark-preview .dc-toggle.flat { background: #26262a; border-color: #3f3f46; color: #f4f4f6; }
.is-dark-preview .dc-toggle.flat.checked { background: #3b2814; border-color: #e39123; color: #f5b041; }

.is-dark-preview .dc-combobox.flat .dc-combo-arrow { border-left-color: #3f3f46; color: #a1a1aa; }
.is-dark-preview .dc-listbox.flat .dc-lb-scroll { background: #2e2e34; border-left-color: #3f3f46; color: #71717a; }
.is-dark-preview .dc-chk-box:not(.checked) { background: #26262a; border-color: #52525b; }
.is-dark-preview .dc-radio-box { background: #26262a; border-color: #52525b; }

.is-dark-preview .dc-multipage.flat .dc-mp-tabs { border-bottom-color: #3f3f46; }
.is-dark-preview .dc-multipage.flat .dc-mp-tab { color: #a1a1aa; }
.is-dark-preview .dc-multipage.flat .dc-mp-tab:hover:not(.active) { background: #2e2e34; color: #f4f4f6; }
.is-dark-preview .dc-multipage.flat .dc-mp-tab.active { color: #f5b041; border-bottom-color: #e39123; }

.is-dark-preview .dc-tabstrip.flat { background: #2e2e34; border-color: #3f3f46; }
.is-dark-preview .dc-tabstrip.flat .dc-ts-tab { color: #a1a1aa; }
.is-dark-preview .dc-tabstrip.flat .dc-ts-tab:hover:not(.active) { background: #3b2814; color: #f4f4f6; }
.is-dark-preview .dc-tabstrip.flat .dc-ts-tab.active { background: #26262a; color: #f5b041; border-color: #3f3f46; }

.is-dark-preview .dc-spin.flat { background: #26262a; border-color: #4b4b54; }
.is-dark-preview .dc-spin-btn { color: #a1a1aa; }
.is-dark-preview .dc-spin.flat .dc-spin-btn:hover { background: #3b2814; color: #f5b041; }
.is-dark-preview .dc-spin-div { background: #3f3f46; }

.is-dark-preview .dc-scroll.flat { background: #2e2e34; border-color: #3f3f46; }
.is-dark-preview .dc-scroll.flat .dc-scroll-thb { background: #585864; }
.is-dark-preview .dc-scroll-arr { color: #a1a1aa; }

.is-dark-preview .dc-image.flat { background: #26262a; border-color: #3f3f46; }
.is-dark-preview .dc-img-ph { color: #a1a1aa; }
</style>
