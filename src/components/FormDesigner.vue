<template>
  <div class="designer-root" tabindex="0" @keydown="onKeydown">
    <!-- 极简设计工具条 (32px) -->
    <div class="designer-bar">
      <div class="bar-left">
        <button class="tb-btn" :class="{ active: showToolbox }" @click="showToolbox = !showToolbox" :title="t('designer.toolboxTooltip')">
          <Boxes :size="13" />
          <span>{{ t('designer.toolbox') }}</span>
        </button>

        <div class="seg-group" :title="t('designer.platformTooltip')">
          <button class="seg-btn" :class="{ active: platformPreview === 'windows' }" @click="platformPreview = 'windows'">Win</button>
          <button class="seg-btn" :class="{ active: platformPreview === 'macos' }" @click="platformPreview = 'macos'">Mac</button>
        </div>

        <div class="seg-group" :title="t('designer.skinTooltip')">
          <button class="seg-btn" :class="{ active: skinMode === 'shiba' }" @click="skinMode = 'shiba'">{{ t('designer.skinFlat') }}</button>
          <button class="seg-btn" :class="{ active: skinMode === 'native' }" @click="skinMode = 'native'">{{ t('designer.skinNative') }}</button>
        </div>

        <div class="seg-group" :title="t('designer.themePreviewTooltip')">
          <button
            class="seg-btn"
            :class="{ active: canvasTheme === 'light' }"
            @click="setCanvasTheme('light')"
          >
            {{ t('designer.themeLight') }}
          </button>
          <button
            class="seg-btn"
            :class="{ active: canvasTheme === 'dark' }"
            @click="setCanvasTheme('dark')"
          >
            {{ t('designer.themeDark') }}
          </button>
        </div>

        <button
          class="tb-btn"
          :class="{ active: interactiveMode }"
          @click="interactiveMode = !interactiveMode"
          :title="t('designer.playTooltip')"
        >
          <MousePointerClick :size="13" />
          <span>{{ interactiveMode ? t('designer.exitPlay') : t('designer.play') }}</span>
        </button>

        <button
          class="tb-btn modernize-btn"
          :disabled="isModernizing"
          @click="handleModernizeCurrent"
          :title="t('designer.modernizeTooltip')"
        >
          <Sparkles :size="12" />
          <span>{{ isModernizing ? t('designer.modernizing') : t('designer.modernize') }}</span>
        </button>
      </div>

      <div class="bar-right">
        <button class="tb-btn icon-only" :disabled="undoStack.length === 0" :title="t('designer.undo')" @click="undo">
          <Undo2 :size="13" />
        </button>
        <button class="tb-btn icon-only" :disabled="redoStack.length === 0" :title="t('designer.redo')" @click="redo">
          <Redo2 :size="13" />
        </button>

        <template v-if="selectedNames.length >= 2">
          <span class="bar-sep"></span>
          <button class="tb-btn icon-only" :title="t('designer.alignLeft')" @click="alignSelected('left')"><AlignStartVertical :size="13" /></button>
          <button class="tb-btn icon-only" :title="t('designer.alignTop')" @click="alignSelected('top')"><AlignStartHorizontal :size="13" /></button>
          <button class="tb-btn icon-only" :title="t('designer.sameWidth')" @click="alignSelected('sameWidth')"><MoveHorizontal :size="13" /></button>
          <button class="tb-btn icon-only" :title="t('designer.sameHeight')" @click="alignSelected('sameHeight')"><MoveVertical :size="13" /></button>
        </template>

        <span class="bar-sep"></span>
        <select v-model.number="gridSize" class="mini-select" :title="t('designer.gridTooltip')">
          <option :value="1">{{ t('designer.gridNone') }}</option>
          <option :value="4">4px</option>
          <option :value="8">8px</option>
        </select>

        <button class="tb-btn icon-only" :class="{ active: showOutlines }" :title="t('designer.outlinesTooltip')" @click="showOutlines = !showOutlines">
          <Scan :size="13" />
        </button>

        <select v-model.number="scale" class="mini-select" :title="t('designer.zoomTooltip')">
          <option :value="0.75">75%</option>
          <option :value="0.9">90%</option>
          <option :value="1">100%</option>
          <option :value="1.25">125%</option>
        </select>

        <button class="tb-btn icon-only" :class="{ active: showInspector }" :title="t('designer.inspectorTooltip')" @click="showInspector = !showInspector">
          <SlidersHorizontal :size="13" />
        </button>
      </div>
    </div>

    <!-- 主工作区：控件箱 + 画布 + 属性检查器 -->
    <div class="designer-body">
      <!-- 左侧控件箱（可拖拽到窗体或 Frame/MultiPage，也可单击直接放置） -->
      <aside v-if="showToolbox" class="toolbox-pane" :style="{ width: `${toolboxWidth}px` }">
        <div class="tb-mode-bar">
          <span class="tb-mode-title">{{ t('designer.toolboxTitle') }}</span>
          <div class="seg-group tb-mode-seg">
            <button
              class="seg-btn"
              :class="{ active: toolboxViewMode === 'icon' }"
              @click="setToolboxMode('icon')"
            >
              <List :size="11" />
              <span>{{ t('designer.viewIcon') }}</span>
            </button>
            <button
              class="seg-btn"
              :class="{ active: toolboxViewMode === 'preview' }"
              @click="setToolboxMode('preview')"
            >
              <Eye :size="11" />
              <span>{{ t('designer.viewPreview') }}</span>
            </button>
          </div>
        </div>

        <div class="tb-scroll">
          <div class="tb-group-head shiba">{{ t('designer.groupShiba') }}</div>
          <div class="tb-list" :class="{ 'is-preview': toolboxViewMode === 'preview' }">
            <div
              v-for="item in shibaTools"
              :key="item.type"
              class="tb-item shiba"
              :class="{ 'preview-card': toolboxViewMode === 'preview' }"
              draggable="true"
              :title="item.description"
              @dragstart="onToolDragStart(item, $event)"
              @click="quickAddControl(item)"
            >
              <ToolboxControlPreview :type="item.type" :mode="toolboxViewMode" />
              <span class="tb-item-label">{{ item.label }}</span>
            </div>
          </div>

          <div class="tb-group-head">{{ t('designer.groupNative') }}</div>
          <div class="tb-list" :class="{ 'is-preview': toolboxViewMode === 'preview' }">
            <div
              v-for="item in nativeTools"
              :key="item.type"
              class="tb-item"
              :class="{ 'preview-card': toolboxViewMode === 'preview' }"
              draggable="true"
              :title="item.description"
              @dragstart="onToolDragStart(item, $event)"
              @click="quickAddControl(item)"
            >
              <ToolboxControlPreview :type="item.type" :mode="toolboxViewMode" />
              <span class="tb-item-label">{{ item.label }}</span>
            </div>
          </div>
        </div>
      </aside>

      <div
        v-if="showToolbox"
        class="vsc-splitter-v"
        :class="{ dragging: activeSplit === 'toolbox' }"
        title="拖动调整控件箱宽度"
        @pointerdown="startToolboxResize"
      ></div>

      <!-- 中间画布舞台 -->
      <div class="canvas-stage" @pointerdown="selectedNames = []">
        <div class="form-shell-wrap" :style="shellWrapStyle">
          <div
            class="form-window"
            :class="{ mac: platformPreview === 'macos', 'dark-preview': skinMode === 'shiba' && canvasTheme === 'dark' }"
            :style="windowScaleStyle"
            @pointerdown.stop="selectedNames = []"
          >
            <!-- 模拟 Windows 或 macOS 窗体标题栏 -->
            <div class="form-titlebar" :class="{ mac: platformPreview === 'macos', 'dark-preview': skinMode === 'shiba' && canvasTheme === 'dark' }">
              <template v-if="platformPreview === 'macos'">
                <span class="mac-dots">
                  <i class="dot red"></i>
                  <i class="dot yellow"></i>
                  <i class="dot green"></i>
                </span>
                <span class="form-title-text center">{{ layout.caption || layout.name }}</span>
              </template>
              <template v-else>
                <span class="form-title-text">{{ layout.caption || layout.name }}</span>
                <span class="win-close">×</span>
              </template>
            </div>

            <!-- 窗体客户区（支持拖拽放控件 + 网格背景 + 对齐参考线） -->
            <div
              ref="clientRef"
              class="form-client"
              :class="{ 'show-grid': !interactiveMode && gridSize > 1 }"
              :style="clientStyle"
              @dragover.prevent
              @drop.prevent="onFormDrop"
            >
              <DesignerControlNode
                v-for="(ctrl, idx) in layout.controls"
                :key="`${ctrl.name}-${idx}`"
                :control="ctrl"
                :selected-names="selectedNames"
                :show-outlines="showOutlines"
                :interactive-mode="interactiveMode"
                :skin-mode="skinMode"
                :canvas-theme="canvasTheme"
                :platform-preview="platformPreview"
                :form-back-color="effectiveFormBg"
                :form-font-name="layout.fontName"
                :form-font-size="layout.fontSize"
                :scale="scale"
                @select-control="onSelectControl"
                @start-move="onStartMove"
                @start-resize="onStartResize"
                @dblclick-control="onDblClickControl"
                @drop-in-container="onDropInContainer"
                @update-widget-val="onLiveWidgetUpdate"
              />

              <!-- 智能对齐参考线 -->
              <div v-if="guideX !== null" class="snap-guide-v" :style="{ left: `${guideX}px` }"></div>
              <div v-if="guideY !== null" class="snap-guide-h" :style="{ top: `${guideY}px` }"></div>
            </div>

            <!-- 窗体右下角尺寸拖拽手柄 -->
            <span
              v-if="!interactiveMode"
              class="form-resize-corner"
              title="拖动调整窗体客户区大小"
              @pointerdown.stop="onStartFormResize"
            ></span>
          </div>
        </div>
      </div>

      <div
        v-if="showInspector"
        class="vsc-splitter-v"
        :class="{ dragging: activeSplit === 'inspector' }"
        title="拖动调整属性检查器宽度"
        @pointerdown="startInspectorResize"
      ></div>

      <!-- 右侧属性与图层面板 -->
      <div v-if="showInspector" class="inspector-wrap" :style="{ width: `${inspectorWidth}px` }">
        <PropertyInspector
          :layout="layout"
          :selected-control="primarySelectedControl"
          :code="code"
          @select="(c) => (selectedNames = c ? [c.name] : [])"
          @update-control-prop="onUpdateControlProp"
          @update-widget-prop="onUpdateWidgetProp"
          @update-form-prop="onUpdateFormProp"
          @delete-control="onDeleteControl"
          @migrate-single="onMigrateSingleActiveX"
          @jump-or-insert-event="onJumpOrInsertEvent"
        />
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import {
  AlignStartHorizontal,
  AlignStartVertical,
  Boxes,
  Eye,
  List,
  MousePointerClick,
  MoveHorizontal,
  MoveVertical,
  Redo2,
  Scan,
  SlidersHorizontal,
  Sparkles,
  Undo2,
} from 'lucide-vue-next'
import type { FormControl, ModernizeReport, UserFormLayout } from '../types/ide'
import * as api from '../api/bridge'
import { useI18n } from '../i18n'
const { t } = useI18n()
import DesignerControlNode from './DesignerControlNode.vue'
import PropertyInspector from './PropertyInspector.vue'
import ToolboxControlPreview from './ToolboxControlPreview.vue'
import {
  TOOLBOX_ITEMS,
  buildDefaultEventStub,
  cloneLayout,
  createControlFromToolbox,
  findControlByName,
  findEventLineInCode,
  removeControlByName,
  snapVal,
  type ToolboxItem,
} from '../utils/designerHelpers'

const props = defineProps<{
  layout: UserFormLayout
  code: string
}>()

const emit = defineEmits<{
  (e: 'update:layout', next: UserFormLayout): void
  (e: 'preview-native'): void
  (e: 'jump-code', line: number): void
  (e: 'insert-event', stub: string): void
  (e: 'modernized', report: ModernizeReport): void
}>()

const showToolbox = ref(true)
const showInspector = ref(true)
const toolboxViewMode = ref<'icon' | 'preview'>(
  (localStorage.getItem('shiba_toolbox_mode') as 'icon' | 'preview') || 'icon'
)
const toolboxWidth = ref<number>(Number(localStorage.getItem('shiba_toolbox_w')) || 176)
const inspectorWidth = ref<number>(Number(localStorage.getItem('shiba_inspector_w')) || 242)
const activeSplit = ref<'toolbox' | 'inspector' | null>(null)

function setToolboxMode(mode: 'icon' | 'preview') {
  toolboxViewMode.value = mode
  localStorage.setItem('shiba_toolbox_mode', mode)
}

function startToolboxResize(e: PointerEvent) {
  e.preventDefault()
  activeSplit.value = 'toolbox'
  const startX = e.clientX
  const startW = toolboxWidth.value
  const onMove = (ev: PointerEvent) => {
    toolboxWidth.value = Math.max(148, Math.min(340, Math.round(startW + (ev.clientX - startX))))
  }
  const onUp = () => {
    activeSplit.value = null
    localStorage.setItem('shiba_toolbox_w', String(toolboxWidth.value))
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

function startInspectorResize(e: PointerEvent) {
  e.preventDefault()
  activeSplit.value = 'inspector'
  const startX = e.clientX
  const startW = inspectorWidth.value
  const onMove = (ev: PointerEvent) => {
    inspectorWidth.value = Math.max(200, Math.min(440, Math.round(startW - (ev.clientX - startX))))
  }
  const onUp = () => {
    activeSplit.value = null
    localStorage.setItem('shiba_inspector_w', String(inspectorWidth.value))
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}
const skinMode = ref<'shiba' | 'native'>('shiba')
const canvasTheme = ref<'light' | 'dark'>('light')
const isModernizing = ref(false)
const platformPreview = ref<'windows' | 'macos'>('windows')

function setCanvasTheme(mode: 'light' | 'dark') {
  canvasTheme.value = mode
  if (mode === 'dark') {
    skinMode.value = 'shiba'
  }
}

async function handleModernizeCurrent() {
  if (isModernizing.value) return
  isModernizing.value = true
  try {
    const res = await api.modernizeFormLayoutPreview(props.layout, {
      theme: 'auto',
      migrateActivex: true,
      convertButtons: true,
      restyleSurfaces: true,
      upgradeTypography: true,
    })
    undoStack.value.push(cloneLayout(props.layout))
    if (undoStack.value.length > 60) undoStack.value.shift()
    redoStack.value = []
    skinMode.value = 'shiba'
    emit('update:layout', res.layout)
    emit('modernized', res.report)
  } finally {
    isModernizing.value = false
  }
}
const interactiveMode = ref(false)
const showOutlines = ref(false)
const gridSize = ref(4)
const scale = ref(1)
const selectedNames = ref<string[]>([])
const clientRef = ref<HTMLElement | null>(null)
const guideX = ref<number | null>(null)
const guideY = ref<number | null>(null)

const undoStack = ref<UserFormLayout[]>([])
const redoStack = ref<UserFormLayout[]>([])

watch(
  () => props.layout.name,
  () => {
    selectedNames.value = []
    undoStack.value = []
    redoStack.value = []
  }
)

const shibaTools = TOOLBOX_ITEMS.filter((t) => t.group === 'shiba')
const nativeTools = TOOLBOX_ITEMS.filter((t) => t.group === 'msforms')

const primarySelectedControl = computed(() => {
  const first = selectedNames.value[0]
  return first ? findControlByName(props.layout.controls, first) : null
})

const effectiveFormBg = computed(() => {
  if (skinMode.value === 'shiba') {
    return canvasTheme.value === 'dark' ? '#1C1C1F' : '#FAFAFA'
  }
  return props.layout.backColor || '#F0F0F0'
})

const titleBarHeight = 28

const shellWrapStyle = computed(() => ({
  width: `${Math.round(Math.max(120, props.layout.width) * scale.value)}px`,
  height: `${Math.round((Math.max(80, props.layout.height) + titleBarHeight) * scale.value)}px`,
}))

const windowScaleStyle = computed(() => ({
  width: `${Math.max(120, props.layout.width)}px`,
  height: `${Math.max(80, props.layout.height) + titleBarHeight}px`,
  transform: `scale(${scale.value})`,
  transformOrigin: 'top left',
}))

const clientStyle = computed(() => ({
  width: `${Math.max(120, props.layout.width)}px`,
  height: `${Math.max(80, props.layout.height)}px`,
  backgroundColor: effectiveFormBg.value,
  backgroundSize: `${gridSize.value * 2}px ${gridSize.value * 2}px`,
}))

function commitLayout(mutator: (draft: UserFormLayout) => void, recordUndo = true) {
  if (recordUndo) {
    undoStack.value.push(cloneLayout(props.layout))
    if (undoStack.value.length > 60) undoStack.value.shift()
    redoStack.value = []
  }
  const next = cloneLayout(props.layout)
  mutator(next)
  emit('update:layout', next)
}

function undo() {
  const prev = undoStack.value.pop()
  if (!prev) return
  redoStack.value.push(cloneLayout(props.layout))
  emit('update:layout', prev)
}

function redo() {
  const next = redoStack.value.pop()
  if (!next) return
  undoStack.value.push(cloneLayout(props.layout))
  emit('update:layout', next)
}

function onToolDragStart(item: ToolboxItem, e: DragEvent) {
  e.dataTransfer?.setData('application/x-shiba-control', item.type)
}

function quickAddControl(item: ToolboxItem) {
  const offset = (props.layout.controls.length % 8) * 14
  commitLayout((draft) => {
    const ctrl = createControlFromToolbox(draft, item, 20 + offset, 20 + offset)
    draft.controls.push(ctrl)
    selectedNames.value = [ctrl.name]
  })
}

function onFormDrop(e: DragEvent) {
  const type = e.dataTransfer?.getData('application/x-shiba-control')
  if (!type || !clientRef.value) return
  const item = TOOLBOX_ITEMS.find((t) => t.type === type)
  if (!item) return
  const rect = clientRef.value.getBoundingClientRect()
  const x = snapVal((e.clientX - rect.left) / scale.value - item.defaultWidth / 2, gridSize.value)
  const y = snapVal((e.clientY - rect.top) / scale.value - item.defaultHeight / 2, gridSize.value)
  commitLayout((draft) => {
    const ctrl = createControlFromToolbox(draft, item, Math.max(0, x), Math.max(0, y))
    draft.controls.push(ctrl)
    selectedNames.value = [ctrl.name]
  })
}

function onDropInContainer(target: FormControl, toolboxType: string, pos: { x: number; y: number }) {
  const item = TOOLBOX_ITEMS.find((t) => t.type === toolboxType)
  if (!item) return
  commitLayout((draft) => {
    const foundTarget = findControlByName(draft.controls, target.name)
    if (!foundTarget) return
    if (!foundTarget.children) foundTarget.children = []
    const ctrl = createControlFromToolbox(
      draft,
      item,
      snapVal(pos.x, gridSize.value),
      snapVal(pos.y, gridSize.value)
    )
    foundTarget.children.push(ctrl)
    selectedNames.value = [ctrl.name]
  })
}

function onSelectControl(ctrl: FormControl, shift: boolean) {
  if (shift) {
    if (selectedNames.value.includes(ctrl.name)) {
      selectedNames.value = selectedNames.value.filter((n) => n !== ctrl.name)
    } else {
      selectedNames.value = [...selectedNames.value, ctrl.name]
    }
  } else if (!selectedNames.value.includes(ctrl.name)) {
    selectedNames.value = [ctrl.name]
  }
}

function onStartMove(ctrl: FormControl, e: PointerEvent) {
  if (interactiveMode.value) return
  const startX = e.clientX
  const startY = e.clientY
  const initialSnapshot = cloneLayout(props.layout)
  const movingNames = selectedNames.value.includes(ctrl.name) ? [...selectedNames.value] : [ctrl.name]
  const origPos = new Map<string, { left: number; top: number }>()
  for (const name of movingNames) {
    const c = findControlByName(initialSnapshot.controls, name)
    if (c) origPos.set(name, { left: c.left, top: c.top })
  }
  let moved = false

  const onMove = (ev: PointerEvent) => {
    const dx = (ev.clientX - startX) / scale.value
    const dy = (ev.clientY - startY) / scale.value
    if (Math.abs(dx) < 2 && Math.abs(dy) < 2 && !moved) return
    moved = true
    const draft = cloneLayout(initialSnapshot)
    let snapGX: number | null = null
    let snapGY: number | null = null

    for (const name of movingNames) {
      const c = findControlByName(draft.controls, name)
      const orig = origPos.get(name)
      if (!c || !orig) continue
      let nx = snapVal(orig.left + dx, gridSize.value)
      let ny = snapVal(orig.top + dy, gridSize.value)

      // Smart alignment guides against sibling top-level controls
      if (movingNames.length === 1) {
        for (const other of draft.controls) {
          if (other.name === name) continue
          if (Math.abs(other.left - nx) <= 4) {
            nx = other.left
            snapGX = other.left
          }
          if (Math.abs(other.top - ny) <= 4) {
            ny = other.top
            snapGY = other.top
          }
        }
      }
      c.left = Math.max(0, nx)
      c.top = Math.max(0, ny)
    }
    guideX.value = snapGX
    guideY.value = snapGY
    emit('update:layout', draft)
  }

  const onUp = () => {
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
    guideX.value = null
    guideY.value = null
    if (moved) {
      undoStack.value.push(initialSnapshot)
      redoStack.value = []
    }
  }

  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

function onStartResize(ctrl: FormControl, dir: string, e: PointerEvent) {
  const startX = e.clientX
  const startY = e.clientY
  const initialSnapshot = cloneLayout(props.layout)
  const orig = { left: ctrl.left, top: ctrl.top, width: ctrl.width, height: ctrl.height }
  let resized = false

  const onMove = (ev: PointerEvent) => {
    const dx = (ev.clientX - startX) / scale.value
    const dy = (ev.clientY - startY) / scale.value
    resized = true
    const draft = cloneLayout(initialSnapshot)
    const target = findControlByName(draft.controls, ctrl.name)
    if (!target) return

    let { left, top, width, height } = orig
    if (dir.includes('e')) width = Math.max(16, snapVal(orig.width + dx, gridSize.value))
    if (dir.includes('s')) height = Math.max(14, snapVal(orig.height + dy, gridSize.value))
    if (dir.includes('w')) {
      const nl = snapVal(orig.left + dx, gridSize.value)
      const nw = orig.width + (orig.left - nl)
      if (nw >= 16) {
        left = Math.max(0, nl)
        width = nw
      }
    }
    if (dir.includes('n')) {
      const nt = snapVal(orig.top + dy, gridSize.value)
      const nh = orig.height + (orig.top - nt)
      if (nh >= 14) {
        top = Math.max(0, nt)
        height = nh
      }
    }
    target.left = left
    target.top = top
    target.width = width
    target.height = height
    emit('update:layout', draft)
  }

  const onUp = () => {
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
    if (resized) {
      undoStack.value.push(initialSnapshot)
      redoStack.value = []
    }
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

function onStartFormResize(e: PointerEvent) {
  const startX = e.clientX
  const startY = e.clientY
  const initialSnapshot = cloneLayout(props.layout)
  const onMove = (ev: PointerEvent) => {
    const dx = (ev.clientX - startX) / scale.value
    const dy = (ev.clientY - startY) / scale.value
    const draft = cloneLayout(initialSnapshot)
    draft.width = Math.max(160, snapVal(initialSnapshot.width + dx, gridSize.value))
    draft.height = Math.max(100, snapVal(initialSnapshot.height + dy, gridSize.value))
    emit('update:layout', draft)
  }
  const onUp = () => {
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
    undoStack.value.push(initialSnapshot)
    redoStack.value = []
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}

function alignSelected(mode: 'left' | 'top' | 'sameWidth' | 'sameHeight') {
  const first = primarySelectedControl.value
  if (!first || selectedNames.value.length < 2) return
  commitLayout((draft) => {
    for (const name of selectedNames.value) {
      const c = findControlByName(draft.controls, name)
      if (!c) continue
      if (mode === 'left') c.left = first.left
      if (mode === 'top') c.top = first.top
      if (mode === 'sameWidth') c.width = first.width
      if (mode === 'sameHeight') c.height = first.height
    }
  })
}

function onUpdateControlProp(ctrl: FormControl, key: string, val: unknown) {
  commitLayout((draft) => {
    const target = findControlByName(draft.controls, ctrl.name)
    if (!target) return
    ;(target as unknown as Record<string, unknown>)[key] = val
    if (key === 'name' && typeof val === 'string' && val.trim()) {
      selectedNames.value = [val.trim()]
    }
  })
}

function onUpdateWidgetProp(ctrl: FormControl, key: string, val: unknown) {
  commitLayout((draft) => {
    const target = findControlByName(draft.controls, ctrl.name)
    if (!target) return
    if (!target.widgetProps) target.widgetProps = {}
    target.widgetProps[key] = val
  })
}

function onLiveWidgetUpdate(ctrl: FormControl, key: string, val: unknown) {
  if (key === '__value__') {
    onUpdateControlProp(ctrl, 'value', val)
  } else {
    onUpdateWidgetProp(ctrl, key, val)
  }
}

function onUpdateFormProp(key: string, val: unknown) {
  commitLayout((draft) => {
    ;(draft as unknown as Record<string, unknown>)[key] = val
  })
}

function onDeleteControl(ctrl: FormControl) {
  commitLayout((draft) => {
    removeControlByName(draft.controls, ctrl.name)
  })
  selectedNames.value = selectedNames.value.filter((n) => n !== ctrl.name)
}

function onMigrateSingleActiveX(ctrl: FormControl) {
  const suggested = ctrl.activexInfo?.suggestedWidget
  if (!suggested) return
  commitLayout((draft) => {
    const target = findControlByName(draft.controls, ctrl.name)
    if (!target) return
    const extracted = target.activexInfo?.extractedProps || {}
    target.type = suggested
    target.activexInfo = null
    if (suggested === 'ShibaSlider') {
      target.widgetProps = {
        min: extracted.min ?? 0,
        max: extracted.max ?? 100,
        value: extracted.value ?? 0,
        smallChange: 1,
        largeChange: 10,
      }
    } else if (suggested === 'ShibaListView') {
      target.widgetProps = { columns: '列1:80,列2:160', checkboxes: false }
    } else if (suggested === 'ShibaProgressBar') {
      target.widgetProps = { min: 0, max: 100, value: 0, showText: true }
    }
  })
}

function onDblClickControl(ctrl: FormControl) {
  onJumpOrInsertEvent(ctrl)
}

function onJumpOrInsertEvent(ctrl: FormControl | null) {
  const targetName = ctrl ? ctrl.name : 'UserForm'
  const targetType = ctrl ? ctrl.type : 'UserForm'
  const matched = findEventLineInCode(props.code, targetName)
  if (matched.found) {
    emit('jump-code', matched.line)
  } else {
    const stub = buildDefaultEventStub(targetName, targetType)
    emit('insert-event', stub.code)
  }
}

function onKeydown(e: KeyboardEvent) {
  if (interactiveMode.value) return
  const tag = (e.target as HTMLElement)?.tagName
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return

  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') {
    e.preventDefault()
    if (e.shiftKey) redo()
    else undo()
    return
  }
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'y') {
    e.preventDefault()
    redo()
    return
  }
  if ((e.key === 'Delete' || e.key === 'Backspace') && selectedNames.value.length > 0) {
    e.preventDefault()
    const names = [...selectedNames.value]
    commitLayout((draft) => {
      for (const n of names) removeControlByName(draft.controls, n)
    })
    selectedNames.value = []
    return
  }
  // Arrow key nudge (1px or 8px with Shift)
  if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(e.key) && selectedNames.value.length > 0) {
    e.preventDefault()
    const step = e.shiftKey ? 8 : 1
    const dx = e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0
    const dy = e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0
    commitLayout((draft) => {
      for (const n of selectedNames.value) {
        const c = findControlByName(draft.controls, n)
        if (c) {
          c.left = Math.max(0, c.left + dx)
          c.top = Math.max(0, c.top + dy)
        }
      }
    })
  }
}
</script>

<style scoped>
.designer-root {
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
  outline: none;
}
.designer-bar {
  height: 32px;
  flex-shrink: 0;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 0 10px;
  gap: 8px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
}
.bar-left,
.bar-right {
  display: flex;
  align-items: center;
  gap: 5px;
}
.bar-sep {
  width: 1px;
  height: 14px;
  background: var(--border);
  margin: 0 2px;
}
.mini-select {
  height: 22px;
  border-radius: 3px;
  border: 1px solid var(--vsc-border-strong);
  background: var(--vsc-input-bg);
  padding: 0 5px;
  font-size: 11px;
  color: var(--text-main);
}

.designer-body {
  flex: 1;
  display: flex;
  min-height: 0;
  overflow: hidden;
}

.toolbox-pane {
  flex-shrink: 0;
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
  min-height: 0;
  overflow: hidden;
}
.tb-mode-bar {
  height: 30px;
  flex-shrink: 0;
  padding: 0 8px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--border);
  background: var(--bg-surface);
}
.tb-mode-title {
  font-size: 11px;
  font-weight: 600;
  color: var(--text-muted);
  text-transform: uppercase;
  letter-spacing: 0.3px;
}
.tb-mode-seg .seg-btn {
  height: 20px;
  padding: 0 6px;
  font-size: 10.5px;
}
.tb-scroll {
  flex: 1;
  overflow-y: auto;
  padding: 6px 8px 10px;
}
.tb-group-head {
  font-size: 10.5px;
  font-weight: 600;
  color: var(--text-muted);
  margin: 10px 2px 5px;
}
.tb-group-head.shiba {
  color: #3794ff;
  margin-top: 2px;
}
[data-theme="light"] .tb-group-head.shiba {
  color: #005fb8;
}
.tb-list {
  display: flex;
  flex-direction: column;
  gap: 3px;
}
.tb-list.is-preview {
  gap: 6px;
}
.tb-item {
  display: flex;
  align-items: center;
  gap: 7px;
  padding: 5px 8px;
  border-radius: 3px;
  border: 1px solid transparent;
  background: var(--bg-surface);
  font-size: 11.5px;
  cursor: grab;
  transition: border-color 0.12s, background 0.12s;
}
.tb-item.preview-card {
  flex-direction: column;
  align-items: stretch;
  gap: 5px;
  padding: 7px 8px 6px;
  border-color: var(--border);
}
.tb-item.preview-card .tb-item-label {
  font-size: 10.5px;
  color: var(--text-muted);
  text-align: center;
}
.tb-item:hover {
  border-color: hsl(var(--sh-primary) / 0.65);
  background: var(--bg-hover);
}
.tb-item.shiba {
  border-color: hsl(var(--sh-primary) / 0.28);
  background: hsl(var(--sh-primary) / 0.08);
}
.tb-item-label {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.inspector-wrap {
  flex-shrink: 0;
  min-height: 0;
  display: flex;
}

.canvas-stage {
  flex: 1;
  min-width: 0;
  overflow: auto;
  display: flex;
  align-items: flex-start;
  justify-content: center;
  padding: 28px;
  background: radial-gradient(hsl(var(--sh-foreground) / 0.055) 1px, transparent 1px);
  background-size: 16px 16px;
}

.form-shell-wrap {
  position: relative;
  flex-shrink: 0;
}

.form-window {
  position: relative;
  border-radius: 6px;
  overflow: hidden;
  border: 1px solid rgba(0, 0, 0, 0.28);
  box-shadow: 0 14px 36px rgba(0, 0, 0, 0.34);
  background: #f0f0f0;
}
.form-window.mac {
  border-radius: 10px;
}
.form-window.dark-preview {
  background: #1c1c1f;
  border-color: #3f3f46;
}
.modernize-btn {
  color: #f5b041 !important;
  border-color: rgba(227, 145, 35, 0.35) !important;
  background: rgba(227, 145, 35, 0.08) !important;
}
:global([data-theme='light']) .modernize-btn {
  color: #b86b0a !important;
  border-color: rgba(227, 145, 35, 0.45) !important;
  background: rgba(227, 145, 35, 0.1) !important;
}
.modernize-btn:hover {
  background: rgba(227, 145, 35, 0.18) !important;
  border-color: rgba(227, 145, 35, 0.65) !important;
}

.form-titlebar {
  height: 28px;
  background: #ffffff;
  color: #18181b;
  border-bottom: 1px solid #e4e4e7;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 0 10px;
  font-size: 12px;
  user-select: none;
}
.form-titlebar.dark-preview {
  background: #252529;
  color: #f4f4f6;
  border-bottom-color: #3f3f46;
}
.form-titlebar.mac {
  background: linear-gradient(180deg, #f5f5f7, #e8e8ed);
  justify-content: center;
  position: relative;
}
.form-titlebar.mac.dark-preview {
  background: linear-gradient(180deg, #2d2d32, #252529);
}
.mac-dots {
  position: absolute;
  left: 10px;
  display: flex;
  gap: 6px;
}
.mac-dots .dot {
  width: 10px;
  height: 10px;
  border-radius: 50%;
  display: inline-block;
}
.dot.red { background: #ff5f57; }
.dot.yellow { background: #febc2e; }
.dot.green { background: #28c840; }
.form-title-text { font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.win-close { font-size: 15px; color: #71717a; }
.form-titlebar.dark-preview .win-close { color: #a1a1aa; }

.form-client {
  position: relative;
  overflow: hidden;
}
.form-client.show-grid {
  background-image: radial-gradient(rgba(0, 0, 0, 0.14) 1px, transparent 1px);
}
.form-window.dark-preview .form-client.show-grid {
  background-image: radial-gradient(rgba(255, 255, 255, 0.12) 1px, transparent 1px);
}

.snap-guide-v {
  position: absolute;
  top: 0;
  bottom: 0;
  width: 1px;
  background: #ef4444;
  pointer-events: none;
  z-index: 40;
}
.snap-guide-h {
  position: absolute;
  left: 0;
  right: 0;
  height: 1px;
  background: #ef4444;
  pointer-events: none;
  z-index: 40;
}

.form-resize-corner {
  position: absolute;
  right: 0;
  bottom: 0;
  width: 12px;
  height: 12px;
  cursor: nwse-resize;
  background: linear-gradient(135deg, transparent 50%, #007acc 50%);
  z-index: 45;
}
</style>
