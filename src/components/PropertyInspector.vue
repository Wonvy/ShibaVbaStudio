<template>
  <aside ref="inspRef" class="inspector-root">
    <!-- 控件大纲 -->
    <section class="insp-sec insp-tree" :style="{ height: `${treeRatio * 100}%` }">
      <div class="insp-head">
        <span>控件大纲</span>
        <span class="badge-count">{{ flatList.length }}</span>
      </div>
      <div class="tree-scroll">
        <button
          type="button"
          class="tree-row"
          :class="{ active: !selectedControl }"
          @click="emit('select', null)"
        >
          <span class="tree-name">{{ layout.name }}</span>
          <span class="tree-type">窗体</span>
        </button>
        <button
          v-for="row in flatList"
          :key="row.key"
          type="button"
          class="tree-row"
          :class="{
            active: selectedControl?.name === row.control.name,
            ax: row.control.type === 'ActiveX',
          }"
          :style="{ paddingLeft: `${10 + row.depth * 12}px` }"
          @click="emit('select', row.control)"
        >
          <span class="tree-name">{{ row.control.name }}</span>
          <span class="tree-type" :class="{ shiba: row.control.type.startsWith('Shiba'), ax: row.control.type === 'ActiveX' }">
            {{ getControlTypeLabel(row.control.type) }}
          </span>
        </button>
      </div>
    </section>

    <div
      class="vsc-splitter-h"
      :class="{ dragging: draggingTree }"
      title="拖动调整控件大纲与属性面板高度"
      @pointerdown="startTreeResize"
    ></div>

    <!-- 属性编辑器 -->
    <section class="insp-sec insp-props">
      <div class="insp-head">
        <span>{{ selectedControl ? selectedControl.name : layout.name }}</span>
        <span class="type-pill">{{ selectedControl ? getControlTypeLabel(selectedControl.type) : 'UserForm' }}</span>
      </div>

      <div class="props-scroll">
        <!-- 选中 ActiveX 时的快捷重绘卡片 -->
        <div v-if="selectedControl?.type === 'ActiveX'" class="ax-migrate-card">
          <div class="ax-card-title">⚠ 检测到仅 Windows ActiveX 控件</div>
          <div class="ax-card-meta">{{ selectedControl.activexInfo?.progId }}</div>
          <div class="ax-card-meta">{{ selectedControl.activexInfo?.clsid }}</div>
          <button
            v-if="selectedControl.activexInfo?.suggestedWidget"
            type="button"
            class="tb-btn primary"
            style="width: 100%; justify-content: center; margin-top: 6px"
            @click="emit('migrate-single', selectedControl)"
          >
            一键重绘为 {{ selectedControl.activexInfo.suggestedWidget }}
          </button>
        </div>

        <template v-if="selectedControl">
          <div class="prop-row">
            <label>名称 (Name)</label>
            <input :value="selectedControl.name" @change="onProp('name', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>标题 (Caption)</label>
            <input :value="selectedControl.caption || ''" @input="onProp('caption', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>值 (Value)</label>
            <input :value="selectedControl.value || ''" @input="onProp('value', ($event.target as HTMLInputElement).value)" />
          </div>

          <div class="prop-row-2">
            <div class="prop-mini">
              <label>Left</label>
              <input type="number" :value="Math.round(selectedControl.left)" @input="onNumProp('left', $event)" />
            </div>
            <div class="prop-mini">
              <label>Top</label>
              <input type="number" :value="Math.round(selectedControl.top)" @input="onNumProp('top', $event)" />
            </div>
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>Width</label>
              <input type="number" :value="Math.round(selectedControl.width)" @input="onNumProp('width', $event)" />
            </div>
            <div class="prop-mini">
              <label>Height</label>
              <input type="number" :value="Math.round(selectedControl.height)" @input="onNumProp('height', $event)" />
            </div>
          </div>

          <!-- Shiba 自绘控件专属属性 -->
          <template v-if="selectedControl.type === 'ShibaSlider' || selectedControl.type === 'ShibaProgressBar'">
            <div class="prop-group-title">Shiba 自绘参数（纯 MSForms）</div>
            <div class="prop-row-2">
              <div class="prop-mini">
                <label>Min</label>
                <input type="number" :value="selectedControl.widgetProps?.min ?? 0" @input="onWidgetNum('min', $event)" />
              </div>
              <div class="prop-mini">
                <label>Max</label>
                <input type="number" :value="selectedControl.widgetProps?.max ?? 100" @input="onWidgetNum('max', $event)" />
              </div>
            </div>
            <div class="prop-row">
              <label>初始值 (Value)</label>
              <input type="number" :value="selectedControl.widgetProps?.value ?? 50" @input="onWidgetNum('value', $event)" />
            </div>
          </template>

          <template v-if="selectedControl.type === 'ShibaListView'">
            <div class="prop-group-title">Shiba 多列表参数</div>
            <div class="prop-row">
              <label>列定义 (名:宽,...)</label>
              <input
                :value="selectedControl.widgetProps?.columns ?? '序号:48,名称:140,状态:68'"
                @input="onWidgetProp('columns', ($event.target as HTMLInputElement).value)"
              />
            </div>
            <div class="prop-row-chk">
              <label><input type="checkbox" :checked="Boolean(selectedControl.widgetProps?.checkboxes)" @change="onWidgetProp('checkboxes', ($event.target as HTMLInputElement).checked)" /> 显示复选框</label>
            </div>
          </template>

          <template v-if="selectedControl.type === 'ShibaSwitch'">
            <div class="prop-group-title">Shiba 开关参数</div>
            <div class="prop-row-chk">
              <label><input type="checkbox" :checked="Boolean(selectedControl.widgetProps?.value)" @change="onWidgetProp('value', ($event.target as HTMLInputElement).checked)" /> 默认开启</label>
            </div>
          </template>

          <template v-if="selectedControl.type === 'ShibaFlatButton'">
            <div class="prop-group-title">扁平按钮角色</div>
            <div class="prop-row">
              <label>样式角色</label>
              <select :value="selectedControl.widgetProps?.role ?? 'secondary'" @change="onWidgetProp('role', ($event.target as HTMLSelectElement).value)">
                <option value="primary">Primary（小柴橙主按钮）</option>
                <option value="secondary">Secondary（纯白次按钮）</option>
                <option value="danger">Danger（警示红按钮）</option>
              </select>
            </div>
          </template>

          <div class="prop-group-title">外观与交互</div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>背景色</label>
              <input type="color" :value="selectedControl.backColor || '#F4F4F6'" @input="onProp('backColor', ($event.target as HTMLInputElement).value)" />
            </div>
            <div class="prop-mini">
              <label>文字色</label>
              <input type="color" :value="selectedControl.foreColor || '#27272A'" @input="onProp('foreColor', ($event.target as HTMLInputElement).value)" />
            </div>
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>字号(pt)</label>
              <input type="number" step="0.5" :value="selectedControl.fontSize || layout.fontSize" @input="onNumProp('fontSize', $event)" />
            </div>
            <div class="prop-mini">
              <label>TabIndex</label>
              <input type="number" :value="selectedControl.tabIndex ?? 0" @input="onNumProp('tabIndex', $event)" />
            </div>
          </div>
          <div class="prop-row-chk">
            <label><input type="checkbox" :checked="selectedControl.visible !== false" @change="onProp('visible', ($event.target as HTMLInputElement).checked)" /> 可见</label>
            <label><input type="checkbox" :checked="selectedControl.enabled !== false" @change="onProp('enabled', ($event.target as HTMLInputElement).checked)" /> 启用</label>
            <label><input type="checkbox" :checked="Boolean(selectedControl.fontBold)" @change="onProp('fontBold', ($event.target as HTMLInputElement).checked)" /> 粗体</label>
          </div>
          <div class="prop-row">
            <label>Tag</label>
            <input :value="selectedControl.tag || ''" @input="onProp('tag', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>悬停提示</label>
            <input :value="selectedControl.controlTipText || ''" @input="onProp('controlTipText', ($event.target as HTMLInputElement).value)" />
          </div>
        </template>

        <!-- 窗体自身属性 -->
        <template v-else>
          <div class="prop-row">
            <label>窗体标题 (Caption)</label>
            <input :value="layout.caption" @input="emit('update-form-prop', 'caption', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>Width</label>
              <input type="number" :value="Math.round(layout.width)" @input="emit('update-form-prop', 'width', Number(($event.target as HTMLInputElement).value) || 320)" />
            </div>
            <div class="prop-mini">
              <label>Height</label>
              <input type="number" :value="Math.round(layout.height)" @input="emit('update-form-prop', 'height', Number(($event.target as HTMLInputElement).value) || 240)" />
            </div>
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>底色</label>
              <input type="color" :value="layout.backColor || '#F4F4F6'" @input="emit('update-form-prop', 'backColor', ($event.target as HTMLInputElement).value)" />
            </div>
            <div class="prop-mini">
              <label>字号(pt)</label>
              <input type="number" step="0.5" :value="layout.fontSize || 9" @input="emit('update-form-prop', 'fontSize', Number(($event.target as HTMLInputElement).value) || 9)" />
            </div>
          </div>
          <div class="prop-row">
            <label>默认字体</label>
            <input :value="layout.fontName" @input="emit('update-form-prop', 'fontName', ($event.target as HTMLInputElement).value)" />
          </div>
        </template>
      </div>

      <div class="insp-actions">
        <button type="button" class="tb-btn primary" style="flex: 1; justify-content: center" @click="emit('jump-or-insert-event', selectedControl)">
          {{ eventMatch.found ? `定位 ${eventMatch.procName}()` : `生成 ${selectedControl ? selectedControl.name : 'UserForm'} 事件` }}
        </button>
        <button
          v-if="selectedControl"
          type="button"
          class="tb-btn"
          title="删除选中控件 (Delete)"
          @click="emit('delete-control', selectedControl)"
        >
          删除
        </button>
      </div>
    </section>
  </aside>
</template>

<script setup lang="ts">
import { computed, ref } from 'vue'
import type { FormControl, UserFormLayout } from '../types/ide'
import { findEventLineInCode, flattenControls, getControlTypeLabel } from '../utils/designerHelpers'

const props = defineProps<{
  layout: UserFormLayout
  selectedControl: FormControl | null
  code: string
}>()

const emit = defineEmits<{
  (e: 'select', ctrl: FormControl | null): void
  (e: 'update-control-prop', ctrl: FormControl, key: string, val: unknown): void
  (e: 'update-widget-prop', ctrl: FormControl, key: string, val: unknown): void
  (e: 'update-form-prop', key: string, val: unknown): void
  (e: 'delete-control', ctrl: FormControl): void
  (e: 'migrate-single', ctrl: FormControl): void
  (e: 'jump-or-insert-event', ctrl: FormControl | null): void
}>()

const flatList = computed(() => flattenControls(props.layout.controls || []))

const eventMatch = computed(() =>
  findEventLineInCode(props.code, props.selectedControl ? props.selectedControl.name : 'UserForm')
)

const onProp = (key: string, val: unknown) => {
  if (!props.selectedControl) return
  emit('update-control-prop', props.selectedControl, key, val)
}

const onNumProp = (key: string, e: Event) => {
  const v = Number((e.target as HTMLInputElement).value)
  if (!Number.isNaN(v)) onProp(key, v)
}

const onWidgetProp = (key: string, val: unknown) => {
  if (!props.selectedControl) return
  emit('update-widget-prop', props.selectedControl, key, val)
}

const onWidgetNum = (key: string, e: Event) => {
  const v = Number((e.target as HTMLInputElement).value)
  if (!Number.isNaN(v)) onWidgetProp(key, v)
}

const inspRef = ref<HTMLElement | null>(null)
const treeRatio = ref<number>(Number(localStorage.getItem('shiba_insp_tree_ratio')) || 0.36)
const draggingTree = ref(false)

function startTreeResize(e: PointerEvent) {
  e.preventDefault()
  const rect = inspRef.value?.getBoundingClientRect()
  if (!rect || rect.height <= 0) return
  draggingTree.value = true
  document.body.classList.add('is-resizing-row')
  const onMove = (ev: PointerEvent) => {
    const r = (ev.clientY - rect.top) / rect.height
    treeRatio.value = Math.max(0.15, Math.min(0.72, Number(r.toFixed(4))))
  }
  const onUp = () => {
    draggingTree.value = false
    document.body.classList.remove('is-resizing-row')
    localStorage.setItem('shiba_insp_tree_ratio', String(treeRatio.value))
    window.removeEventListener('pointermove', onMove)
    window.removeEventListener('pointerup', onUp)
  }
  window.addEventListener('pointermove', onMove)
  window.addEventListener('pointerup', onUp)
}
</script>

<style scoped>
.inspector-root {
  width: 100%;
  height: 100%;
  flex-shrink: 0;
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
  min-height: 0;
}
.insp-sec {
  display: flex;
  flex-direction: column;
  min-height: 0;
}
.insp-tree {
  flex-shrink: 0;
}
.insp-props {
  flex: 1;
}
.insp-head {
  height: 30px;
  padding: 0 10px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  font-size: 11.5px;
  font-weight: 600;
}
.type-pill {
  font-size: 10px;
  font-weight: 500;
  padding: 1px 6px;
  border-radius: 99px;
  background: var(--bg-active);
  color: var(--accent);
}
.tree-scroll,
.props-scroll {
  flex: 1;
  overflow-y: auto;
  padding: 6px;
}
.tree-row {
  width: 100%;
  border: none;
  background: transparent;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 4px 8px;
  border-radius: 4px;
  font-size: 11.5px;
  text-align: left;
}
.tree-row:hover { background: var(--bg-hover); }
.tree-row.active { background: var(--bg-active); color: var(--accent); font-weight: 500; }
.tree-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.tree-type { font-size: 10px; color: var(--text-muted); flex-shrink: 0; margin-left: 6px; }
.tree-type.shiba { color: var(--accent); }
.tree-type.ax { color: var(--danger); font-weight: 600; }

.prop-group-title {
  margin: 10px 0 4px;
  font-size: 10.5px;
  font-weight: 600;
  color: var(--accent);
  text-transform: uppercase;
}
.prop-row {
  display: flex;
  flex-direction: column;
  gap: 3px;
  margin-bottom: 7px;
}
.prop-row label,
.prop-mini label {
  font-size: 10.5px;
  color: var(--text-muted);
}
.prop-row input,
.prop-row select,
.prop-mini input {
  width: 100%;
  height: 25px;
  padding: 0 7px;
  border-radius: 4px;
  border: 1px solid var(--border);
  background: var(--bg-root);
  font-size: 11.5px;
}
.prop-mini input[type="color"] {
  padding: 1px 3px;
  cursor: pointer;
}
.prop-row-2 {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 6px;
  margin-bottom: 7px;
}
.prop-mini {
  display: flex;
  flex-direction: column;
  gap: 3px;
}
.prop-row-chk {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  margin: 6px 0 8px;
  font-size: 11.5px;
}
.prop-row-chk label {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  cursor: pointer;
}
.ax-migrate-card {
  padding: 8px;
  margin-bottom: 10px;
  border-radius: 6px;
  background: hsl(var(--sh-destructive) / 0.12);
  border: 1px solid hsl(var(--sh-destructive) / 0.45);
}
.ax-card-title { font-size: 11.5px; font-weight: 600; color: var(--danger); }
.ax-card-meta { font-size: 10px; color: var(--text-muted); word-break: break-all; margin-top: 2px; }
.insp-actions {
  display: flex;
  gap: 6px;
  padding: 8px;
  border-top: 1px solid var(--border);
  background: var(--bg-surface);
}
</style>
