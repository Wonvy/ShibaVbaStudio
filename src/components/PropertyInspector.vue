<template>
  <aside class="inspector-root">
    <!-- 顶部极简页签：属性 / 图层，各享 100% 完整高度 -->
    <div class="insp-tabs">
      <button type="button" class="insp-tab" :class="{ active: activeTab === 'props' }" @click="activeTab = 'props'">
        <span>{{ t('inspector.tabProps') }}</span>
      </button>
      <button type="button" class="insp-tab" :class="{ active: activeTab === 'layers' }" @click="activeTab = 'layers'">
        <span>{{ t('inspector.tabLayers') }}</span>
        <span class="badge-count">{{ flatList.length }}</span>
      </button>
    </div>

    <!-- 图层大纲视图 -->
    <section v-show="activeTab === 'layers'" class="insp-sec insp-full">
      <div class="tree-scroll">
        <button
          type="button"
          class="tree-row"
          :class="{ active: !selectedControl }"
          @click="emit('select', null)"
          @dblclick="activeTab = 'props'"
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
          @dblclick="activeTab = 'props'"
        >
          <span class="tree-name">{{ row.control.name }}</span>
          <span class="tree-type" :class="{ shiba: row.control.type.startsWith('Shiba'), ax: row.control.type === 'ActiveX' }">
            {{ getControlTypeLabel(row.control.type) }}
          </span>
        </button>
      </div>
    </section>

    <!-- 属性编辑器视图 -->
    <section v-show="activeTab === 'props'" class="insp-sec insp-full">
      <div class="insp-subhead">
        <span class="insp-target-name">{{ selectedControl ? selectedControl.name : layout.name }}</span>
        <span class="type-pill">{{ selectedControl ? getControlTypeLabel(selectedControl.type) : 'UserForm' }}</span>
      </div>

      <div class="props-scroll">
        <!-- 选中 ActiveX 时的快捷重绘卡片 -->
        <div v-if="selectedControl?.type === 'ActiveX'" class="ax-migrate-card">
          <div class="ax-card-title">⚠ {{ t('inspector.activexTitle') }}</div>
          <div class="ax-card-meta">{{ selectedControl.activexInfo?.progId }}</div>
          <div class="ax-card-meta">{{ selectedControl.activexInfo?.clsid }}</div>
          <button
            v-if="selectedControl.activexInfo?.suggestedWidget"
            type="button"
            class="tb-btn primary"
            style="width: 100%; justify-content: center; margin-top: 6px"
            @click="emit('migrate-single', selectedControl)"
          >
            {{ t('inspector.activexMigrate', { widget: selectedControl.activexInfo.suggestedWidget }) }}
          </button>
        </div>

        <template v-if="selectedControl">
          <div class="prop-row">
            <label>{{ t('inspector.name') }}</label>
            <input :value="selectedControl.name" @change="onProp('name', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>{{ t('inspector.caption') }}</label>
            <input :value="selectedControl.caption || ''" @input="onProp('caption', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>{{ t('inspector.value') }}</label>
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

          <div class="prop-group-title">{{ t('inspector.sectionAppearance') }}</div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>{{ t('inspector.backColor') }}</label>
              <input type="color" :value="selectedControl.backColor || '#F4F4F6'" @input="onProp('backColor', ($event.target as HTMLInputElement).value)" />
            </div>
            <div class="prop-mini">
              <label>{{ t('inspector.foreColor') }}</label>
              <input type="color" :value="selectedControl.foreColor || '#27272A'" @input="onProp('foreColor', ($event.target as HTMLInputElement).value)" />
            </div>
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>{{ t('inspector.fontSize') }}</label>
              <input type="number" step="0.5" :value="selectedControl.fontSize || layout.fontSize" @input="onNumProp('fontSize', $event)" />
            </div>
            <div class="prop-mini">
              <label>TabIndex</label>
              <input type="number" :value="selectedControl.tabIndex ?? 0" @input="onNumProp('tabIndex', $event)" />
            </div>
          </div>
          <div class="prop-row-chk">
            <label><input type="checkbox" :checked="selectedControl.visible !== false" @change="onProp('visible', ($event.target as HTMLInputElement).checked)" /> {{ t('inspector.visible') }}</label>
            <label><input type="checkbox" :checked="selectedControl.enabled !== false" @change="onProp('enabled', ($event.target as HTMLInputElement).checked)" /> {{ t('inspector.enabled') }}</label>
            <label><input type="checkbox" :checked="Boolean(selectedControl.fontBold)" @change="onProp('fontBold', ($event.target as HTMLInputElement).checked)" /> {{ t('inspector.bold') }}</label>
          </div>
          <div class="prop-row">
            <label>{{ t('inspector.tag') }}</label>
            <input :value="selectedControl.tag || ''" @input="onProp('tag', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row">
            <label>{{ t('inspector.tooltip') }}</label>
            <input :value="selectedControl.controlTipText || ''" @input="onProp('controlTipText', ($event.target as HTMLInputElement).value)" />
          </div>
        </template>

        <!-- 窗体自身属性 -->
        <template v-else>
          <div class="prop-row">
            <label>{{ t('inspector.caption') }}</label>
            <input :value="layout.caption" @input="emit('update-form-prop', 'caption', ($event.target as HTMLInputElement).value)" />
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>{{ t('inspector.width') }}</label>
              <input type="number" :value="Math.round(layout.width)" @input="emit('update-form-prop', 'width', Number(($event.target as HTMLInputElement).value) || 320)" />
            </div>
            <div class="prop-mini">
              <label>{{ t('inspector.height') }}</label>
              <input type="number" :value="Math.round(layout.height)" @input="emit('update-form-prop', 'height', Number(($event.target as HTMLInputElement).value) || 240)" />
            </div>
          </div>
          <div class="prop-row-2">
            <div class="prop-mini">
              <label>{{ t('inspector.backColor') }}</label>
              <input type="color" :value="layout.backColor || '#F4F4F6'" @input="emit('update-form-prop', 'backColor', ($event.target as HTMLInputElement).value)" />
            </div>
            <div class="prop-mini">
              <label>{{ t('inspector.fontSize') }}</label>
              <input type="number" step="0.5" :value="layout.fontSize || 9" @input="emit('update-form-prop', 'fontSize', Number(($event.target as HTMLInputElement).value) || 9)" />
            </div>
          </div>
          <div class="prop-row">
            <label>{{ t('inspector.font') }}</label>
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
import { useI18n } from '../i18n'
const { t } = useI18n()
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

const activeTab = ref<'props' | 'layers'>('props')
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
.insp-tabs {
  height: 30px;
  flex-shrink: 0;
  display: flex;
  align-items: stretch;
  border-bottom: 1px solid var(--border);
  background: var(--bg-surface);
  padding: 0 6px;
  gap: 4px;
}
.insp-tab {
  border: none;
  border-bottom: 2px solid transparent;
  background: transparent;
  color: var(--text-muted);
  font-size: 11.5px;
  padding: 0 10px;
  display: inline-flex;
  align-items: center;
  gap: 5px;
}
.insp-tab:hover {
  color: var(--text-main);
}
.insp-tab.active {
  color: var(--text-main);
  font-weight: 600;
  border-bottom-color: var(--accent);
}
.insp-sec {
  display: flex;
  flex-direction: column;
  min-height: 0;
}
.insp-full {
  flex: 1;
}
.insp-subhead {
  height: 30px;
  padding: 0 10px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--border);
  font-size: 11.5px;
  font-weight: 600;
}
.insp-target-name {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.type-pill {
  font-size: 10px;
  font-weight: 500;
  padding: 1px 6px;
  border-radius: 3px;
  background: rgba(0, 122, 204, 0.16);
  color: #3794ff;
  flex-shrink: 0;
}
[data-theme="light"] .type-pill {
  color: #005fb8;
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
  border: 1px solid transparent;
  background: var(--vsc-input-bg);
  font-size: 11.5px;
}
.prop-row input:hover,
.prop-row select:hover,
.prop-mini input:hover {
  border-color: var(--vsc-input-border);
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
