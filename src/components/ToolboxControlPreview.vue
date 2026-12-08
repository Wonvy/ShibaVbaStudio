<template>
  <!-- 图标列表模式 -->
  <span v-if="mode === 'icon'" class="tci-icon" :class="iconClass">
    <SlidersHorizontal v-if="type === 'ShibaSlider'" :size="14" />
    <Table2 v-else-if="type === 'ShibaListView'" :size="14" />
    <Gauge v-else-if="type === 'ShibaProgressBar'" :size="14" />
    <ToggleRight v-else-if="type === 'ShibaSwitch'" :size="14" />
    <MousePointerClick v-else-if="type === 'ShibaFlatButton'" :size="14" />
    <Type v-else-if="type === 'Label'" :size="14" />
    <TextCursorInput v-else-if="type === 'TextBox'" :size="14" />
    <RectangleHorizontal v-else-if="type === 'CommandButton'" :size="14" />
    <CheckSquare v-else-if="type === 'CheckBox'" :size="14" />
    <CircleDot v-else-if="type === 'OptionButton'" :size="14" />
    <ChevronDownSquare v-else-if="type === 'ComboBox'" :size="14" />
    <List v-else-if="type === 'ListBox'" :size="14" />
    <BoxSelect v-else-if="type === 'Frame'" :size="14" />
    <FolderKanban v-else-if="type === 'MultiPage'" :size="14" />
    <ChevronsUpDown v-else-if="type === 'SpinButton'" :size="14" />
    <GalleryHorizontal v-else-if="type === 'ScrollBar'" :size="14" />
    <ImageIcon v-else :size="14" />
  </span>

  <!-- 真实控件微型预览模式 -->
  <div v-else class="tcp-box">
    <!-- Shiba 滑块 -->
    <div v-if="type === 'ShibaSlider'" class="tcp-slider">
      <div class="tcp-sl-track"><div class="tcp-sl-fill"></div></div>
      <div class="tcp-sl-thumb"></div>
    </div>

    <!-- Shiba 多列表 -->
    <div v-else-if="type === 'ShibaListView'" class="tcp-lv">
      <div class="tcp-lv-head"><span>#</span><span>名称</span><span>状态</span></div>
      <div class="tcp-lv-row sel"><span>1</span><span>项目 A</span><span>✓</span></div>
      <div class="tcp-lv-row"><span>2</span><span>项目 B</span><span>—</span></div>
    </div>

    <!-- Shiba 进度条 -->
    <div v-else-if="type === 'ShibaProgressBar'" class="tcp-pb">
      <div class="tcp-pb-fill">68%</div>
    </div>

    <!-- Shiba 开关 -->
    <div v-else-if="type === 'ShibaSwitch'" class="tcp-sw">
      <div class="tcp-sw-track"><span class="tcp-sw-knob"></span></div>
      <span class="tcp-sw-txt">已开启</span>
    </div>

    <!-- Shiba 扁平按钮 -->
    <div v-else-if="type === 'ShibaFlatButton'" class="tcp-flat-btn">确定</div>

    <!-- Label -->
    <div v-else-if="type === 'Label'" class="tcp-label">Aa 标签文字</div>

    <!-- TextBox -->
    <div v-else-if="type === 'TextBox'" class="tcp-textbox">
      <span>输入文本</span><span class="tcp-caret"></span>
    </div>

    <!-- CommandButton -->
    <div v-else-if="type === 'CommandButton'" class="tcp-cmd-btn">原生按钮</div>

    <!-- CheckBox -->
    <div v-else-if="type === 'CheckBox'" class="tcp-check">
      <span class="tcp-chk-sq">✓</span><span>复选框</span>
    </div>

    <!-- OptionButton -->
    <div v-else-if="type === 'OptionButton'" class="tcp-radio">
      <span class="tcp-rad-ci"><span class="tcp-rad-dot"></span></span><span>单选框</span>
    </div>

    <!-- ComboBox -->
    <div v-else-if="type === 'ComboBox'" class="tcp-combo">
      <span>选项 1</span><span class="tcp-combo-arr">▾</span>
    </div>

    <!-- ListBox -->
    <div v-else-if="type === 'ListBox'" class="tcp-listbox">
      <div class="tcp-lb-row sel">列表项 1</div>
      <div class="tcp-lb-row">列表项 2</div>
    </div>

    <!-- Frame -->
    <div v-else-if="type === 'Frame'" class="tcp-frame">
      <span class="tcp-frame-cap">分组容器</span>
    </div>

    <!-- MultiPage -->
    <div v-else-if="type === 'MultiPage'" class="tcp-mp">
      <div class="tcp-mp-tabs">
        <span class="tcp-mp-tab active">Page1</span>
        <span class="tcp-mp-tab">Page2</span>
      </div>
      <div class="tcp-mp-body"></div>
    </div>

    <!-- SpinButton -->
    <div v-else-if="type === 'SpinButton'" class="tcp-spin">
      <span>▴</span><span>▾</span>
    </div>

    <!-- ScrollBar -->
    <div v-else-if="type === 'ScrollBar'" class="tcp-scroll">
      <span class="tcp-sc-btn">◀</span>
      <span class="tcp-sc-track"><span class="tcp-sc-thumb"></span></span>
      <span class="tcp-sc-btn">▶</span>
    </div>

    <!-- Image -->
    <div v-else class="tcp-img">
      <ImageIcon :size="15" />
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed } from 'vue'
import {
  BoxSelect,
  CheckSquare,
  ChevronDownSquare,
  ChevronsUpDown,
  CircleDot,
  FolderKanban,
  GalleryHorizontal,
  Gauge,
  Image as ImageIcon,
  List,
  MousePointerClick,
  RectangleHorizontal,
  SlidersHorizontal,
  Table2,
  TextCursorInput,
  ToggleRight,
  Type,
} from 'lucide-vue-next'

const props = defineProps<{
  type: string
  mode: 'icon' | 'preview'
}>()

const iconClass = computed(() => {
  if (props.type.startsWith('Shiba')) return 'is-shiba'
  if (props.type === 'Frame' || props.type === 'MultiPage') return 'is-container'
  return 'is-native'
})
</script>

<style scoped>
.tci-icon {
  width: 18px;
  height: 18px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  border-radius: 3px;
}
.tci-icon.is-shiba {
  color: #3794ff;
}
.tci-icon.is-container {
  color: #4ec9b0;
}
.tci-icon.is-native {
  color: var(--text-muted);
}

/* ==================== Real Control Mini Previews ==================== */
.tcp-box {
  width: 100%;
  min-height: 24px;
  display: flex;
  align-items: center;
  justify-content: center;
  pointer-events: none;
  user-select: none;
}

.tcp-slider {
  position: relative;
  width: 100%;
  height: 16px;
  display: flex;
  align-items: center;
}
.tcp-sl-track {
  width: 100%;
  height: 4px;
  border-radius: 99px;
  background: #d4d4dc;
  overflow: hidden;
}
.tcp-sl-fill {
  width: 62%;
  height: 100%;
  background: #e39123;
}
.tcp-sl-thumb {
  position: absolute;
  left: calc(62% - 6px);
  width: 11px;
  height: 11px;
  border-radius: 50%;
  background: #ffffff;
  border: 2px solid #e39123;
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.3);
}

.tcp-lv {
  width: 100%;
  border: 1px solid #c8c8d0;
  border-radius: 2px;
  background: #ffffff;
  color: #27272a;
  font-size: 9px;
  overflow: hidden;
}
.tcp-lv-head {
  display: grid;
  grid-template-columns: 16px 1fr 24px;
  background: #ebebf0;
  padding: 1px 4px;
  font-weight: 600;
  border-bottom: 1px solid #d4d4dc;
}
.tcp-lv-row {
  display: grid;
  grid-template-columns: 16px 1fr 24px;
  padding: 1px 4px;
}
.tcp-lv-row.sel {
  background: #fff3e0;
  color: #b86b0a;
}

.tcp-pb {
  width: 100%;
  height: 14px;
  border-radius: 3px;
  background: #e2e2e8;
  overflow: hidden;
}
.tcp-pb-fill {
  width: 68%;
  height: 100%;
  background: #e39123;
  color: #fff;
  font-size: 9px;
  font-weight: 600;
  display: flex;
  align-items: center;
  justify-content: center;
}

.tcp-sw {
  display: flex;
  align-items: center;
  gap: 6px;
  width: 100%;
  font-size: 10px;
  color: var(--text-main);
}
.tcp-sw-track {
  width: 30px;
  height: 15px;
  border-radius: 99px;
  background: #e39123;
  position: relative;
  flex-shrink: 0;
}
.tcp-sw-knob {
  position: absolute;
  right: 2px;
  top: 2px;
  width: 11px;
  height: 11px;
  border-radius: 50%;
  background: #fff;
}
.tcp-sw-txt {
  opacity: 0.85;
}

.tcp-flat-btn {
  padding: 3px 16px;
  border-radius: 3px;
  background: #e39123;
  color: #ffffff;
  font-size: 10.5px;
  font-weight: 600;
  letter-spacing: 0.5px;
}

.tcp-label {
  width: 100%;
  font-size: 11px;
  color: var(--text-main);
  text-align: left;
  padding: 0 2px;
}

.tcp-textbox {
  width: 100%;
  height: 20px;
  padding: 0 6px;
  background: #ffffff;
  color: #52525b;
  border: 1px solid #a1a1aa;
  border-radius: 2px;
  font-size: 10px;
  display: flex;
  align-items: center;
  gap: 1px;
}
.tcp-caret {
  display: inline-block;
  width: 1px;
  height: 11px;
  background: #18181b;
}

.tcp-cmd-btn {
  padding: 2px 14px;
  background: #e8e8ec;
  color: #18181b;
  border: 1px solid #9ca3af;
  border-bottom-color: #6b7280;
  border-right-color: #6b7280;
  border-radius: 2px;
  font-size: 10.5px;
}

.tcp-check,
.tcp-radio {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 5px;
  font-size: 10.5px;
  color: var(--text-main);
}
.tcp-chk-sq {
  width: 13px;
  height: 13px;
  border-radius: 2px;
  background: #007acc;
  color: #fff;
  font-size: 9px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.tcp-rad-ci {
  width: 13px;
  height: 13px;
  border-radius: 50%;
  border: 1.5px solid #007acc;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.tcp-rad-dot {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: #007acc;
}

.tcp-combo {
  width: 100%;
  height: 20px;
  padding-left: 6px;
  background: #ffffff;
  color: #27272a;
  border: 1px solid #a1a1aa;
  border-radius: 2px;
  font-size: 10px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  overflow: hidden;
}
.tcp-combo-arr {
  width: 16px;
  height: 100%;
  background: #e4e4e7;
  border-left: 1px solid #c4c4cc;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  font-size: 9px;
}

.tcp-listbox {
  width: 100%;
  background: #ffffff;
  color: #27272a;
  border: 1px solid #a1a1aa;
  border-radius: 2px;
  font-size: 9.5px;
  overflow: hidden;
}
.tcp-lb-row {
  padding: 1px 5px;
}
.tcp-lb-row.sel {
  background: #007acc;
  color: #ffffff;
}

.tcp-frame {
  position: relative;
  width: 100%;
  height: 24px;
  border: 1px solid var(--vsc-border-strong);
  border-radius: 2px;
  margin-top: 4px;
}
.tcp-frame-cap {
  position: absolute;
  top: -7px;
  left: 6px;
  padding: 0 3px;
  font-size: 9px;
  background: var(--bg-surface);
  color: var(--text-muted);
}

.tcp-mp {
  width: 100%;
  display: flex;
  flex-direction: column;
}
.tcp-mp-tabs {
  display: flex;
  gap: 2px;
}
.tcp-mp-tab {
  font-size: 9px;
  padding: 1px 6px;
  border: 1px solid var(--vsc-border-strong);
  border-bottom: none;
  border-radius: 2px 2px 0 0;
  color: var(--text-muted);
  background: var(--bg-sidebar);
}
.tcp-mp-tab.active {
  background: var(--bg-root);
  color: var(--text-main);
  font-weight: 600;
}
.tcp-mp-body {
  height: 14px;
  border: 1px solid var(--vsc-border-strong);
  background: var(--bg-root);
}

.tcp-spin {
  width: 24px;
  height: 22px;
  border: 1px solid #9ca3af;
  background: #e8e8ec;
  color: #27272a;
  border-radius: 2px;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  font-size: 8px;
  line-height: 1;
}

.tcp-scroll {
  width: 100%;
  height: 14px;
  border: 1px solid #9ca3af;
  background: #f4f4f6;
  color: #3f3f46;
  display: flex;
  align-items: center;
  font-size: 8px;
}
.tcp-sc-btn {
  width: 14px;
  height: 100%;
  background: #e4e4e7;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.tcp-sc-track {
  flex: 1;
  height: 100%;
  padding: 2px 6px;
  display: flex;
  align-items: center;
}
.tcp-sc-thumb {
  width: 45%;
  height: 100%;
  background: #a1a1aa;
  border-radius: 1px;
}

.tcp-img {
  width: 44px;
  height: 24px;
  border: 1px dashed #71717a;
  border-radius: 2px;
  display: flex;
  align-items: center;
  justify-content: center;
  color: var(--text-muted);
}
</style>
