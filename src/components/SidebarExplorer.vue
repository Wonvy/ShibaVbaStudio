<template>
  <aside class="sidebar-root">
    <!-- 工程头部操作 -->
    <div class="sb-header">
      <div class="sb-proj-name" :title="workspace.rootDir">
        <FolderGit2 :size="14" class="accent-ic" />
        <span>{{ workspace.manifest.name }}</span>
      </div>
      <div class="sb-actions">
        <button class="sb-icon-btn" title="打开模块化工程目录" @click="emit('open-workspace')">
          <FolderOpen :size="13" />
        </button>
        <button class="sb-icon-btn" title="从 .pptm/.ppam 一键解包为模块化 Git 工程" @click="emit('unpack-package')">
          <PackageOpen :size="13" />
        </button>
        <button class="sb-icon-btn" title="新建模块化工程" @click="emit('init-workspace')">
          <FolderPlus :size="13" />
        </button>
      </div>
    </div>

    <!-- 搜索过滤 -->
    <div class="sb-search-wrap">
      <Search :size="12" class="sb-search-ic" />
      <input v-model="query" type="text" class="sb-search" placeholder="筛选模块、窗体、过程..." />
    </div>

    <!-- 分组资源树 -->
    <div class="sb-tree">
      <!-- 窗体组 -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('forms')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.forms" :size="13" />
              <ChevronRight v-else :size="13" />
            </span>
            <AppWindow :size="13" class="grp-ic accent-ic" />
            <span class="sb-group-title">用户窗体 (.form.json + .vba)</span>
          </span>
          <span class="sb-group-right">
            <span class="badge-count">{{ forms.length }}</span>
            <button class="sb-mini-add" title="新建跨平台窗体" @click.stop="emit('create-component', 'form')">+</button>
          </span>
        </div>
        <div v-show="!collapsed.forms" class="sb-items">
          <button
            v-for="comp in forms"
            :key="comp.name"
            class="sb-item"
            :class="{ active: activeKey === `comp:${comp.name}` }"
            @click="emit('select-component', comp)"
          >
            <AppWindow :size="13" class="item-ic" />
            <span class="item-name">{{ comp.name }}</span>
            <span v-if="formActiveXCount(comp.name) > 0" class="badge-count danger" title="含 Windows ActiveX 控件">
              AX {{ formActiveXCount(comp.name) }}
            </span>
            <span v-else-if="comp.formLayout" class="item-meta">{{ comp.formLayout.controls.length }}</span>
          </button>
        </div>
      </div>

      <!-- 标准模块组 -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('modules')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.modules" :size="13" />
              <ChevronRight v-else :size="13" />
            </span>
            <FileCode2 :size="13" class="grp-ic" />
            <span class="sb-group-title">标准模块 (.bas)</span>
          </span>
          <span class="sb-group-right">
            <span class="badge-count">{{ modules.length }}</span>
            <button class="sb-mini-add" title="新建标准模块" @click.stop="emit('create-component', 'module')">+</button>
          </span>
        </div>
        <div v-show="!collapsed.modules" class="sb-items">
          <button
            v-for="comp in modules"
            :key="comp.name"
            class="sb-item"
            :class="{ active: activeKey === `comp:${comp.name}` }"
            @click="emit('select-component', comp)"
          >
            <FileCode2 :size="13" class="item-ic" />
            <span class="item-name">{{ comp.name }}</span>
            <span v-if="compDiagCount(comp.name) > 0" class="badge-count warn">{{ compDiagCount(comp.name) }}</span>
          </button>
        </div>
      </div>

      <!-- 类模块组 -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('classes')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.classes" :size="13" />
              <ChevronRight v-else :size="13" />
            </span>
            <Box :size="13" class="grp-ic" />
            <span class="sb-group-title">类模块 (.cls)</span>
          </span>
          <span class="sb-group-right">
            <span class="badge-count">{{ classes.length }}</span>
            <button class="sb-mini-add" title="新建类模块" @click.stop="emit('create-component', 'class')">+</button>
          </span>
        </div>
        <div v-show="!collapsed.classes" class="sb-items">
          <button
            v-for="comp in classes"
            :key="comp.name"
            class="sb-item"
            :class="{ active: activeKey === `comp:${comp.name}` }"
            @click="emit('select-component', comp)"
          >
            <Box :size="13" class="item-ic" />
            <span class="item-name">{{ comp.name }}</span>
          </button>
        </div>
      </div>

      <!-- 工程配置与 Ribbon -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('meta')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.meta" :size="13" />
              <ChevronRight v-else :size="13" />
            </span>
            <Settings2 :size="13" class="grp-ic" />
            <span class="sb-group-title">工程与功能区</span>
          </span>
        </div>
        <div v-show="!collapsed.meta" class="sb-items">
          <button
            class="sb-item"
            :class="{ active: activeKey === 'meta:manifest' }"
            @click="emit('select-special', 'manifest')"
          >
            <FileJson :size="13" class="item-ic" />
            <span class="item-name">shiba.project.json</span>
          </button>
          <button
            v-if="workspace.customUiXml !== null && workspace.customUiXml !== undefined"
            class="sb-item"
            :class="{ active: activeKey === 'meta:ribbon' }"
            @click="emit('select-special', 'ribbon')"
          >
            <LayoutGrid :size="13" class="item-ic" />
            <span class="item-name">customUI14.xml</span>
          </button>
        </div>
      </div>
    </div>

    <!-- 底部健康状态与快捷入口 -->
    <div class="sb-footer">
      <button
        class="sb-health-btn"
        :class="{ danger: workspace.activexFindings.length > 0 }"
        @click="emit('open-activex-doctor')"
      >
        <ShieldAlert v-if="workspace.activexFindings.length > 0" :size="13" />
        <ShieldCheck v-else :size="13" />
        <span v-if="workspace.activexFindings.length > 0">
          发现 {{ workspace.activexFindings.length }} 个 ActiveX — 一键重绘
        </span>
        <span v-else>零 ActiveX · Mac 就绪</span>
      </button>
    </div>
  </aside>
</template>

<script setup lang="ts">
import { computed, reactive, ref } from 'vue'
import {
  AppWindow,
  Box,
  ChevronDown,
  ChevronRight,
  FileCode2,
  FileJson,
  FolderGit2,
  FolderOpen,
  FolderPlus,
  LayoutGrid,
  PackageOpen,
  Search,
  Settings2,
  ShieldAlert,
  ShieldCheck,
} from 'lucide-vue-next'
import type { ComponentKind, VbaComponent, WorkspaceState } from '../types/ide'

const props = defineProps<{
  workspace: WorkspaceState
  activeKey: string
}>()

const emit = defineEmits<{
  (e: 'select-component', comp: VbaComponent): void
  (e: 'select-special', kind: 'manifest' | 'ribbon'): void
  (e: 'create-component', kind: ComponentKind): void
  (e: 'open-workspace'): void
  (e: 'init-workspace'): void
  (e: 'unpack-package'): void
  (e: 'open-activex-doctor'): void
}>()

const query = ref('')
const collapsed = reactive({ forms: false, modules: false, classes: false, meta: false })
const toggle = (k: keyof typeof collapsed) => {
  collapsed[k] = !collapsed[k]
}

const matches = (c: VbaComponent) => {
  const q = query.value.trim().toLowerCase()
  if (!q) return true
  return (
    c.name.toLowerCase().includes(q) ||
    (c.relativePath || '').toLowerCase().includes(q) ||
    c.subs.some((s) => s.toLowerCase().includes(q))
  )
}

const forms = computed(() => props.workspace.components.filter((c) => c.kind === 'form' && matches(c)))
const modules = computed(() => props.workspace.components.filter((c) => c.kind === 'module' && matches(c)))
const classes = computed(() =>
  props.workspace.components.filter((c) => (c.kind === 'class' || c.kind === 'document') && matches(c))
)

const formActiveXCount = (formName: string) =>
  props.workspace.activexFindings.filter((f) => f.formName.toLowerCase() === formName.toLowerCase()).length

const compDiagCount = (compName: string) =>
  props.workspace.diagnostics.filter((d) => d.component.toLowerCase() === compName.toLowerCase()).length
</script>

<style scoped>
.sidebar-root {
  width: 100%;
  height: 100%;
  flex-shrink: 0;
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
  min-height: 0;
  user-select: none;
}
.sb-header {
  height: 35px;
  padding: 0 8px 0 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--border);
  background: var(--vsc-sidebar-bg);
}
.sb-proj-name {
  display: flex;
  align-items: center;
  gap: 6px;
  font-weight: 600;
  font-size: 11px;
  letter-spacing: 0.4px;
  text-transform: uppercase;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.accent-ic { color: var(--accent); flex-shrink: 0; }
.sb-actions { display: flex; gap: 3px; }
.sb-icon-btn {
  width: 24px;
  height: 24px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-muted);
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.sb-icon-btn:hover { background: var(--bg-hover); color: var(--text-main); }

.sb-search-wrap {
  position: relative;
  padding: 6px 8px;
  border-bottom: 1px solid var(--border);
}
.sb-search-ic {
  position: absolute;
  left: 15px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--text-muted);
}
.sb-search {
  width: 100%;
  height: 24px;
  padding: 0 8px 0 24px;
  border-radius: 2px;
  border: 1px solid var(--vsc-input-border);
  background: var(--vsc-input-bg);
  font-size: 11.5px;
}

.sb-tree {
  flex: 1;
  overflow-y: auto;
  padding: 4px 0;
}
.sb-group {
  margin-bottom: 2px;
}
.sb-group-head {
  height: 24px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 0 8px;
  border-radius: 0;
  cursor: pointer;
  font-size: 11.5px;
  font-weight: 600;
  color: var(--text-muted);
  gap: 6px;
}
.sb-group-head:hover {
  background: var(--vsc-list-hover);
  color: var(--text-main);
}
.sb-group-left {
  display: flex;
  align-items: center;
  gap: 5px;
  min-width: 0;
  flex: 1;
}
.sb-chev {
  width: 16px;
  height: 16px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}
.grp-ic {
  flex-shrink: 0;
}
.sb-group-title {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.sb-group-right {
  display: flex;
  align-items: center;
  gap: 5px;
  flex-shrink: 0;
}
.sb-mini-add {
  width: 18px;
  height: 18px;
  border: 1px solid transparent;
  border-radius: 3px;
  background: transparent;
  color: var(--text-muted);
  font-size: 13px;
  line-height: 1;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.sb-mini-add:hover {
  background: var(--vsc-btn-secondary);
  color: var(--text-main);
}

.sb-items {
  position: relative;
  display: flex;
  flex-direction: column;
  gap: 0;
  padding-left: 0;
  margin-top: 0;
}
.sb-items::before {
  content: "";
  position: absolute;
  left: 15px;
  top: 0;
  bottom: 2px;
  width: 1px;
  background: var(--border);
  pointer-events: none;
}
.sb-item {
  width: 100%;
  height: 24px;
  border: none;
  background: transparent;
  display: flex;
  align-items: center;
  gap: 7px;
  padding: 0 10px 0 29px;
  border-radius: 0;
  text-align: left;
  font-size: 12px;
  color: var(--text-main);
}
.sb-item:hover { background: var(--vsc-list-hover); }
.sb-item.active { background: var(--vsc-list-active); color: var(--vsc-list-active-fg); font-weight: 500; }
.item-ic { color: var(--text-muted); flex-shrink: 0; }
.sb-item.active .item-ic { color: var(--vsc-list-active-fg); }
.sb-item.active .item-meta { color: rgba(255, 255, 255, 0.78); }
.item-name { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.item-meta { font-size: 10.5px; color: var(--text-muted); flex-shrink: 0; min-width: 18px; text-align: right; }

.sb-footer {
  padding: 8px;
  border-top: 1px solid var(--border);
  background: var(--bg-surface);
}
.sb-health-btn {
  width: 100%;
  height: 30px;
  border-radius: 5px;
  border: 1px solid hsl(var(--sh-success) / 0.4);
  background: hsl(var(--sh-success) / 0.12);
  color: var(--success);
  font-size: 11.5px;
  font-weight: 500;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
}
.sb-health-btn.danger {
  border-color: hsl(var(--sh-destructive) / 0.5);
  background: hsl(var(--sh-destructive) / 0.14);
  color: var(--danger);
}
</style>
