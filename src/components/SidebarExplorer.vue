<template>
  <aside class="sidebar-root">
    <!-- 工程头部操作 -->
    <div class="sb-header">
      <div class="sb-proj-name" :title="workspace.rootDir">
        <FolderGit2 :size="14" class="accent-ic" />
        <span>{{ workspace.manifest.name }}</span>
      </div>
      <div class="sb-actions">
        <button
          class="sb-icon-btn"
          :class="{ active: showRecent }"
          :title="t('sidebar.recentTooltip')"
          @click="showRecent = !showRecent"
        >
          <History :size="13" />
        </button>
        <button class="sb-icon-btn" :title="t('sidebar.openTooltip')" @click="emit('open-workspace')">
          <FolderOpen :size="13" />
        </button>
        <button class="sb-icon-btn" :title="t('sidebar.unpackTooltip')" @click="emit('unpack-package')">
          <PackageOpen :size="13" />
        </button>
        <button class="sb-icon-btn" :title="t('sidebar.newTooltip')" @click="emit('init-workspace')">
          <FolderPlus :size="13" />
        </button>
      </div>
    </div>

    <!-- 最近打开的项目快捷切换面板 -->
    <div v-if="showRecent" class="sb-recent-drawer">
      <div class="sb-recent-head">
        <span>{{ t('menu.recentProjects') }}</span>
        <button
          v-if="recentProjects.length > 0"
          type="button"
          class="sb-recent-clear"
          @click="emit('clear-recent')"
        >
          {{ t('menu.clearRecent') }}
        </button>
      </div>
      <div v-if="recentProjects.length === 0" class="sb-recent-empty">
        {{ t('menu.recentEmpty') }}
      </div>
      <div v-else class="sb-recent-list">
        <div
          v-for="item in recentProjects"
          :key="item.rootDir"
          class="sb-recent-row"
          :class="{ active: isCurrentProject(item.rootDir) }"
          :title="item.rootDir"
          @click="onPickRecent(item.rootDir)"
        >
          <div class="sb-recent-main">
            <span class="sb-recent-name">{{ item.name }}</span>
            <span class="sb-recent-path">{{ formatShortProjectPath(item.rootDir) }}</span>
          </div>
          <button
            type="button"
            class="sb-recent-del"
            :title="t('menu.removeRecent')"
            @click.stop="emit('remove-recent', item.rootDir)"
          >
            <X :size="11" />
          </button>
        </div>
      </div>
    </div>

    <!-- 搜索过滤 -->
    <div class="sb-search-wrap">
      <Search :size="12" class="sb-search-ic" />
      <input v-model="query" type="text" class="sb-search" :placeholder="t('sidebar.searchPlaceholder')" />
    </div>

    <!-- 分组资源树 -->
    <div class="sb-tree">
      <!-- 窗体组 -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('forms')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.forms" :size="12" />
              <ChevronRight v-else :size="12" />
            </span>
            <span class="sb-group-title">{{ t('sidebar.forms') }}</span>
          </span>
          <span class="sb-group-right">
            <button class="sb-mini-add" :title="t('sidebar.newForm')" @click.stop="emit('create-component', 'form')">+</button>
            <span class="badge-count">{{ forms.length }}</span>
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
            <AppWindow :size="13" class="item-ic accent-ic" />
            <span class="item-name">{{ comp.name }}</span>
            <span v-if="formActiveXCount(comp.name) > 0" class="badge-count danger" :title="t('sidebar.activexWarnTitle', { count: formActiveXCount(comp.name) })">
              AX {{ formActiveXCount(comp.name) }}
            </span>
          </button>
        </div>
      </div>

      <!-- 标准模块组 -->
      <div class="sb-group">
        <div class="sb-group-head" @click="toggle('modules')">
          <span class="sb-group-left">
            <span class="sb-chev">
              <ChevronDown v-if="!collapsed.modules" :size="12" />
              <ChevronRight v-else :size="12" />
            </span>
            <span class="sb-group-title">{{ t('sidebar.modules') }}</span>
          </span>
          <span class="sb-group-right">
            <button class="sb-mini-add" :title="t('sidebar.newModule')" @click.stop="emit('create-component', 'module')">+</button>
            <span class="badge-count">{{ modules.length }}</span>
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
              <ChevronDown v-if="!collapsed.classes" :size="12" />
              <ChevronRight v-else :size="12" />
            </span>
            <span class="sb-group-title">{{ t('sidebar.classes') }}</span>
          </span>
          <span class="sb-group-right">
            <button class="sb-mini-add" :title="t('sidebar.newClass')" @click.stop="emit('create-component', 'class')">+</button>
            <span class="badge-count">{{ classes.length }}</span>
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
              <ChevronDown v-if="!collapsed.meta" :size="12" />
              <ChevronRight v-else :size="12" />
            </span>
            <span class="sb-group-title">{{ t('sidebar.config') }}</span>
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
  </aside>
</template>

<script setup lang="ts">
import { computed, reactive, ref } from 'vue'
import { useI18n } from '../i18n'
const { t } = useI18n()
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
  History,
  LayoutGrid,
  PackageOpen,
  Search,
  X,
} from 'lucide-vue-next'
import type { ComponentKind, VbaComponent, WorkspaceState } from '../types/ide'
import {
  formatShortProjectPath,
  normalizeProjectPathKey,
  type RecentProjectEntry,
} from '../utils/recentProjects'

const props = defineProps<{
  workspace: WorkspaceState
  activeKey: string
  recentProjects: RecentProjectEntry[]
}>()

const emit = defineEmits<{
  (e: 'select-component', comp: VbaComponent): void
  (e: 'select-special', kind: 'manifest' | 'ribbon'): void
  (e: 'create-component', kind: ComponentKind): void
  (e: 'open-workspace'): void
  (e: 'open-recent', rootDir: string): void
  (e: 'remove-recent', rootDir: string): void
  (e: 'clear-recent'): void
  (e: 'init-workspace'): void
  (e: 'unpack-package'): void
  (e: 'open-activex-doctor'): void
}>()

const query = ref('')
const showRecent = ref(false)
const collapsed = reactive({ forms: false, modules: false, classes: false, meta: false })

function isCurrentProject(dir: string): boolean {
  return normalizeProjectPathKey(dir) === normalizeProjectPathKey(props.workspace.rootDir)
}

function onPickRecent(dir: string) {
  showRecent.value = false
  emit('open-recent', dir)
}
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
  height: 32px;
  padding: 0 6px 0 12px;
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
  padding: 6px 8px 4px;
}
.sb-search-ic {
  position: absolute;
  left: 16px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--text-muted);
  opacity: 0.7;
}
.sb-search {
  width: 100%;
  height: 24px;
  padding: 0 8px 0 24px;
  border-radius: 4px;
  border: 1px solid transparent;
  background: var(--vsc-input-bg);
  font-size: 11.5px;
}
.sb-search:hover {
  border-color: var(--vsc-input-border);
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
  opacity: 0;
  transition: opacity 0.12s, background 0.1s;
}
.sb-group-head:hover .sb-mini-add {
  opacity: 1;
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

.sb-icon-btn.active {
  background: var(--bg-hover);
  color: var(--accent);
}
.sb-recent-drawer {
  border-bottom: 1px solid var(--border);
  background: var(--bg-surface);
  padding: 6px 8px 8px;
}
.sb-recent-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 10.5px;
  font-weight: 600;
  color: var(--text-muted);
  margin-bottom: 5px;
  padding: 0 2px;
}
.sb-recent-clear {
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 10.5px;
  padding: 0 3px;
}
.sb-recent-clear:hover {
  color: var(--danger);
}
.sb-recent-empty {
  font-size: 11px;
  color: var(--text-muted);
  padding: 4px 2px;
}
.sb-recent-list {
  display: flex;
  flex-direction: column;
  gap: 2px;
  max-height: 180px;
  overflow-y: auto;
}
.sb-recent-row {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 4px 6px;
  border-radius: 4px;
  cursor: pointer;
}
.sb-recent-row:hover {
  background: var(--vsc-list-hover);
}
.sb-recent-row.active {
  background: hsl(var(--sh-primary) / 0.16);
}
.sb-recent-main {
  flex: 1;
  min-width: 0;
  display: flex;
  flex-direction: column;
}
.sb-recent-name {
  font-size: 11.5px;
  font-weight: 500;
  color: var(--text-main);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.sb-recent-row.active .sb-recent-name {
  color: var(--accent);
  font-weight: 600;
}
.sb-recent-path {
  font-size: 10px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.sb-recent-del {
  border: none;
  background: transparent;
  color: var(--text-muted);
  padding: 2px;
  border-radius: 3px;
  opacity: 0;
  display: inline-flex;
  align-items: center;
}
.sb-recent-row:hover .sb-recent-del {
  opacity: 1;
}
.sb-recent-del:hover {
  background: var(--bg-hover);
  color: var(--danger);
}
</style>
