<template>
  <section
    class="console-root"
    :class="{ collapsed: isCollapsed }"
    :style="!isCollapsed ? { height: `${height || 175}px` } : undefined"
  >
    <div class="console-bar">
      <div class="console-tabs">
        <button class="ctab" :class="{ active: tab === 'logs' }" @click="selectTab('logs')">
          <Terminal :size="12" />
          <span>{{ t('console.tabLogs') }}</span>
        </button>
        <button class="ctab" :class="{ active: tab === 'diagnostics' }" @click="selectTab('diagnostics')">
          <AlertTriangle :size="12" />
          <span>{{ t('console.tabProblems') }}</span>
          <span v-if="diagnostics.length > 0" class="badge-count warn">{{ diagnostics.length }}</span>
        </button>
        <button class="ctab" :class="{ active: tab === 'artifacts' }" @click="selectTab('artifacts')">
          <Package :size="12" />
          <span>dist/</span>
          <span v-if="lastBuild?.outputs?.length" class="badge-count">{{ lastBuild.outputs.length }}</span>
        </button>
      </div>

      <div class="console-actions">
        <button
          v-if="tab === 'diagnostics' && diagnostics.length > 0"
          class="tb-btn warn"
          @click="emit('autofix-mac')"
        >
          <Sparkles :size="12" />
          <span>{{ t('console.autofixMac') }}</span>
        </button>
        <button class="tb-btn icon-only" :title="t('console.clear')" @click="emit('clear-logs')">
          <Trash2 :size="12" />
        </button>
        <button class="tb-btn icon-only" :title="isCollapsed ? t('console.expand') : t('console.collapse')" @click="toggleCollapsed">
          <ChevronUp v-if="isCollapsed" :size="13" />
          <ChevronDown v-else :size="13" />
        </button>
      </div>
    </div>

    <div v-show="!isCollapsed" class="console-body">
      <!-- 输出日志 -->
      <div v-if="tab === 'logs'" class="log-list">
        <div v-for="(entry, idx) in logs" :key="idx" class="log-line" :class="entry.level">
          <span class="log-ts">{{ entry.time }}</span>
          <span class="log-msg">{{ entry.text }}</span>
        </div>
        <div v-if="logs.length === 0" class="empty-msg">{{ t('console.emptyLogs') }}</div>
      </div>

      <!-- Mac 兼容性体检 -->
      <div v-else-if="tab === 'diagnostics'" class="diag-list">
        <div v-if="diagnostics.length === 0" class="empty-msg ok">✓ {{ t('console.noProblems') }}</div>
        <button
          v-for="(d, idx) in diagnostics"
          :key="idx"
          class="diag-row"
          @click="emit('jump-diagnostic', d)"
        >
          <span class="diag-sev" :class="d.severity">{{ d.code }}</span>
          <span class="diag-loc">{{ d.filePath }}:{{ d.line }}</span>
          <span class="diag-msg">{{ d.message }}</span>
          <span class="diag-sug">→ {{ d.suggestion }}</span>
        </button>
      </div>

      <!-- 编译产物 -->
      <div v-else class="artifact-list">
        <div v-if="!lastBuild" class="empty-msg">{{ t('console.emptyLogs') }}</div>
        <template v-else>
          <div class="build-summary">
            {{ lastBuild.durationMs }} ms · Mod {{ lastBuild.moduleCount }} / Cls {{ lastBuild.classCount }} / Form {{ lastBuild.formCount }}
            <span v-if="lastBuild.injectedRuntimeComponents.length">
              · Tree-Shake: {{ lastBuild.injectedRuntimeComponents.join(', ') }}
            </span>
          </div>
          <div v-for="outPath in lastBuild.outputs" :key="outPath" class="artifact-row">
            <span class="art-path">{{ outPath }}</span>
            <button class="tb-btn" @click="emit('reveal-path', outPath)">{{ t('console.openDir') }}</button>
          </div>
        </template>
      </div>
    </div>
  </section>
</template>

<script setup lang="ts">
import { computed, ref } from 'vue'
import { AlertTriangle, ChevronDown, ChevronUp, Package, Sparkles, Terminal, Trash2 } from 'lucide-vue-next'
import type { BuildReport, DiagnosticItem } from '../types/ide'
import { useI18n } from '../i18n'
const { t } = useI18n()

export interface LogEntry {
  time: string
  level: 'info' | 'success' | 'warn' | 'error'
  text: string
}

const props = defineProps<{
  logs: LogEntry[]
  diagnostics: DiagnosticItem[]
  lastBuild: BuildReport | null
  height?: number
  collapsed?: boolean
}>()

const emit = defineEmits<{
  (e: 'jump-diagnostic', d: DiagnosticItem): void
  (e: 'autofix-mac'): void
  (e: 'clear-logs'): void
  (e: 'reveal-path', path: string): void
  (e: 'update:collapsed', val: boolean): void
}>()

const tab = ref<'logs' | 'diagnostics' | 'artifacts'>('logs')
const localCollapsed = ref(false)
const isCollapsed = computed(() => (props.collapsed !== undefined ? props.collapsed : localCollapsed.value))

function setCollapsed(v: boolean) {
  localCollapsed.value = v
  emit('update:collapsed', v)
}

function toggleCollapsed() {
  setCollapsed(!isCollapsed.value)
}

function selectTab(next: 'logs' | 'diagnostics' | 'artifacts') {
  tab.value = next
  setCollapsed(false)
}
</script>

<style scoped>
.console-root {
  flex-shrink: 0;
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
}
.console-root.collapsed {
  height: 28px;
  border-top: 1px solid var(--border);
}
.console-bar {
  height: 28px;
  padding: 0 8px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
}
.console-root.collapsed .console-bar {
  border-bottom: none;
}
.console-tabs,
.console-actions {
  display: flex;
  align-items: center;
  gap: 6px;
}
.ctab {
  border: none;
  border-bottom: 1px solid transparent;
  background: transparent;
  height: 28px;
  padding: 0 8px;
  border-radius: 0;
  color: var(--text-muted);
  display: inline-flex;
  align-items: center;
  gap: 5px;
  font-size: 11px;
  text-transform: uppercase;
  letter-spacing: 0.3px;
}
.ctab:hover {
  color: var(--text-main);
}
.ctab.active {
  background: transparent;
  border-bottom-color: var(--accent);
  color: var(--text-main);
  font-weight: 600;
}
.console-body {
  flex: 1;
  overflow-y: auto;
  padding: 6px 10px;
  font-family: var(--ui-font-mono);
  font-size: 11.5px;
}
.log-line {
  display: flex;
  gap: 8px;
  padding: 2px 0;
  line-height: 1.45;
  white-space: pre-wrap;
  word-break: break-word;
}
.log-ts { color: var(--text-muted); flex-shrink: 0; }
.log-line.success .log-msg { color: var(--success); }
.log-line.warn .log-msg { color: var(--warning); }
.log-line.error .log-msg { color: var(--danger); }

.diag-row {
  width: 100%;
  border: none;
  background: transparent;
  display: flex;
  align-items: baseline;
  gap: 8px;
  padding: 4px 6px;
  border-radius: 4px;
  text-align: left;
  font-family: var(--ui-font-family);
  font-size: 11.5px;
}
.diag-row:hover { background: var(--bg-hover); }
.diag-sev {
  font-size: 10px;
  font-weight: 600;
  padding: 1px 5px;
  border-radius: 3px;
  flex-shrink: 0;
}
.diag-sev.error { background: hsl(var(--sh-destructive) / 0.18); color: var(--danger); }
.diag-sev.warning { background: hsl(var(--sh-warning) / 0.18); color: var(--warning); }
.diag-loc { color: var(--accent); flex-shrink: 0; font-family: var(--ui-font-mono); font-size: 11px; }
.diag-msg { color: var(--text-main); }
.diag-sug { color: var(--text-muted); font-size: 11px; }

.build-summary {
  padding: 4px 0 8px;
  color: var(--success);
  font-family: var(--ui-font-family);
}
.artifact-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 5px 8px;
  border-radius: 4px;
  background: var(--bg-root);
  border: 1px solid var(--border);
  margin-bottom: 5px;
}
.art-path { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.empty-msg { color: var(--text-muted); padding: 12px 4px; font-family: var(--ui-font-family); }
.empty-msg.ok { color: var(--success); }
</style>
