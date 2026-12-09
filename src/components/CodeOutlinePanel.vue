<template>
  <section class="outline-root" :class="{ collapsed }">
    <!-- 折叠态：右侧窄竖条（紧贴代码缩略图左侧），点击即可展开 -->
    <button
      v-if="collapsed"
      type="button"
      class="outline-rail"
      :title="t('outline.expandTooltip')"
      @click="toggleCollapsed"
    >
      <ChevronLeft :size="13" class="ol-rail-chev" />
      <ListTree :size="13" class="ol-head-ic" />
      <span class="ol-rail-text">{{ t('outline.title') }}</span>
      <span class="ol-rail-count">{{ filteredSymbols.length }}</span>
    </button>

    <template v-else>
      <div class="outline-head">
        <div class="ol-head-left" :title="t('outline.collapseTooltip')" @click="toggleCollapsed">
          <ListTree :size="13" class="ol-head-ic" />
          <span class="ol-title">{{ t('outline.title') }}</span>
          <span class="badge-count">{{ filteredSymbols.length }}</span>
        </div>

        <div class="ol-head-right" @click.stop>
          <button
            class="ol-filter-pill"
            :class="{ active: macrosOnly }"
            @click="macrosOnly = !macrosOnly"
          >
            Sub ({{ macroCount }})
          </button>
          <button
            type="button"
            class="ol-collapse-btn"
            :title="t('outline.collapseTooltip')"
            @click="toggleCollapsed"
          >
            <ChevronRight :size="13" />
          </button>
        </div>
      </div>

      <div class="outline-body">
        <div v-if="symbols.length > 8" class="ol-search-wrap">
          <Search :size="11" class="ol-search-ic" />
          <input v-model="query" type="text" class="ol-search" :placeholder="t('outline.title') + '...'" />
        </div>

        <div ref="listRef" class="ol-list">
          <div v-if="filteredSymbols.length === 0" class="ol-empty">
            {{ t('outline.empty') }}
          </div>

          <div
            v-for="sym in filteredSymbols"
            :key="sym.id"
            :data-sym-id="sym.id"
            class="ol-row"
            :class="{
              active: sym.id === activeSymbolId,
              hovered: sym.id === hoveredSymbolId && sym.id !== activeSymbolId,
              macro: sym.isMacro,
            }"
            :title="`${sym.signature}  (L${sym.startLine}–L${sym.endLine})`"
            @click="emit('jump', sym)"
            @mouseenter="emit('hover', sym)"
            @mouseleave="emit('hover', null)"
          >
            <span class="ol-sym-ic" :class="`k-${sym.kind}`">
              <PlaySquare v-if="sym.kind === 'sub'" :size="13" />
              <Braces v-else-if="sym.kind === 'function'" :size="13" />
              <Sliders v-else-if="sym.kind === 'property'" :size="13" />
              <Layers v-else-if="sym.kind === 'type'" :size="13" />
              <ListOrdered v-else-if="sym.kind === 'enum'" :size="13" />
              <Hash v-else-if="sym.kind === 'const'" :size="13" />
              <Zap v-else-if="sym.kind === 'event'" :size="13" />
              <Link2 v-else-if="sym.kind === 'declare'" :size="13" />
              <Variable v-else :size="13" />
            </span>

            <span class="ol-sym-name">{{ sym.name }}</span>
            <span class="ol-sym-kind" :class="`k-${sym.kind}`">{{ getSymbolKindLabel(sym.kind) }}</span>
            <span class="ol-sym-line">L{{ sym.startLine }}</span>

            <button
              v-if="canRunMacros && sym.isDirectlyRunnable"
              type="button"
              class="ol-run-btn"
              :title="t('outline.runMacro', { name: sym.name })"
              @click.stop="emit('run-macro', sym)"
            >
              <Play :size="11" />
            </button>
          </div>
        </div>
      </div>
    </template>
  </section>
</template>

<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue'
import {
  Braces,
  ChevronLeft,
  ChevronRight,
  Hash,
  Layers,
  Link2,
  ListOrdered,
  ListTree,
  Play,
  PlaySquare,
  Search,
  Sliders,
  Variable,
  Zap,
} from 'lucide-vue-next'
import { getSymbolKindLabel, type VbaOutlineSymbol } from '../utils/vbaOutline'
import { useI18n } from '../i18n'
const { t } = useI18n()

const props = defineProps<{
  symbols: VbaOutlineSymbol[]
  activeSymbolId: string | null
  hoveredSymbolId: string | null
  canRunMacros: boolean
  collapsed?: boolean
}>()

const emit = defineEmits<{
  (e: 'jump', sym: VbaOutlineSymbol): void
  (e: 'hover', sym: VbaOutlineSymbol | null): void
  (e: 'run-macro', sym: VbaOutlineSymbol): void
  (e: 'update:collapsed', val: boolean): void
}>()

const query = ref('')
const macrosOnly = ref(false)
const listRef = ref<HTMLElement | null>(null)
const localCollapsed = ref(false)

const collapsed = computed(() => (props.collapsed !== undefined ? props.collapsed : localCollapsed.value))

function toggleCollapsed() {
  const next = !collapsed.value
  localCollapsed.value = next
  emit('update:collapsed', next)
}

const macroCount = computed(() => props.symbols.filter((s) => s.isMacro).length)

const filteredSymbols = computed(() => {
  const q = query.value.trim().toLowerCase()
  return props.symbols.filter((s) => {
    if (macrosOnly.value && !s.isMacro) return false
    if (!q) return true
    return s.name.toLowerCase().includes(q) || s.signature.toLowerCase().includes(q)
  })
})

// Auto-scroll outline item into view when mouse hovers or cursor moves onto a macro in Monaco
watch(
  () => props.hoveredSymbolId || props.activeSymbolId,
  async (targetId) => {
    if (!targetId || collapsed.value) return
    await nextTick()
    const container = listRef.value
    if (!container) return
    const el = container.querySelector(`[data-sym-id="${CSS.escape(targetId)}"]`) as HTMLElement | null
    if (el) {
      el.scrollIntoView({ block: 'nearest', behavior: 'smooth' })
    }
  }
)
</script>

<style scoped>
.outline-root {
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  min-height: 0;
  background: var(--bg-sidebar);
  user-select: none;
}

.outline-root.collapsed {
  width: 26px !important;
  height: 100% !important;
  flex-shrink: 0;
  border-left: 1px solid var(--border);
}

.outline-rail {
  width: 100%;
  height: 100%;
  padding: 8px 0;
  border: none;
  background: var(--bg-sidebar);
  color: var(--text-muted);
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  cursor: pointer;
}

.outline-rail:hover {
  background: var(--vsc-list-hover);
  color: var(--text-main);
}

.ol-rail-chev {
  opacity: 0.8;
}

.ol-rail-text {
  writing-mode: vertical-rl;
  font-size: 11px;
  letter-spacing: 2px;
  font-weight: 500;
}

.ol-rail-count {
  font-size: 9.5px;
  padding: 1px 4px;
  border-radius: 99px;
  background: var(--vsc-badge-bg);
  color: var(--vsc-badge-fg);
}

.ol-collapse-btn {
  width: 20px;
  height: 20px;
  border: none;
  border-radius: 3px;
  background: transparent;
  color: var(--text-muted);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
}

.ol-collapse-btn:hover {
  background: var(--vsc-list-hover);
  color: var(--text-main);
}

.outline-head {
  height: 28px;
  flex-shrink: 0;
  padding: 0 8px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  background: var(--vsc-titlebar-bg);
  border-bottom: 1px solid var(--border);
  cursor: pointer;
}

.ol-head-left {
  display: flex;
  align-items: center;
  gap: 5px;
  min-width: 0;
}

.ol-chev {
  width: 16px;
  height: 16px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  color: var(--text-muted);
}

.ol-head-ic {
  color: var(--accent);
  flex-shrink: 0;
}

.ol-title {
  font-size: 11px;
  font-weight: 600;
  letter-spacing: 0.3px;
  color: var(--text-main);
  white-space: nowrap;
}

.ol-head-right {
  display: flex;
  align-items: center;
  gap: 4px;
}

.ol-filter-pill {
  height: 19px;
  padding: 0 6px;
  border-radius: 3px;
  border: 1px solid var(--border);
  background: transparent;
  color: var(--text-muted);
  font-size: 10px;
}

.ol-filter-pill:hover {
  color: var(--text-main);
  background: var(--vsc-list-hover);
}

.ol-filter-pill.active {
  background: rgba(0, 122, 204, 0.22);
  border-color: var(--accent);
  color: #3794ff;
  font-weight: 600;
}

[data-theme="light"] .ol-filter-pill.active {
  color: #005fb8;
}

.outline-body {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.ol-search-wrap {
  position: relative;
  padding: 5px 8px;
  border-bottom: 1px solid var(--border);
}

.ol-search-ic {
  position: absolute;
  left: 14px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--text-muted);
}

.ol-search {
  width: 100%;
  height: 22px;
  padding: 0 6px 0 22px;
  border-radius: 2px;
  border: 1px solid var(--vsc-input-border);
  background: var(--vsc-input-bg);
  font-size: 11px;
}

.ol-list {
  flex: 1;
  overflow-y: auto;
  padding: 3px 0;
}

.ol-empty {
  padding: 12px 12px;
  font-size: 11px;
  color: var(--text-muted);
}

.ol-row {
  position: relative;
  height: 24px;
  padding: 0 8px 0 12px;
  display: flex;
  align-items: center;
  gap: 6px;
  cursor: pointer;
  font-size: 12px;
  color: var(--text-main);
  transition: background 0.1s;
}

.ol-row:hover {
  background: var(--vsc-list-hover);
}

/* 鼠标悬停在编辑器中对应宏时的自动高亮 */
.ol-row.hovered {
  background: rgba(55, 148, 255, 0.18);
  color: var(--text-main);
}

.ol-row.hovered::before {
  content: "";
  position: absolute;
  left: 0;
  top: 2px;
  bottom: 2px;
  width: 3px;
  background: #3794ff;
}

/* 光标在对应宏内时的激活态高亮 */
.ol-row.active {
  background: var(--vsc-list-active);
  color: var(--vsc-list-active-fg);
  font-weight: 500;
}

.ol-row.active::before {
  content: "";
  position: absolute;
  left: 0;
  top: 0;
  bottom: 0;
  width: 3px;
  background: #3794ff;
}

.ol-sym-ic {
  width: 16px;
  height: 16px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}

.ol-sym-ic.k-sub { color: #c586c0; }
.ol-sym-ic.k-function { color: #dcdcaa; }
.ol-sym-ic.k-property { color: #3794ff; }
.ol-sym-ic.k-type,
.ol-sym-ic.k-enum { color: #ee9d28; }
.ol-sym-ic.k-const { color: #4fc1ff; }
.ol-sym-ic.k-event { color: #cca700; }
.ol-sym-ic.k-declare { color: #4ec9b0; }
.ol-sym-ic.k-field { color: #75beff; }

[data-theme="light"] .ol-sym-ic.k-sub { color: #7c3aed; }
[data-theme="light"] .ol-sym-ic.k-function { color: #795e26; }
[data-theme="light"] .ol-sym-ic.k-const { color: #0070c1; }

.ol-row.active .ol-sym-ic {
  color: #ffffff;
}

.ol-sym-name {
  flex: 1;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.ol-sym-kind {
  font-size: 9.5px;
  padding: 0 4px;
  border-radius: 2px;
  background: rgba(255, 255, 255, 0.06);
  color: var(--text-muted);
  flex-shrink: 0;
}

[data-theme="light"] .ol-sym-kind {
  background: rgba(0, 0, 0, 0.06);
}

.ol-row.active .ol-sym-kind,
.ol-row.active .ol-sym-line {
  color: rgba(255, 255, 255, 0.85);
  background: rgba(255, 255, 255, 0.14);
}

.ol-sym-line {
  font-size: 10px;
  font-family: var(--ui-font-mono);
  color: var(--text-muted);
  flex-shrink: 0;
  min-width: 24px;
  text-align: right;
}

.ol-run-btn {
  width: 20px;
  height: 20px;
  border: none;
  border-radius: 3px;
  background: transparent;
  color: #4ec9b0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  opacity: 0.72;
  transition: opacity 0.1s, background 0.1s;
}

.ol-row:hover .ol-run-btn,
.ol-row.hovered .ol-run-btn,
.ol-row.active .ol-run-btn {
  opacity: 1;
}

.ol-run-btn:hover {
  background: rgba(22, 130, 93, 0.35);
  color: #ffffff;
}
</style>
