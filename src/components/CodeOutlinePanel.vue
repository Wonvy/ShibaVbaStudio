<template>
  <section class="outline-root">
    <div class="ol-toolbar">
      <div class="ol-search-wrap">
        <Search :size="11" class="ol-search-ic" />
        <input v-model="query" type="text" class="ol-search" :placeholder="t('outline.searchPlaceholder')" />
      </div>
      <button
        type="button"
        class="ol-filter-btn"
        :class="{ active: macrosOnly }"
        :title="t('outline.macrosOnly')"
        @click="macrosOnly = !macrosOnly"
      >
        <PlaySquare :size="12" />
        <span>{{ macroCount }}</span>
      </button>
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
        :title="`${getSymbolKindLabel(sym.kind)} · ${sym.signature}  (L${sym.startLine}–L${sym.endLine})`"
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
        <span class="ol-sym-line">{{ sym.startLine }}</span>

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
  </section>
</template>

<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue'
import {
  Braces,
  Hash,
  Layers,
  Link2,
  ListOrdered,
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
}>()

const emit = defineEmits<{
  (e: 'jump', sym: VbaOutlineSymbol): void
  (e: 'hover', sym: VbaOutlineSymbol | null): void
  (e: 'run-macro', sym: VbaOutlineSymbol): void
}>()

const query = ref('')
const macrosOnly = ref(false)
const listRef = ref<HTMLElement | null>(null)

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
    if (!targetId) return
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

.ol-toolbar {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 6px 8px;
  border-bottom: 1px solid var(--border);
}

.ol-search-wrap {
  position: relative;
  flex: 1;
  min-width: 0;
}

.ol-search-ic {
  position: absolute;
  left: 7px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--text-muted);
}

.ol-search {
  width: 100%;
  height: 24px;
  padding: 0 6px 0 22px;
  border-radius: var(--ui-radius-sm);
  border: 1px solid var(--vsc-input-border);
  background: var(--vsc-input-bg);
  font-size: var(--ui-font-xs);
}

.ol-filter-btn {
  height: 24px;
  padding: 0 6px;
  border-radius: var(--ui-radius-sm);
  border: 1px solid transparent;
  background: transparent;
  color: var(--text-muted);
  font-size: 10.5px;
  display: inline-flex;
  align-items: center;
  gap: 3px;
  flex-shrink: 0;
}

.ol-filter-btn:hover {
  color: var(--text-main);
  background: var(--bg-hover);
}

.ol-filter-btn.active {
  color: var(--accent);
  border-color: var(--accent);
  background: hsl(var(--sh-primary) / 0.12);
}

.ol-list {
  flex: 1;
  min-height: 0;
  overflow-y: auto;
  padding: 2px 0;
}

.ol-empty {
  padding: 12px;
  font-size: 11px;
  color: var(--text-muted);
}

.ol-row {
  position: relative;
  height: 22px;
  padding: 0 6px 0 10px;
  display: flex;
  align-items: center;
  gap: 6px;
  cursor: pointer;
  font-size: 12px;
  color: var(--text-main);
}

.ol-row:hover,
.ol-row.hovered {
  background: var(--bg-hover);
}

.ol-row.hovered::before,
.ol-row.active::before {
  content: "";
  position: absolute;
  left: 0;
  top: 3px;
  bottom: 3px;
  width: 2px;
  border-radius: 1px;
  background: var(--accent);
}

.ol-row.active {
  background: hsl(var(--sh-primary) / 0.16);
  font-weight: 500;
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
.ol-sym-ic.k-property { color: var(--info); }
.ol-sym-ic.k-type,
.ol-sym-ic.k-enum { color: #ee9d28; }
.ol-sym-ic.k-const { color: #4fc1ff; }
.ol-sym-ic.k-event { color: var(--warning); }
.ol-sym-ic.k-declare { color: #4ec9b0; }
.ol-sym-ic.k-field { color: var(--text-muted); }

[data-theme="light"] .ol-sym-ic.k-sub { color: #7c3aed; }
[data-theme="light"] .ol-sym-ic.k-function { color: #795e26; }
[data-theme="light"] .ol-sym-ic.k-const { color: #0070c1; }
[data-theme="light"] .ol-sym-ic.k-declare { color: #16825d; }

.ol-sym-name {
  flex: 1;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

/* 行号与运行按钮只在悬停 / 激活时出现，保持列表安静 */
.ol-sym-line {
  font-size: 10px;
  font-family: var(--ui-font-mono);
  color: var(--text-muted);
  flex-shrink: 0;
  opacity: 0;
}

.ol-run-btn {
  width: 18px;
  height: 18px;
  border: none;
  border-radius: var(--ui-radius-sm);
  background: transparent;
  color: var(--success);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  opacity: 0;
}

.ol-row:hover .ol-sym-line,
.ol-row.hovered .ol-sym-line,
.ol-row.active .ol-sym-line,
.ol-row:hover .ol-run-btn,
.ol-row.hovered .ol-run-btn,
.ol-row.active .ol-run-btn {
  opacity: 1;
}

.ol-run-btn:hover {
  background: hsl(var(--sh-success) / 0.2);
}
</style>
