<template>
  <section class="help-root">
    <div class="hp-search-row">
      <button v-if="view" type="button" class="hp-icon-btn" :title="t('help.back')" @click="view = null">
        <ArrowLeft :size="13" />
      </button>
      <div class="hp-search-wrap">
        <Search :size="11" class="hp-search-ic" />
        <input
          v-model="query"
          type="text"
          class="hp-search"
          :placeholder="t('help.searchPlaceholder')"
          @focus="view = null"
          @keydown.enter="openFirstMatch"
        />
      </div>
    </div>

    <div class="hp-body">
      <!-- 详情：内置帮助条目 -->
      <article v-if="view?.type === 'entry'" class="hp-detail">
        <header class="hp-title-row">
          <h3 class="hp-title">{{ view.entry.name }}</h3>
          <span class="hp-chip">{{ categoryLabel(view.entry.category) }}</span>
        </header>
        <pre class="hp-sig">{{ view.entry.signature }}</pre>
        <p class="hp-text">{{ summary(view.entry) }}</p>

        <template v-if="view.entry.params?.length">
          <h4 class="hp-h">{{ t('help.params') }}</h4>
          <dl class="hp-params">
            <template v-for="p in view.entry.params" :key="p[0]">
              <dt>{{ p[0] }}</dt>
              <dd>{{ isZh ? p[1] : p[2] }}</dd>
            </template>
          </dl>
        </template>

        <template v-if="view.entry.returns">
          <h4 class="hp-h">{{ t('help.returns') }}</h4>
          <p class="hp-text">{{ isZh ? view.entry.returns[0] : view.entry.returns[1] }}</p>
        </template>

        <template v-if="view.entry.example">
          <div class="hp-h hp-h-row">
            <span>{{ t('help.example') }}</span>
            <span class="hp-h-actions">
              <button type="button" class="hp-link-btn" @click="copyText(view.entry.example)">
                <Copy :size="11" />{{ t('help.copyExample') }}
              </button>
              <button type="button" class="hp-link-btn" @click="emit('insert', view.entry.example)">
                <CornerDownLeft :size="11" />{{ t('help.insertExample') }}
              </button>
            </span>
          </div>
          <pre class="hp-code">{{ view.entry.example }}</pre>
        </template>

        <footer class="hp-foot">
          <button
            v-if="officialUrl(view.entry)"
            type="button"
            class="tb-btn primary"
            @click="emit('open-url', officialUrl(view.entry)!)"
          >
            <ExternalLink :size="12" />
            <span>{{ t('help.openOfficial') }}</span>
          </button>
          <span v-else class="hp-muted">{{ t('help.noOfficial') }}</span>
        </footer>
      </article>

      <!-- 详情：当前文件中用户定义的过程 -->
      <article v-else-if="view?.type === 'user'" class="hp-detail">
        <header class="hp-title-row">
          <h3 class="hp-title">{{ view.sym.name }}</h3>
          <span class="hp-chip">{{ t('help.catUser') }}</span>
        </header>
        <pre class="hp-sig">{{ view.sym.signature }}</pre>
        <p v-if="view.comments.length" class="hp-text hp-pre-line">{{ view.comments.join('\n') }}</p>
        <footer class="hp-foot">
          <button type="button" class="tb-btn" @click="emit('jump', view.sym.startLine)">
            <CornerDownLeft :size="12" />
            <span>{{ t('help.gotoDefinition') }} · L{{ view.sym.startLine }}</span>
          </button>
        </footer>
      </article>

      <!-- 未找到 -->
      <div v-else-if="view?.type === 'missing'" class="hp-detail">
        <p class="hp-text">{{ t('help.notFound', { word: view.word }) }}</p>
        <footer class="hp-foot">
          <button type="button" class="tb-btn primary" @click="emit('open-url', getLearnSearchUrl(view.word, lang))">
            <ExternalLink :size="12" />
            <span>{{ t('help.searchLearn') }}</span>
          </button>
        </footer>
      </div>

      <!-- 列表 -->
      <div v-else class="hp-list">
        <template v-if="query.trim()">
          <button
            v-for="e in searchResults"
            :key="e.name"
            type="button"
            class="hp-row"
            @click="openEntry(e)"
          >
            <span class="hp-row-name">{{ e.name }}</span>
            <span class="hp-row-sum">{{ summary(e) }}</span>
          </button>
          <button
            v-for="s in userResults"
            :key="s.id"
            type="button"
            class="hp-row"
            @click="openUser(s)"
          >
            <span class="hp-row-name">{{ s.name }}</span>
            <span class="hp-row-sum">{{ t('help.catUser') }} · L{{ s.startLine }}</span>
          </button>
          <div v-if="searchResults.length === 0 && userResults.length === 0" class="hp-empty">
            <p>{{ t('help.notFound', { word: query.trim() }) }}</p>
            <button type="button" class="tb-btn" @click="emit('open-url', getLearnSearchUrl(query.trim(), lang))">
              <ExternalLink :size="12" />
              <span>{{ t('help.searchLearn') }}</span>
            </button>
          </div>
        </template>

        <template v-else>
          <p class="hp-empty-tip">{{ t('help.empty') }}</p>

          <template v-if="recentEntries.length">
            <div class="hp-group-head">{{ t('help.recent') }}</div>
            <div class="hp-chips">
              <button v-for="e in recentEntries" :key="e.name" type="button" class="hp-chip-btn" @click="openEntry(e)">
                {{ e.name }}
              </button>
            </div>
          </template>

          <template v-for="g in groups" :key="g.cat">
            <button type="button" class="hp-group-head hp-group-toggle" @click="toggleGroup(g.cat)">
              <ChevronRight :size="12" class="hp-chev" :class="{ open: openGroups.has(g.cat) }" />
              <span>{{ categoryLabel(g.cat) }}</span>
              <span class="hp-count">{{ g.items.length }}</span>
            </button>
            <template v-if="openGroups.has(g.cat)">
              <button
                v-for="e in g.items"
                :key="e.name"
                type="button"
                class="hp-row"
                @click="openEntry(e)"
              >
                <span class="hp-row-name">{{ e.name }}</span>
                <span class="hp-row-sum">{{ summary(e) }}</span>
              </button>
            </template>
          </template>
        </template>
      </div>
    </div>
  </section>
</template>

<script setup lang="ts">
import { computed, reactive, ref, watch } from 'vue'
import { ArrowLeft, ChevronRight, Copy, CornerDownLeft, ExternalLink, Search } from 'lucide-vue-next'
import {
  VBA_HELP_ENTRIES,
  getLearnSearchUrl,
  getOfficialDocUrl,
  lookupVbaHelp,
  type VbaHelpCategory,
  type VbaHelpEntry,
} from '../help/vbaDocs'
import { docsLang } from '../help/vbaHelpProviders'
import type { VbaOutlineSymbol } from '../utils/vbaOutline'
import { useI18n } from '../i18n'

const { t, locale } = useI18n()

const props = defineProps<{
  /** 每次 F1 / 悬停链接都会带新的 nonce，用于重复打开同一个词 */
  topic: { word: string | null; nonce: number } | null
  symbols: VbaOutlineSymbol[]
  code: string
}>()

const emit = defineEmits<{
  (e: 'open-url', url: string): void
  (e: 'insert', text: string): void
  (e: 'jump', line: number): void
  (e: 'copied'): void
}>()

type HelpView =
  | { type: 'entry'; entry: VbaHelpEntry }
  | { type: 'user'; sym: VbaOutlineSymbol; comments: string[] }
  | { type: 'missing'; word: string }

const view = ref<HelpView | null>(null)
const query = ref('')

const isZh = computed(() => locale.value.toLowerCase().startsWith('zh'))
// docsLang() 内部读取 editorPrefs.docsLang 与界面语言，切换后链接会立即刷新
const lang = computed(() => docsLang())

const RECENT_KEY = 'shiba_help_recent'
const recent = ref<string[]>(loadRecent())
function loadRecent(): string[] {
  try {
    const v = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]')
    return Array.isArray(v) ? v.slice(0, 8) : []
  } catch {
    return []
  }
}
function pushRecent(name: string) {
  recent.value = [name, ...recent.value.filter((n) => n !== name)].slice(0, 8)
  localStorage.setItem(RECENT_KEY, JSON.stringify(recent.value))
}
const recentEntries = computed(() =>
  recent.value.map((n) => lookupVbaHelp(n)).filter((e): e is VbaHelpEntry => !!e)
)

const CATEGORY_ORDER: VbaHelpCategory[] = ['function', 'statement', 'object', 'ppt', 'shiba']
const openGroups = reactive(new Set<VbaHelpCategory>(['function']))
function toggleGroup(c: VbaHelpCategory) {
  if (openGroups.has(c)) openGroups.delete(c)
  else openGroups.add(c)
}

const groups = computed(() =>
  CATEGORY_ORDER.map((cat) => ({
    cat,
    items: VBA_HELP_ENTRIES.filter((e) => e.category === cat).sort((a, b) => a.name.localeCompare(b.name)),
  })).filter((g) => g.items.length > 0)
)

function categoryLabel(c: VbaHelpCategory) {
  switch (c) {
    case 'function':
      return t('help.catFunction')
    case 'statement':
      return t('help.catStatement')
    case 'object':
      return t('help.catObject')
    case 'ppt':
      return t('help.catPpt')
    default:
      return t('help.catShiba')
  }
}

function summary(e: VbaHelpEntry) {
  return isZh.value ? e.zh : e.en
}

function officialUrl(e: VbaHelpEntry) {
  return getOfficialDocUrl(e, lang.value)
}

const searchResults = computed(() => {
  const q = query.value.trim().toLowerCase()
  if (!q) return []
  const starts: VbaHelpEntry[] = []
  const contains: VbaHelpEntry[] = []
  for (const e of VBA_HELP_ENTRIES) {
    const names = [e.name, ...(e.aliases || [])].map((n) => n.toLowerCase())
    if (names.some((n) => n.startsWith(q))) starts.push(e)
    else if (names.some((n) => n.includes(q)) || e.zh.includes(q) || e.en.toLowerCase().includes(q)) contains.push(e)
  }
  return [...starts, ...contains].slice(0, 60)
})

const userResults = computed(() => {
  const q = query.value.trim().toLowerCase()
  if (!q) return []
  return props.symbols.filter((s) => s.isMacro && s.name.toLowerCase().includes(q)).slice(0, 20)
})

function openEntry(e: VbaHelpEntry) {
  view.value = { type: 'entry', entry: e }
  pushRecent(e.name)
}

function leadingComments(startLine: number): string[] {
  const lines = props.code.split(/\r?\n/)
  const out: string[] = []
  for (let i = startLine - 2; i >= 0 && out.length < 12; i--) {
    const text = lines[i].trim()
    if (!text.startsWith("'")) break
    out.unshift(text.replace(/^'+\s?/, ''))
  }
  return out
}

function openUser(sym: VbaOutlineSymbol) {
  view.value = { type: 'user', sym, comments: leadingComments(sym.startLine) }
}

function openFirstMatch() {
  if (searchResults.value[0]) openEntry(searchResults.value[0])
  else if (userResults.value[0]) openUser(userResults.value[0])
}

function resolveWord(word: string | null) {
  if (!word) {
    view.value = null
    return
  }
  query.value = ''
  const lower = word.toLowerCase()
  const sym = props.symbols.find((s) => s.name.toLowerCase() === lower && s.kind !== 'field')
  if (sym) return openUser(sym)
  const entry = lookupVbaHelp(word)
  if (entry) return openEntry(entry)
  view.value = { type: 'missing', word }
}

watch(
  () => props.topic?.nonce,
  () => resolveWord(props.topic?.word ?? null),
  { immediate: true }
)

async function copyText(text: string) {
  try {
    await navigator.clipboard.writeText(text)
    emit('copied')
  } catch {
    // clipboard unavailable
  }
}
</script>

<style scoped>
.help-root {
  width: 100%;
  height: 100%;
  min-height: 0;
  display: flex;
  flex-direction: column;
  background: var(--bg-sidebar);
}

.hp-search-row {
  flex-shrink: 0;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 6px 8px;
  border-bottom: 1px solid var(--border);
}

.hp-icon-btn {
  width: 22px;
  height: 22px;
  border: none;
  border-radius: var(--ui-radius-sm);
  background: transparent;
  color: var(--text-muted);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}

.hp-icon-btn:hover {
  background: var(--bg-hover);
  color: var(--text-main);
}

.hp-search-wrap {
  position: relative;
  flex: 1;
  min-width: 0;
}

.hp-search-ic {
  position: absolute;
  left: 7px;
  top: 50%;
  transform: translateY(-50%);
  color: var(--text-muted);
}

.hp-search {
  width: 100%;
  height: 24px;
  padding: 0 6px 0 22px;
  border-radius: var(--ui-radius-sm);
  border: 1px solid var(--vsc-input-border);
  background: var(--vsc-input-bg);
  font-size: var(--ui-font-xs);
}

.hp-body {
  flex: 1;
  min-height: 0;
  overflow-y: auto;
}

.hp-detail {
  padding: 12px 12px 16px;
  font-size: 12px;
  line-height: 1.55;
}

.hp-title-row {
  display: flex;
  align-items: center;
  gap: 8px;
  margin-bottom: 8px;
}

.hp-title {
  margin: 0;
  font-size: 15px;
  font-weight: 600;
  font-family: var(--ui-font-mono);
  color: var(--text-main);
  word-break: break-all;
}

.hp-chip {
  font-size: 10px;
  padding: 1px 6px;
  border-radius: 99px;
  background: var(--bg-hover);
  color: var(--text-muted);
  white-space: nowrap;
}

.hp-sig,
.hp-code {
  margin: 0 0 10px;
  padding: 8px 10px;
  border-radius: var(--ui-radius);
  background: var(--bg-root);
  border: 1px solid var(--border);
  font-family: var(--ui-font-mono);
  font-size: 11.5px;
  line-height: 1.5;
  white-space: pre-wrap;
  word-break: break-word;
  color: var(--text-main);
}

.hp-text {
  margin: 0 0 10px;
  color: var(--text-main);
}

.hp-pre-line {
  white-space: pre-line;
}

.hp-muted {
  font-size: 11px;
  color: var(--text-muted);
}

.hp-h {
  margin: 12px 0 6px;
  font-size: 11px;
  font-weight: 600;
  color: var(--text-muted);
  text-transform: uppercase;
  letter-spacing: 0.3px;
}

.hp-h-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.hp-h-actions {
  display: inline-flex;
  gap: 8px;
  text-transform: none;
  letter-spacing: 0;
}

.hp-link-btn {
  border: none;
  background: transparent;
  padding: 0;
  color: var(--accent);
  font-size: 11px;
  font-weight: 500;
  display: inline-flex;
  align-items: center;
  gap: 3px;
}

.hp-link-btn:hover {
  text-decoration: underline;
}

.hp-params {
  margin: 0 0 10px;
  display: grid;
  grid-template-columns: max-content 1fr;
  gap: 4px 10px;
}

.hp-params dt {
  font-family: var(--ui-font-mono);
  font-size: 11.5px;
  color: var(--accent);
}

.hp-params dd {
  margin: 0;
  color: var(--text-main);
}

.hp-foot {
  margin-top: 14px;
  display: flex;
  gap: 6px;
  align-items: center;
}

.hp-list {
  padding: 4px 0 12px;
}

.hp-empty-tip {
  margin: 6px 12px 10px;
  font-size: 11px;
  color: var(--text-muted);
}

.hp-empty {
  padding: 10px 12px;
  font-size: 12px;
  color: var(--text-muted);
}

.hp-group-head {
  display: flex;
  align-items: center;
  gap: 4px;
  width: 100%;
  padding: 8px 10px 4px;
  border: none;
  background: transparent;
  font-size: 11px;
  font-weight: 600;
  color: var(--text-muted);
  text-align: left;
}

.hp-group-toggle:hover {
  color: var(--text-main);
}

.hp-chev {
  transition: transform 0.12s;
}

.hp-chev.open {
  transform: rotate(90deg);
}

.hp-count {
  margin-left: auto;
  font-weight: 400;
  font-size: 10px;
}

.hp-chips {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
  padding: 0 10px 4px;
}

.hp-chip-btn {
  height: 20px;
  padding: 0 7px;
  border-radius: 99px;
  border: 1px solid var(--border);
  background: transparent;
  font-family: var(--ui-font-mono);
  font-size: 11px;
  color: var(--text-main);
}

.hp-chip-btn:hover {
  border-color: var(--accent);
  color: var(--accent);
}

.hp-row {
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  gap: 1px;
  width: 100%;
  padding: 4px 12px 4px 26px;
  border: none;
  background: transparent;
  text-align: left;
}

.hp-row:hover {
  background: var(--bg-hover);
}

.hp-row-name {
  font-family: var(--ui-font-mono);
  font-size: 12px;
  color: var(--text-main);
}

.hp-row-sum {
  width: 100%;
  font-size: 11px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
</style>
