<template>
  <div class="modal-backdrop" @click.self="emit('close')">
    <div class="modal-card settings-modal">
      <div class="modal-header">
        <div class="set-head-title">
          <Settings :size="15" />
          <span>{{ t('settings.title') }}</span>
        </div>
        <button class="tb-btn icon-only" @click="emit('close')">
          <X :size="14" />
        </button>
      </div>

      <div class="set-shell">
        <!-- Left vertical tabs -->
        <nav class="set-nav">
          <button
            type="button"
            class="set-nav-item"
            :class="{ active: activeTab === 'appearance' }"
            @click="activeTab = 'appearance'"
          >
            <Palette :size="14" />
            <span>{{ t('settings.tabAppearance') }}</span>
          </button>
          <button
            type="button"
            class="set-nav-item"
            :class="{ active: activeTab === 'language' }"
            @click="activeTab = 'language'"
          >
            <Languages :size="14" />
            <span>{{ t('settings.tabLanguage') }}</span>
          </button>
          <button
            type="button"
            class="set-nav-item"
            :class="{ active: activeTab === 'updates' }"
            @click="activeTab = 'updates'"
          >
            <RefreshCw :size="14" />
            <span>{{ t('settings.tabUpdates') }}</span>
          </button>
          <button
            type="button"
            class="set-nav-item"
            :class="{ active: activeTab === 'editor' }"
            @click="activeTab = 'editor'"
          >
            <SquareCode :size="14" />
            <span>{{ t('settings.tabEditor') }}</span>
          </button>
        </nav>

        <!-- Right content panel -->
        <div class="set-content">
          <!-- TAB 1: Appearance & Theme -->
          <div v-if="activeTab === 'appearance'" class="set-section">
            <h4 class="set-heading">{{ t('settings.themeHeading') }}</h4>
            <p class="set-desc">{{ t('settings.themeDesc') }}</p>

            <div class="theme-cards">
              <button
                type="button"
                class="theme-card"
                :class="{ active: themePreference === 'dark' }"
                @click="emit('update:themePreference', 'dark')"
              >
                <div class="theme-swatch dark">
                  <span class="sw-bar"></span>
                  <span class="sw-body"><i></i><i></i></span>
                </div>
                <span class="theme-card-label">
                  <Moon :size="12" />
                  <span>{{ t('settings.themeDark') }}</span>
                </span>
              </button>

              <button
                type="button"
                class="theme-card"
                :class="{ active: themePreference === 'light' }"
                @click="emit('update:themePreference', 'light')"
              >
                <div class="theme-swatch light">
                  <span class="sw-bar"></span>
                  <span class="sw-body"><i></i><i></i></span>
                </div>
                <span class="theme-card-label">
                  <Sun :size="12" />
                  <span>{{ t('settings.themeLight') }}</span>
                </span>
              </button>

              <button
                type="button"
                class="theme-card"
                :class="{ active: themePreference === 'system' }"
                @click="emit('update:themePreference', 'system')"
              >
                <div class="theme-swatch system">
                  <span class="sw-half-dark"></span>
                  <span class="sw-half-light"></span>
                </div>
                <span class="theme-card-label">
                  <Monitor :size="12" />
                  <span>{{ t('settings.themeSystem') }}</span>
                </span>
              </button>
            </div>

            <div class="set-divider"></div>

            <h4 class="set-heading">{{ t('settings.pptThemeHeading') }}</h4>
            <p class="set-desc">{{ t('settings.pptThemeDesc') }}</p>
            <div class="form-field">
              <select
                :value="pptRuntimeTheme"
                @change="emit('update:pptRuntimeTheme', ($event.target as HTMLSelectElement).value as 'auto' | 'light' | 'dark')"
              >
                <option value="auto">{{ t('modernize.themeAuto') }}</option>
                <option value="light">{{ t('modernize.themeLight') }}</option>
                <option value="dark">{{ t('modernize.themeDark') }}</option>
              </select>
            </div>
          </div>

          <!-- TAB 2: Languages & Custom Language Packs -->
          <div v-else-if="activeTab === 'language'" class="set-section">
            <h4 class="set-heading">{{ t('settings.langHeading') }}</h4>
            <p class="set-desc">{{ t('settings.langDesc') }}</p>

            <div class="lang-list">
              <div
                v-for="item in availableLocales"
                :key="item.code"
                class="lang-row"
                :class="{ active: locale === item.code }"
              >
                <div class="lang-info">
                  <div class="lang-name-line">
                    <strong>{{ item.nativeName }}</strong>
                    <span class="lang-code">{{ item.code }}</span>
                    <span class="lang-badge" :class="item.builtIn ? 'builtin' : 'custom'">
                      {{ item.builtIn ? t('settings.langBuiltIn') : t('settings.langCustom') }}
                    </span>
                  </div>
                  <div class="lang-meta">
                    {{
                      t('settings.langCoverage', {
                        pct: item.coverage,
                        translated: item.translatedCount,
                        total: item.totalKeys,
                      })
                    }}
                    <span v-if="item.author"> · {{ item.author }}</span>
                  </div>
                </div>

                <div class="lang-actions">
                  <span v-if="locale === item.code" class="lang-active-pill">
                    <Check :size="12" />
                    <span>{{ t('settings.langActive') }}</span>
                  </span>
                  <button
                    v-else
                    type="button"
                    class="tb-btn"
                    @click="setLocale(item.code)"
                  >
                    {{ t('settings.langUse') }}
                  </button>
                  <button
                    v-if="!item.builtIn"
                    type="button"
                    class="tb-btn icon-only lang-del-btn"
                    :title="t('settings.langDelete')"
                    @click="emit('delete-lang-pack', item.code, item.nativeName)"
                  >
                    <Trash2 :size="12" />
                  </button>
                </div>
              </div>
            </div>

            <div class="lang-workflow-card">
              <div class="lang-wf-title">
                <FileJson :size="14" />
                <span>{{ t('settings.langPackWorkflowTitle') }}</span>
              </div>
              <p class="lang-wf-desc">{{ t('settings.langPackWorkflowDesc') }}</p>
              <div class="lang-wf-btns">
                <button type="button" class="tb-btn" @click="emit('export-lang-template', 'zh-CN')">
                  <Download :size="12" />
                  <span>{{ t('settings.langExportZh') }}</span>
                </button>
                <button type="button" class="tb-btn" @click="emit('export-lang-template', 'en-US')">
                  <Download :size="12" />
                  <span>{{ t('settings.langExportEn') }}</span>
                </button>
                <button type="button" class="tb-btn primary" @click="triggerImport">
                  <Upload :size="12" />
                  <span>{{ t('settings.langImport') }}</span>
                </button>
                <input
                  ref="fileInputRef"
                  type="file"
                  accept=".json,application/json"
                  style="display: none"
                  @change="onWebFilePicked"
                />
              </div>
            </div>
          </div>

          <!-- TAB 3: Auto-Updates -->
          <div v-else-if="activeTab === 'updates'" class="set-section">
            <h4 class="set-heading">{{ t('settings.updateHeading') }}</h4>
            <div class="upd-ver-card">
              <img :src="shibaLogoUrl" alt="ShibaVBA" class="upd-ver-logo" />
              <div>
                <div class="upd-ver-name">ShibaVBA Studio</div>
                <div class="upd-ver-sub">{{ t('settings.updateCurrentVer') }}: <code>v{{ appVersion }}</code></div>
              </div>
              <button
                type="button"
                class="tb-btn primary"
                style="margin-left: auto"
                :disabled="checkingUpdate"
                @click="emit('check-updates')"
              >
                <RefreshCw :size="12" :class="{ spin: checkingUpdate }" />
                <span>{{ checkingUpdate ? t('settings.updateChecking') : t('settings.updateCheckNow') }}</span>
              </button>
            </div>

            <label class="chk-line" style="margin-top: 10px">
              <input
                type="checkbox"
                :checked="autoCheckUpdates"
                @change="emit('update:autoCheckUpdates', ($event.target as HTMLInputElement).checked)"
              />
              <span>{{ t('settings.updateAutoCheck') }}</span>
            </label>

            <div class="form-field" style="margin-top: 10px">
              <label>{{ t('settings.updateFeedLabel') }}</label>
              <input
                :value="updateFeedUrl"
                :placeholder="t('settings.updateFeedPlaceholder')"
                @input="emit('update:updateFeedUrl', ($event.target as HTMLInputElement).value)"
              />
            </div>

            <div v-if="skippedVersion" class="skip-banner">
              <span>{{ t('settings.updateSkippedInfo', { version: skippedVersion }) }}</span>
              <button type="button" class="tb-btn" @click="emit('clear-skipped-version')">
                {{ t('settings.updateClearSkip') }}
              </button>
            </div>

            <div class="set-divider"></div>

            <div class="upd-extra-row">
              <button type="button" class="tb-btn" @click="emit('preview-update-dialog')">
                <Sparkles :size="12" />
                <span>{{ t('settings.updatePreviewDialog') }}</span>
              </button>
            </div>
          </div>

          <!-- TAB 4: Editor hints & help -->
          <div v-else-if="activeTab === 'editor'" class="set-section">
            <h4 class="set-heading">{{ t('settings.editorHeading') }}</h4>
            <p class="set-desc">{{ t('settings.editorDesc') }}</p>

            <label class="chk-line">
              <input v-model="editorPrefs.hoverHelp" type="checkbox" />
              <span>{{ t('settings.editorHoverHelp') }}</span>
            </label>
            <label class="chk-line">
              <input v-model="editorPrefs.signatureHelp" type="checkbox" />
              <span>{{ t('settings.editorSignatureHelp') }}</span>
            </label>
            <label class="chk-line">
              <input v-model="editorPrefs.hoverHighlightBlock" type="checkbox" />
              <span>{{ t('settings.editorHoverBlock') }}</span>
            </label>

            <div class="set-divider"></div>

            <h4 class="set-heading">{{ t('settings.editorDocsLang') }}</h4>
            <div class="form-field">
              <select v-model="editorPrefs.docsLang">
                <option value="auto">{{ t('settings.editorDocsAuto') }}</option>
                <option value="zh-cn">{{ t('settings.editorDocsZh') }}</option>
                <option value="en-us">{{ t('settings.editorDocsEn') }}</option>
              </select>
            </div>
            <p class="set-desc">{{ t('settings.editorF1Hint') }}</p>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { ref } from 'vue'
import {
  Check,
  Download,
  FileJson,
  Languages,
  Monitor,
  Moon,
  Palette,
  RefreshCw,
  Settings,
  Sparkles,
  SquareCode,
  Sun,
  Trash2,
  Upload,
  X,
} from 'lucide-vue-next'
import shibaLogoUrl from '../assets/shibavba-logo.png'
import type { ThemePreference } from '../types/ide'
import * as api from '../api/bridge'
import { useI18n } from '../i18n'
import { editorPrefs } from '../utils/editorPrefs'

const { t, locale, availableLocales, setLocale } = useI18n()

const props = defineProps<{
  initialTab?: 'appearance' | 'language' | 'updates' | 'editor'
  themePreference: ThemePreference
  pptRuntimeTheme: 'auto' | 'light' | 'dark'
  appVersion: string
  autoCheckUpdates: boolean
  updateFeedUrl: string
  skippedVersion: string
  checkingUpdate: boolean
}>()

const emit = defineEmits<{
  (e: 'close'): void
  (e: 'update:themePreference', v: ThemePreference): void
  (e: 'update:pptRuntimeTheme', v: 'auto' | 'light' | 'dark'): void
  (e: 'update:autoCheckUpdates', v: boolean): void
  (e: 'update:updateFeedUrl', v: string): void
  (e: 'export-lang-template', base: 'zh-CN' | 'en-US'): void
  (e: 'import-lang-pack-native'): void
  (e: 'import-lang-pack-raw', rawJson: string, fallbackCode: string): void
  (e: 'delete-lang-pack', code: string, name: string): void
  (e: 'check-updates'): void
  (e: 'clear-skipped-version'): void
  (e: 'preview-update-dialog'): void
}>()

const activeTab = ref<'appearance' | 'language' | 'updates' | 'editor'>(props.initialTab || 'appearance')
const fileInputRef = ref<HTMLInputElement | null>(null)

function triggerImport() {
  if (api.isTauriEnv()) {
    emit('import-lang-pack-native')
  } else {
    fileInputRef.value?.click()
  }
}

async function onWebFilePicked(e: Event) {
  const input = e.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  try {
    const raw = await file.text()
    const stem = file.name.replace(/\.json$/i, '') || 'custom'
    emit('import-lang-pack-raw', raw, stem)
  } finally {
    input.value = ''
  }
}
</script>

<style scoped>
.settings-modal {
  width: 680px;
  max-width: 94vw;
}
.set-head-title {
  display: flex;
  align-items: center;
  gap: 8px;
}
.set-shell {
  display: flex;
  min-height: 390px;
  max-height: 76vh;
}
.set-nav {
  width: 156px;
  flex-shrink: 0;
  padding: 10px 8px;
  border-right: 1px solid var(--border);
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
  gap: 3px;
}
.set-nav-item {
  display: flex;
  align-items: center;
  gap: 8px;
  width: 100%;
  padding: 7px 10px;
  border-radius: 5px;
  border: 1px solid transparent;
  background: transparent;
  color: var(--text-muted);
  font-size: 12px;
  text-align: left;
  transition: background 0.1s, color 0.1s;
}
.set-nav-item:hover {
  background: var(--bg-hover);
  color: var(--text-main);
}
.set-nav-item.active {
  background: hsl(var(--sh-primary) / 0.15);
  border-color: hsl(var(--sh-primary) / 0.35);
  color: var(--accent);
  font-weight: 600;
}
.set-content {
  flex: 1;
  min-width: 0;
  padding: 16px 18px;
  overflow-y: auto;
}
.set-section {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.set-heading {
  margin: 0;
  font-size: 13px;
  font-weight: 600;
  color: var(--text-main);
}
.set-desc {
  margin: 0;
  font-size: 11.5px;
  color: var(--text-muted);
  line-height: 1.5;
}
.chk-line {
  display: flex;
  align-items: flex-start;
  gap: 8px;
  margin: 8px 0;
  font-size: 12px;
  line-height: 1.45;
  cursor: pointer;
}
.chk-line input {
  margin: 2px 0 0;
  accent-color: var(--accent);
}
.set-section .form-field select {
  height: 28px;
  min-width: 220px;
  padding: 0 8px;
  border-radius: var(--ui-radius);
  border: 1px solid var(--vsc-input-border);
  background: var(--vsc-input-bg);
}
.set-divider {
  height: 1px;
  background: var(--border);
  margin: 8px 0;
}

/* Theme Cards */
.theme-cards {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 10px;
  margin-top: 4px;
}
.theme-card {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 8px;
  border-radius: 6px;
  border: 1.5px solid var(--border);
  background: var(--bg-root);
  text-align: left;
  transition: border-color 0.12s, background 0.12s;
}
.theme-card:hover {
  border-color: hsl(var(--sh-primary) / 0.5);
}
.theme-card.active {
  border-color: var(--accent);
  background: hsl(var(--sh-primary) / 0.08);
}
.theme-swatch {
  width: 100%;
  height: 46px;
  border-radius: 4px;
  overflow: hidden;
  border: 1px solid var(--border);
  display: flex;
  flex-direction: column;
}
.theme-swatch.dark {
  background: #1e1e1e;
}
.theme-swatch.dark .sw-bar {
  height: 11px;
  background: #181818;
  border-bottom: 1px solid #2b2b2b;
}
.theme-swatch.dark .sw-body {
  flex: 1;
  display: flex;
  gap: 4px;
  padding: 6px;
}
.theme-swatch.dark .sw-body i {
  display: block;
  height: 6px;
  border-radius: 2px;
  background: #007acc;
  width: 34%;
}
.theme-swatch.dark .sw-body i:last-child {
  background: #3a3d41;
  width: 55%;
}
.theme-swatch.light {
  background: #ffffff;
}
.theme-swatch.light .sw-bar {
  height: 11px;
  background: #f3f3f3;
  border-bottom: 1px solid #e5e5e5;
}
.theme-swatch.light .sw-body {
  flex: 1;
  display: flex;
  gap: 4px;
  padding: 6px;
}
.theme-swatch.light .sw-body i {
  display: block;
  height: 6px;
  border-radius: 2px;
  background: #007acc;
  width: 34%;
}
.theme-swatch.light .sw-body i:last-child {
  background: #dcdcdc;
  width: 55%;
}
.theme-swatch.system {
  flex-direction: row;
}
.sw-half-dark {
  flex: 1;
  background: linear-gradient(135deg, #181818, #252526);
}
.sw-half-light {
  flex: 1;
  background: linear-gradient(135deg, #f3f3f3, #ffffff);
}
.theme-card-label {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  font-size: 11.5px;
  font-weight: 500;
  color: var(--text-main);
}

/* Language List */
.lang-list {
  display: flex;
  flex-direction: column;
  gap: 6px;
  margin-top: 4px;
}
.lang-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 8px 10px;
  border-radius: 6px;
  border: 1px solid var(--border);
  background: var(--bg-root);
}
.lang-row.active {
  border-color: hsl(var(--sh-primary) / 0.55);
  background: hsl(var(--sh-primary) / 0.08);
}
.lang-name-line {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
}
.lang-code {
  font-family: var(--ui-font-mono);
  font-size: 10.5px;
  color: var(--text-muted);
}
.lang-badge {
  font-size: 10px;
  padding: 1px 6px;
  border-radius: 99px;
}
.lang-badge.builtin {
  background: var(--bg-hover);
  color: var(--text-muted);
}
.lang-badge.custom {
  background: hsl(var(--sh-primary) / 0.16);
  color: var(--accent);
}
.lang-meta {
  font-size: 11px;
  color: var(--text-muted);
  margin-top: 2px;
}
.lang-actions {
  display: flex;
  align-items: center;
  gap: 6px;
}
.lang-active-pill {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 3px 8px;
  border-radius: 4px;
  background: hsl(var(--sh-success) / 0.15);
  color: var(--success);
  font-size: 11px;
  font-weight: 600;
}
.lang-del-btn:hover {
  color: var(--danger);
}

.lang-workflow-card {
  margin-top: 6px;
  padding: 11px 12px;
  border-radius: 6px;
  border: 1px dashed var(--border);
  background: var(--bg-surface);
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.lang-wf-title {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  font-weight: 600;
  color: var(--text-main);
}
.lang-wf-desc {
  margin: 0;
  font-size: 11px;
  color: var(--text-muted);
  line-height: 1.5;
}
.lang-wf-btns {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  margin-top: 2px;
}

/* Updates Tab */
.upd-ver-card {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 12px;
  border-radius: 6px;
  border: 1px solid var(--border);
  background: var(--bg-root);
}
.upd-ver-logo {
  width: 32px;
  height: 32px;
  object-fit: contain;
}
.upd-ver-name {
  font-size: 13px;
  font-weight: 600;
}
.upd-ver-sub {
  font-size: 11.5px;
  color: var(--text-muted);
}
.skip-banner {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 7px 10px;
  border-radius: 5px;
  border: 1px solid hsl(var(--sh-warning) / 0.4);
  background: hsl(var(--sh-warning) / 0.1);
  font-size: 11.5px;
  color: var(--text-main);
}
.upd-extra-row {
  display: flex;
  align-items: center;
  gap: 8px;
}
.spin {
  animation: shibaSpin 0.9s linear infinite;
}
@keyframes shibaSpin {
  from { transform: rotate(0deg); }
  to { transform: rotate(360deg); }
}
</style>
