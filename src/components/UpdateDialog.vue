<template>
  <div class="modal-backdrop" @click.self="onLater">
    <div class="modal-card update-modal">
      <div class="modal-header">
        <div class="upd-head-title">
          <img :src="shibaLogoUrl" alt="ShibaVBA" class="upd-logo" />
          <div>
            <div class="upd-title">{{ t('update.dialogTitle') }}</div>
            <div class="upd-sub">{{ info.releaseName || `ShibaVBA Studio v${info.latestVersion}` }}</div>
          </div>
        </div>
        <button class="tb-btn icon-only" :disabled="downloading" @click="onLater">
          <X :size="14" />
        </button>
      </div>

      <div class="modal-body upd-body">
        <p class="upd-lead">{{ t('update.dialogSubtitle') }}</p>

        <!-- Version Diff Strip -->
        <div class="upd-meta-strip">
          <span class="upd-pill current">{{ t('update.currentTag', { ver: info.currentVersion }) }}</span>
          <ArrowRight :size="13" class="upd-arrow" />
          <span class="upd-pill latest">{{ t('update.latestTag', { ver: info.latestVersion }) }}</span>

          <span v-if="formattedDate" class="upd-meta-item">
            {{ t('update.publishedAt', { date: formattedDate }) }}
          </span>
          <span v-if="formattedSize" class="upd-meta-item">
            {{ t('update.packageSize', { size: formattedSize }) }}
          </span>
        </div>

        <!-- Release Notes (Version Changelog) -->
        <div class="upd-notes-card">
          <div class="upd-notes-head">
            <Sparkles :size="13" />
            <span>{{ t('update.notesTitle') }}</span>
            <button
              v-if="info.htmlUrl"
              type="button"
              class="upd-link-btn"
              @click="emit('open-release', info.htmlUrl)"
            >
              <ExternalLink :size="11" />
              <span>GitHub</span>
            </button>
          </div>
          <div class="upd-notes-content" v-html="renderedNotesHtml"></div>
        </div>

        <!-- Real-time Download Progress -->
        <div v-if="downloading || downloadDone" class="upd-progress-wrap">
          <div class="upd-progress-bar">
            <div class="upd-progress-fill" :style="{ width: `${progress.percent}%` }"></div>
          </div>
          <div class="upd-progress-text">
            <span v-if="downloadDone">{{ t('update.downloadDone') }}</span>
            <span v-else>
              {{
                t('update.downloading', {
                  percent: progress.percent,
                  downloaded: formatBytes(progress.downloaded),
                })
              }}
            </span>
          </div>
        </div>

        <div v-if="errorMsg" class="upd-error">{{ errorMsg }}</div>
      </div>

      <div class="modal-footer upd-footer">
        <button
          type="button"
          class="tb-btn upd-skip-btn"
          :disabled="downloading"
          @click="emit('skip', info.latestVersion)"
        >
          {{ t('update.btnSkip') }}
        </button>

        <div class="upd-footer-right">
          <button type="button" class="tb-btn" :disabled="downloading" @click="onLater">
            {{ t('update.btnLater') }}
          </button>
          <button
            v-if="info.downloadUrl"
            type="button"
            class="tb-btn primary"
            :disabled="downloading"
            @click="emit('install', info)"
          >
            <Download :size="13" />
            <span>
              {{ downloading ? t('update.btnDownloading', { percent: progress.percent }) : t('update.btnUpdateNow') }}
            </span>
          </button>
          <button
            v-else
            type="button"
            class="tb-btn primary"
            @click="emit('open-release', info.htmlUrl)"
          >
            <ExternalLink :size="13" />
            <span>{{ t('update.btnOpenRelease') }}</span>
          </button>
        </div>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed } from 'vue'
import { ArrowRight, Download, ExternalLink, Sparkles, X } from 'lucide-vue-next'
import shibaLogoUrl from '../assets/shibavba-logo.png'
import type { DownloadProgressEvent, UpdateCheckResult } from '../types/ide'
import { useI18n } from '../i18n'

const { t } = useI18n()

const props = defineProps<{
  info: UpdateCheckResult
  downloading: boolean
  downloadDone: boolean
  progress: DownloadProgressEvent
  errorMsg?: string
}>()

const emit = defineEmits<{
  (e: 'later'): void
  (e: 'skip', version: string): void
  (e: 'install', info: UpdateCheckResult): void
  (e: 'open-release', url: string): void
}>()

function onLater() {
  if (props.downloading) return
  emit('later')
}

function formatBytes(bytes?: number | null): string {
  if (!bytes || bytes <= 0) return ''
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

const formattedSize = computed(() => formatBytes(props.info.assetSize))

const formattedDate = computed(() => {
  if (!props.info.publishedAt) return ''
  const d = new Date(props.info.publishedAt)
  if (Number.isNaN(d.getTime())) return props.info.publishedAt.slice(0, 10)
  return d.toISOString().slice(0, 10)
})

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function renderInlineMarkdown(line: string): string {
  return escapeHtml(line)
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/`([^`]+)`/g, '<code>$1</code>')
}

const renderedNotesHtml = computed(() => {
  const raw = (props.info.releaseNotes || '').trim()
  if (!raw) {
    return `<p>${escapeHtml(t('update.noNotes'))}</p>`
  }
  const lines = raw.replace(/\r\n/g, '\n').split('\n')
  const out: string[] = []
  let inList = false

  const closeList = () => {
    if (inList) {
      out.push('</ul>')
      inList = false
    }
  }

  for (const rawLine of lines) {
    const line = rawLine.trim()
    if (!line) {
      closeList()
      continue
    }
    if (line.startsWith('### ')) {
      closeList()
      out.push(`<h4>${renderInlineMarkdown(line.slice(4))}</h4>`)
    } else if (line.startsWith('## ')) {
      closeList()
      out.push(`<h3>${renderInlineMarkdown(line.slice(3))}</h3>`)
    } else if (line.startsWith('# ')) {
      closeList()
      out.push(`<h3>${renderInlineMarkdown(line.slice(2))}</h3>`)
    } else if (/^[-*•]\s+/.test(line)) {
      if (!inList) {
        out.push('<ul>')
        inList = true
      }
      out.push(`<li>${renderInlineMarkdown(line.replace(/^[-*•]\s+/, ''))}</li>`)
    } else {
      closeList()
      out.push(`<p>${renderInlineMarkdown(line)}</p>`)
    }
  }
  closeList()
  return out.join('')
})
</script>

<style scoped>
.update-modal {
  width: 560px;
  max-width: 92vw;
}
.upd-head-title {
  display: flex;
  align-items: center;
  gap: 10px;
}
.upd-logo {
  width: 30px;
  height: 30px;
  object-fit: contain;
}
.upd-title {
  font-size: 13.5px;
  font-weight: 600;
  color: var(--text-main);
}
.upd-sub {
  font-size: 11px;
  color: var(--text-muted);
}
.upd-body {
  display: flex;
  flex-direction: column;
  gap: 12px;
}
.upd-lead {
  margin: 0;
  font-size: 12px;
  color: var(--text-muted);
  line-height: 1.5;
}
.upd-meta-strip {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 7px;
}
.upd-pill {
  padding: 2px 8px;
  border-radius: 99px;
  font-size: 11px;
  font-weight: 600;
  font-family: var(--ui-font-mono);
}
.upd-pill.current {
  background: var(--bg-hover);
  color: var(--text-muted);
  border: 1px solid var(--border);
}
.upd-pill.latest {
  background: hsl(var(--sh-primary) / 0.16);
  color: var(--accent);
  border: 1px solid hsl(var(--sh-primary) / 0.4);
}
.upd-arrow {
  color: var(--text-muted);
}
.upd-meta-item {
  font-size: 11px;
  color: var(--text-muted);
  margin-left: 4px;
}

.upd-notes-card {
  border: 1px solid var(--border);
  border-radius: 6px;
  background: var(--bg-root);
  overflow: hidden;
}
.upd-notes-head {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 7px 10px;
  font-size: 11.5px;
  font-weight: 600;
  color: var(--text-main);
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
}
.upd-link-btn {
  margin-left: auto;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 7px;
  border-radius: 4px;
  border: 1px solid var(--border);
  background: transparent;
  color: var(--text-muted);
  font-size: 11px;
}
.upd-link-btn:hover {
  background: var(--bg-hover);
  color: var(--text-main);
}
.upd-notes-content {
  max-height: 240px;
  overflow-y: auto;
  padding: 10px 14px;
  font-size: 12px;
  line-height: 1.6;
  color: var(--text-main);
}
.upd-notes-content :deep(h3),
.upd-notes-content :deep(h4) {
  margin: 8px 0 4px;
  font-size: 12.5px;
  font-weight: 600;
  color: var(--text-main);
}
.upd-notes-content :deep(h3:first-child),
.upd-notes-content :deep(h4:first-child) {
  margin-top: 0;
}
.upd-notes-content :deep(p) {
  margin: 4px 0;
}
.upd-notes-content :deep(ul) {
  margin: 4px 0 8px;
  padding-left: 18px;
}
.upd-notes-content :deep(li) {
  margin: 3px 0;
}
.upd-notes-content :deep(code) {
  padding: 1px 4px;
  border-radius: 3px;
  background: var(--bg-hover);
  font-family: var(--ui-font-mono);
  font-size: 11px;
}

.upd-progress-wrap {
  display: flex;
  flex-direction: column;
  gap: 5px;
}
.upd-progress-bar {
  width: 100%;
  height: 7px;
  border-radius: 99px;
  background: var(--bg-hover);
  overflow: hidden;
}
.upd-progress-fill {
  height: 100%;
  background: var(--accent);
  transition: width 0.15s ease;
}
.upd-progress-text {
  font-size: 11px;
  color: var(--text-muted);
}
.upd-error {
  padding: 7px 10px;
  border-radius: 4px;
  font-size: 11.5px;
  background: hsl(var(--sh-destructive) / 0.12);
  border: 1px solid hsl(var(--sh-destructive) / 0.35);
  color: var(--danger);
}
.upd-footer {
  justify-content: space-between;
}
.upd-skip-btn {
  color: var(--text-muted);
}
.upd-footer-right {
  display: flex;
  align-items: center;
  gap: 8px;
}
</style>
