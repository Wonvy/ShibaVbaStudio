<template>
  <aside class="ai-panel">
    <div class="ai-head" :class="{ embedded }">
      <span v-if="!embedded"><Wand2 :size="13" /> {{ t('ai.title') }}</span>
      <span v-else class="ai-head-sub">{{ activeName }}</span>
      <div style="display: flex; gap: 4px">
        <button class="tb-btn icon-only" title="配置 API Key" @click="showConfig = !showConfig">
          <Settings :size="12" />
        </button>
        <button v-if="!embedded" class="tb-btn icon-only" @click="emit('close')">×</button>
      </div>
    </div>

    <div v-if="showConfig" class="ai-cfg">
      <label>API Base URL (OpenAI 兼容，支持 DeepSeek / Ollama / OpenAI)</label>
      <input v-model="baseUrl" placeholder="https://api.deepseek.com/v1" />
      <label>Model</label>
      <input v-model="modelName" placeholder="deepseek-chat" />
      <label>API Key</label>
      <input v-model="apiKey" type="password" placeholder="sk-..." />
      <button class="tb-btn primary" @click="saveConfig">保存配置</button>
    </div>

    <div class="ai-messages">
      <div v-for="(m, i) in messages" :key="i" class="ai-msg" :class="m.role">
        <div class="ai-role">{{ m.role === 'user' ? '你' : 'Shiba AI' }}</div>
        <pre class="ai-content">{{ m.content }}</pre>
        <div v-if="m.codeBlock" class="ai-apply-row">
          <button class="tb-btn primary" @click="emit('apply-code', m.codeBlock)">{{ t('ai.applyCode') }}</button>
        </div>
        <div v-if="m.formLayout" class="ai-apply-row">
          <button class="tb-btn success" @click="emit('apply-form', m.formLayout)">{{ t('ai.applyForm') }}</button>
        </div>
      </div>
      <div v-if="messages.length === 0" class="ai-empty">
        试试让 AI 帮你：<br />
        • “把这段代码改成 Mac 兼容版本”<br />
        • “帮我生成一个带透明度滑块、圆角滑块和应用按钮的跨平台窗体”<br />
        • “把选中的多个图形按网格均匀排布”
      </div>
    </div>

    <div class="ai-input-wrap">
      <textarea
        v-model="prompt"
        rows="3"
        :placeholder="t('ai.placeholder')"
        @keydown.ctrl.enter.prevent="send"
        @keydown.meta.enter.prevent="send"
      ></textarea>
      <button class="tb-btn primary" :disabled="loading || !prompt.trim()" @click="send">
        {{ loading ? '...' : t('ai.send') }}
      </button>
    </div>
  </aside>
</template>

<script setup lang="ts">
import { ref } from 'vue'
import { Settings, Wand2 } from 'lucide-vue-next'
import type { UserFormLayout } from '../types/ide'
import { useI18n } from '../i18n'
const { t } = useI18n()

const props = defineProps<{
  activeName: string
  activeCode: string
  isForm: boolean
  /** 嵌入右侧标签侧栏时隐藏自带标题与关闭按钮 */
  embedded?: boolean
}>()

const emit = defineEmits<{
  (e: 'close'): void
  (e: 'apply-code', code: string): void
  (e: 'apply-form', layout: UserFormLayout): void
}>()

interface ChatMsg {
  role: 'user' | 'assistant'
  content: string
  codeBlock?: string
  formLayout?: UserFormLayout
}

const showConfig = ref(false)
const baseUrl = ref(localStorage.getItem('shiba_ai_url') || 'https://api.deepseek.com/v1')
const modelName = ref(localStorage.getItem('shiba_ai_model') || 'deepseek-chat')
const apiKey = ref(localStorage.getItem('shiba_ai_key') || '')
const prompt = ref('')
const loading = ref(false)
const messages = ref<ChatMsg[]>([])

function saveConfig() {
  localStorage.setItem('shiba_ai_url', baseUrl.value.trim())
  localStorage.setItem('shiba_ai_model', modelName.value.trim())
  localStorage.setItem('shiba_ai_key', apiKey.value.trim())
  showConfig.value = false
}

async function send() {
  const q = prompt.value.trim()
  if (!q || loading.value) return
  messages.value.push({ role: 'user', content: q })
  prompt.value = ''

  if (!apiKey.value.trim()) {
    showConfig.value = true
    messages.value.push({
      role: 'assistant',
      content: '请先在上方设置你的 OpenAI 兼容 API Key（如 DeepSeek / OpenAI / 本地 Ollama）。',
    })
    return
  }

  loading.value = true
  try {
    const sys = `你是 ShibaVBA Studio 跨平台 VBA 专家（同时兼容 Windows & macOS Office）。
严禁使用 Windows 专用 ActiveX（MSComctlLib）或无保护 Win32 API。
如需滑块/列表/进度条/开关/扁平按钮，请使用纯 MSForms 自绘控件 ShibaSlider / ShibaListView / ShibaProgressBar / ShibaSwitch / ShibaFlatButton。
如需生成代码请包裹在 \`\`\`vba ... \`\`\` 中；如需生成窗体布局请包裹在 \`\`\`json ... \`\`\` 中（符合 UserFormLayout 格式）。
当前组件: ${props.activeName} (${props.isForm ? 'UserForm' : 'Module'})`

    const res = await fetch(`${baseUrl.value.replace(/\/$/, '')}/chat/completions`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${apiKey.value.trim()}`,
      },
      body: JSON.stringify({
        model: modelName.value.trim(),
        messages: [
          { role: 'system', content: sys },
          { role: 'user', content: `当前代码:\n\`\`\`vba\n${props.activeCode.slice(0, 4000)}\n\`\`\`\n\n用户需求: ${q}` },
        ],
      }),
    })
    if (!res.ok) throw new Error(`HTTP ${res.status}: ${await res.text()}`)
    const data = await res.json()
    const reply: string = data?.choices?.[0]?.message?.content || '(无返回内容)'
    const vbaMatch = reply.match(/```(?:vba|vb)\s*([\s\S]*?)```/i)
    const jsonMatch = reply.match(/```json\s*([\s\S]*?)```/i)
    let parsedLayout: UserFormLayout | undefined
    if (jsonMatch) {
      try {
        const obj = JSON.parse(jsonMatch[1])
        if (obj && Array.isArray(obj.controls)) parsedLayout = obj
      } catch {
        // ignore invalid json
      }
    }
    messages.value.push({
      role: 'assistant',
      content: reply,
      codeBlock: vbaMatch ? vbaMatch[1].trim() : undefined,
      formLayout: parsedLayout,
    })
  } catch (err) {
    messages.value.push({ role: 'assistant', content: `请求失败: ${String(err)}` })
  } finally {
    loading.value = false
  }
}
</script>

<style scoped>
.ai-panel {
  width: 100%;
  height: 100%;
  flex-shrink: 0;
  background: var(--bg-sidebar);
  display: flex;
  flex-direction: column;
  min-height: 0;
}
.ai-head {
  height: 36px;
  padding: 0 10px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid var(--border);
  background: var(--bg-surface);
  font-weight: 600;
  font-size: 12px;
}
.ai-head span { display: inline-flex; align-items: center; gap: 5px; }
.ai-head.embedded {
  height: 30px;
  background: transparent;
  font-weight: 400;
}
.ai-head-sub {
  font-size: 11px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.ai-cfg {
  padding: 10px;
  border-bottom: 1px solid var(--border);
  display: flex;
  flex-direction: column;
  gap: 6px;
  font-size: 11px;
  background: var(--bg-root);
}
.ai-cfg input {
  height: 26px;
  padding: 0 7px;
  border-radius: 4px;
  border: 1px solid var(--border);
  background: var(--bg-sidebar);
}
.ai-messages {
  flex: 1;
  overflow-y: auto;
  padding: 10px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.ai-msg {
  padding: 8px 10px;
  border-radius: 6px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
}
.ai-msg.user { background: var(--bg-active); color: var(--vsc-list-active-fg); border-color: hsl(var(--sh-primary) / 0.5); }
.ai-role { font-size: 10.5px; font-weight: 600; color: var(--accent); margin-bottom: 4px; }
.ai-content {
  margin: 0;
  white-space: pre-wrap;
  word-break: break-word;
  font-family: var(--ui-font-family);
  font-size: 11.5px;
  line-height: 1.5;
}
.ai-apply-row { margin-top: 8px; }
.ai-empty { font-size: 11.5px; color: var(--text-muted); line-height: 1.8; padding: 12px 4px; }
.ai-input-wrap {
  padding: 8px;
  border-top: 1px solid var(--border);
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.ai-input-wrap textarea {
  resize: none;
  padding: 7px;
  border-radius: 5px;
  border: 1px solid var(--border);
  background: var(--bg-root);
  font-size: 12px;
}
</style>
