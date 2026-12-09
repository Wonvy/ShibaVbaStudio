import { reactive, watch } from 'vue'

/** 官方文档语言：auto 跟随界面语言 */
export type DocsLangPref = 'auto' | 'zh-cn' | 'en-us'

export interface EditorPrefs {
  /** 悬停显示函数帮助 */
  hoverHelp: boolean
  /** 输入 ( 或 , 时显示参数提示 */
  signatureHelp: boolean
  /** 悬停在过程上时整块高亮代码背景（默认关闭，只显示左侧竖线） */
  hoverHighlightBlock: boolean
  /** 官方文档链接语言 */
  docsLang: DocsLangPref
}

const STORAGE_KEY = 'shiba_editor_prefs_v1'

const DEFAULTS: EditorPrefs = {
  hoverHelp: true,
  signatureHelp: true,
  hoverHighlightBlock: false,
  docsLang: 'auto',
}

function load(): EditorPrefs {
  try {
    const raw = localStorage.getItem(STORAGE_KEY)
    if (raw) return { ...DEFAULTS, ...(JSON.parse(raw) as Partial<EditorPrefs>) }
  } catch {
    // ignore broken storage
  }
  return { ...DEFAULTS }
}

/** 全局编辑器偏好（响应式，修改后自动持久化并即时生效） */
export const editorPrefs = reactive<EditorPrefs>(load())

watch(
  editorPrefs,
  (val) => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(val))
    } catch {
      // ignore quota errors
    }
  },
  { deep: true }
)
