import { computed, ref } from 'vue'
import { zhCN, type MessageKey, type LocaleMessages } from './locales/zh-CN'
import { enUS } from './locales/en-US'
import type { LanguagePackFile } from '../types/ide'

export type { MessageKey, LocaleMessages }

const STORAGE_LOCALE_KEY = 'shiba_locale'
const STORAGE_CUSTOM_PACKS_KEY = 'shiba_custom_lang_packs_v1'

const BUILTIN_DICTS: Record<string, LocaleMessages> = {
  'zh-CN': zhCN,
  'en-US': enUS,
}

export interface LocaleOption {
  code: string
  name: string
  nativeName: string
  builtIn: boolean
  author?: string
  version?: string
  translatedCount: number
  totalKeys: number
  coverage: number
}

const ALL_KEYS = Object.keys(zhCN) as MessageKey[]

function detectDefaultLocale(): string {
  const saved = typeof localStorage !== 'undefined' ? localStorage.getItem(STORAGE_LOCALE_KEY) : null
  if (saved) return saved
  const navLang = typeof navigator !== 'undefined' ? (navigator.language || '').toLowerCase() : 'zh-cn'
  return navLang.startsWith('zh') ? 'zh-CN' : 'en-US'
}

function loadLocalCustomPacks(): LanguagePackFile[] {
  try {
    const raw = localStorage.getItem(STORAGE_CUSTOM_PACKS_KEY)
    if (!raw) return []
    const parsed = JSON.parse(raw)
    return Array.isArray(parsed) ? parsed : []
  } catch {
    return []
  }
}

function persistLocalCustomPacks(packs: LanguagePackFile[]) {
  try {
    localStorage.setItem(STORAGE_CUSTOM_PACKS_KEY, JSON.stringify(packs))
  } catch {
    // ignore storage quota errors
  }
}

const activeLocaleRef = ref<string>(detectDefaultLocale())
const customPacksRef = ref<LanguagePackFile[]>(loadLocalCustomPacks())

function applyDocumentLocale(code: string) {
  if (typeof document === 'undefined') return
  document.documentElement.lang = code
  document.title = translate('app.title', undefined, code)
}

function lookupRaw(key: string, localeCode: string): string {
  if (BUILTIN_DICTS[localeCode]) {
    const dict = BUILTIN_DICTS[localeCode] as Record<string, string>
    if (dict[key] !== undefined) return dict[key]
  } else {
    const pack = customPacksRef.value.find(
      (p) => p.meta.code.toLowerCase() === localeCode.toLowerCase()
    )
    if (pack) {
      if (pack.messages[key] !== undefined && pack.messages[key].trim() !== '') {
        return pack.messages[key]
      }
      const base = pack.meta.baseLocale || 'zh-CN'
      const baseDict = (BUILTIN_DICTS[base] || zhCN) as Record<string, string>
      if (baseDict[key] !== undefined) return baseDict[key]
    }
  }
  const zh = zhCN as Record<string, string>
  return zh[key] ?? key
}

export function translate(
  key: MessageKey | string,
  params?: Record<string, string | number>,
  overrideLocale?: string
): string {
  let msg = lookupRaw(key, overrideLocale || activeLocaleRef.value)
  if (params) {
    for (const [k, v] of Object.entries(params)) {
      msg = msg.replace(new RegExp(`\\{${k}\\}`, 'g'), String(v))
    }
  }
  return msg
}

export function setLocale(code: string) {
  activeLocaleRef.value = code
  try {
    localStorage.setItem(STORAGE_LOCALE_KEY, code)
  } catch {
    // ignore
  }
  applyDocumentLocale(code)
}

export function hydrateCustomPacks(packs: LanguagePackFile[]) {
  // Merge backend disk packs with any local-only packs cleanly (backend wins on same code)
  const map = new Map<string, LanguagePackFile>()
  for (const p of customPacksRef.value) {
    map.set(p.meta.code.toLowerCase(), p)
  }
  for (const p of packs) {
    map.set(p.meta.code.toLowerCase(), p)
  }
  customPacksRef.value = Array.from(map.values()).sort((a, b) =>
    a.meta.code.localeCompare(b.meta.code)
  )
  persistLocalCustomPacks(customPacksRef.value)
  applyDocumentLocale(activeLocaleRef.value)
}

export function upsertCustomPack(pack: LanguagePackFile) {
  const next = customPacksRef.value.filter(
    (p) => p.meta.code.toLowerCase() !== pack.meta.code.toLowerCase()
  )
  next.push(pack)
  next.sort((a, b) => a.meta.code.localeCompare(b.meta.code))
  customPacksRef.value = next
  persistLocalCustomPacks(next)
}

export function removeCustomPackLocal(code: string) {
  customPacksRef.value = customPacksRef.value.filter(
    (p) => p.meta.code.toLowerCase() !== code.toLowerCase()
  )
  persistLocalCustomPacks(customPacksRef.value)
  if (activeLocaleRef.value.toLowerCase() === code.toLowerCase()) {
    setLocale('zh-CN')
  }
}

export function computePackCoverage(messages: Record<string, string>): {
  translatedCount: number
  totalKeys: number
  coverage: number
} {
  let count = 0
  for (const k of ALL_KEYS) {
    const val = messages[k]
    if (typeof val === 'string' && val.trim().length > 0) count++
  }
  const totalKeys = ALL_KEYS.length
  return {
    translatedCount: count,
    totalKeys,
    coverage: totalKeys > 0 ? Math.round((count / totalKeys) * 100) : 100,
  }
}

/** Parses and validates a user-supplied JSON language pack (full { meta, messages } or flat { key: value }). */
export function parseLanguagePackClient(
  rawJson: string,
  fallbackCode = 'custom'
): LanguagePackFile {
  const parsed = JSON.parse(rawJson) as Record<string, unknown>
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    throw new Error('Language pack root must be a JSON object')
  }
  if (parsed.messages && typeof parsed.messages === 'object' && !Array.isArray(parsed.messages)) {
    const metaRaw = (parsed.meta && typeof parsed.meta === 'object'
      ? parsed.meta
      : {}) as Record<string, unknown>
    const code = String(metaRaw.code || fallbackCode)
      .trim()
      .replace(/[^a-zA-Z0-9_-]/g, '') || 'custom'
    const name = String(metaRaw.name || code).trim() || code
    const nativeName = String(metaRaw.nativeName || name).trim() || name
    const msgs: Record<string, string> = {}
    for (const [k, v] of Object.entries(parsed.messages as Record<string, unknown>)) {
      if (typeof v === 'string') msgs[k] = v
    }
    if (Object.keys(msgs).length === 0) {
      throw new Error('Language pack messages object is empty')
    }
    return {
      meta: {
        code,
        name,
        nativeName,
        author: String(metaRaw.author || ''),
        version: String(metaRaw.version || '1.0.0'),
        baseLocale: String(metaRaw.baseLocale || 'zh-CN'),
      },
      messages: msgs,
    }
  }

  // Flat dictionary fallback
  const msgs: Record<string, string> = {}
  for (const [k, v] of Object.entries(parsed)) {
    if (typeof v === 'string') msgs[k] = v
  }
  if (Object.keys(msgs).length === 0) {
    throw new Error('No string translation entries found in JSON')
  }
  const code = fallbackCode.replace(/[^a-zA-Z0-9_-]/g, '') || 'custom'
  return {
    meta: {
      code,
      name: code,
      nativeName: code,
      author: '',
      version: '1.0.0',
      baseLocale: 'zh-CN',
    },
    messages: msgs,
  }
}

/** Builds a clean, translator-ready JSON template from zh-CN or en-US. */
export function buildLanguagePackTemplate(baseLocale: 'zh-CN' | 'en-US'): string {
  const dict = baseLocale === 'en-US' ? enUS : zhCN
  const template: LanguagePackFile = {
    meta: {
      code: baseLocale === 'en-US' ? 'custom-en' : 'custom-zh',
      name: baseLocale === 'en-US' ? 'Custom Language (Edit Me)' : '自定义语言（请修改名称）',
      nativeName: baseLocale === 'en-US' ? 'Custom Language' : '自定义语言',
      author: '',
      version: '1.0.0',
      baseLocale,
    },
    messages: { ...dict },
  }
  return JSON.stringify(template, null, 2) + '\n'
}

export const availableLocales = computed<LocaleOption[]>(() => {
  const total = ALL_KEYS.length
  const list: LocaleOption[] = [
    {
      code: 'zh-CN',
      name: 'Simplified Chinese',
      nativeName: '简体中文',
      builtIn: true,
      translatedCount: total,
      totalKeys: total,
      coverage: 100,
    },
    {
      code: 'en-US',
      name: 'English',
      nativeName: 'English',
      builtIn: true,
      translatedCount: total,
      totalKeys: total,
      coverage: 100,
    },
  ]

  for (const pack of customPacksRef.value) {
    const cov = computePackCoverage(pack.messages)
    list.push({
      code: pack.meta.code,
      name: pack.meta.name,
      nativeName: pack.meta.nativeName || pack.meta.name,
      builtIn: false,
      author: pack.meta.author,
      version: pack.meta.version,
      translatedCount: cov.translatedCount,
      totalKeys: cov.totalKeys,
      coverage: cov.coverage,
    })
  }
  return list
})

export function useI18n() {
  return {
    locale: activeLocaleRef,
    customPacks: customPacksRef,
    availableLocales,
    t: translate,
    setLocale,
  }
}

// Initialize document title & lang attribute once on module load
applyDocumentLocale(activeLocaleRef.value)
