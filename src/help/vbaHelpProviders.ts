import * as monaco from 'monaco-editor'
import { parseVbaOutline, type VbaOutlineSymbol } from '../utils/vbaOutline'
import { editorPrefs } from '../utils/editorPrefs'
import { translate as t, useI18n } from '../i18n'
import {
  VBA_HELP_ENTRIES,
  getOfficialDocUrl,
  lookupVbaHelp,
  resolveDocsLang,
  type VbaHelpEntry,
} from './vbaDocs'

/** 由 App 注入：打开外部链接、在右侧打开帮助面板、跳转到某行 */
export interface VbaHelpHost {
  openExternal: (url: string) => void
  showHelp: (word: string) => void
  revealLine: (line: number) => void
}

let host: VbaHelpHost | null = null

export function setVbaHelpHost(h: VbaHelpHost) {
  host = h
}

const { locale } = useI18n()

function isZh() {
  return locale.value.toLowerCase().startsWith('zh')
}

export function docsLang() {
  return resolveDocsLang(editorPrefs.docsLang, locale.value)
}

/** 当前界面语言下条目的说明文字 */
export function entrySummary(e: VbaHelpEntry) {
  return isZh() ? e.zh : e.en
}

function cmdLink(id: string, args: unknown[]) {
  return `command:${id}?${encodeURIComponent(JSON.stringify(args))}`
}

/** 简单判断某列是否位于注释或字符串字面量中 */
function isInCommentOrString(line: string, column: number): boolean {
  let inStr = false
  for (let i = 0; i < column - 1 && i < line.length; i++) {
    const ch = line[i]
    if (ch === '"') inStr = !inStr
    else if (!inStr && ch === "'") return true
  }
  if (inStr) return true
  return /^\s*Rem\s/i.test(line)
}

/** 取过程定义上方紧邻的 ' 注释行作为文档说明 */
function leadingComments(model: monaco.editor.ITextModel, startLine: number): string[] {
  const out: string[] = []
  for (let ln = startLine - 1; ln >= 1 && out.length < 12; ln--) {
    const text = model.getLineContent(ln).trim()
    if (!text.startsWith("'")) break
    out.unshift(text.replace(/^'+\s?/, ''))
  }
  return out
}

function findUserSymbol(model: monaco.editor.ITextModel, word: string): VbaOutlineSymbol | null {
  const w = word.toLowerCase()
  const syms = parseVbaOutline(model.getValue())
  return (
    syms.find((s) => s.name.toLowerCase() === w && s.kind !== 'field') ||
    syms.find((s) => s.name.toLowerCase() === w) ||
    null
  )
}

/** 帮助条目 → Markdown（悬停与补全共用） */
export function entryMarkdown(e: VbaHelpEntry, opts: { links: boolean }): string {
  const parts: string[] = []
  parts.push('```vba\n' + e.signature + '\n```')
  parts.push(entrySummary(e))
  if (e.params?.length) {
    parts.push(
      `**${t('help.params')}**\n\n` +
        e.params.map(([n, zh, en]) => `- \`${n}\` — ${isZh() ? zh : en}`).join('\n')
    )
  }
  if (e.returns) parts.push(`**${t('help.returns')}** ${isZh() ? e.returns[0] : e.returns[1]}`)
  if (opts.links) {
    const links: string[] = []
    const url = getOfficialDocUrl(e, docsLang())
    if (url) links.push(`[${t('help.openOfficial')} ↗](${url})`)
    links.push(`[${t('help.openInPanel')}](${cmdLink('shiba.showHelp', [e.name])})`)
    parts.push(links.join(' · '))
  }
  return parts.join('\n\n')
}

/** 找到光标所在调用的函数名与当前参数序号 */
function findCallContext(
  textBefore: string
): { name: string; argIndex: number; openIdx: number } | null {
  let depth = 0
  let commas = 0
  let inStr = false
  // 从光标向前扫描，跳过字符串字面量中的括号和逗号
  for (let i = textBefore.length - 1; i >= 0; i--) {
    const ch = textBefore[i]
    if (ch === '"') {
      inStr = !inStr
      continue
    }
    if (inStr) continue
    if (ch === ')') depth++
    else if (ch === '(') {
      if (depth === 0) {
        const m = /([A-Za-z_一-鿿][\w一-鿿]*\$?)\s*$/.exec(textBefore.slice(0, i))
        if (!m) return null
        return { name: m[1], argIndex: commas, openIdx: i }
      }
      depth--
    } else if (ch === ',' && depth === 0) commas++
  }
  // 无括号的语句式调用：MsgBox "x", vbOKOnly
  const m = /^\s*(?:Call\s+)?([A-Za-z_一-鿿][\w一-鿿]*\$?)\s+(?!=)/.exec(textBefore)
  if (m) return { name: m[1], argIndex: commas, openIdx: -1 }
  return null
}

/** 去掉参数两侧的空白与可选参数方括号 */
function trimRange(s: string, a: number, b: number): [number, number] {
  while (a < b && /[\s\[,]/.test(s[a])) a++
  while (b > a && /[\s\]]/.test(s[b - 1])) b--
  return [a, b]
}

/** 把签名括号内的参数按顶层逗号拆开，返回每个参数在签名中的 [start, end) 偏移 */
function splitTopLevelParams(signature: string): Array<[number, number]> {
  const open = signature.indexOf('(')
  if (open < 0) return []
  let depthParen = 0
  let close = -1
  for (let i = open; i < signature.length; i++) {
    if (signature[i] === '(') depthParen++
    else if (signature[i] === ')') {
      depthParen--
      if (depthParen === 0) {
        close = i
        break
      }
    }
  }
  if (close < 0) return []
  const res: Array<[number, number]> = []
  let start = open + 1
  let depth = 0
  for (let i = open + 1; i <= close; i++) {
    const ch = signature[i]
    if (ch === '(' && i !== open) depth++
    else if (ch === ')' && i !== close) depth--
    if ((ch === ',' && depth === 0) || i === close) {
      const [a, b] = trimRange(signature, start, i)
      if (b > a) res.push([a, b])
      start = i + 1
    }
  }
  return res
}

let registered = false

export function registerVbaHelpProviders() {
  if (registered) return
  registered = true

  // 外部链接统一交给宿主（Tauri 中用系统浏览器打开）
  monaco.editor.registerLinkOpener({
    open(resource) {
      const scheme = resource.scheme
      if ((scheme === 'http' || scheme === 'https') && host) {
        host.openExternal(resource.toString(true))
        return true
      }
      return false
    },
  })

  monaco.editor.registerCommand('shiba.showHelp', (_accessor, word: string) => {
    host?.showHelp(word)
  })
  monaco.editor.registerCommand('shiba.revealLine', (_accessor, line: number) => {
    host?.revealLine(line)
  })

  // F1 交给 ShibaVBA 帮助；命令面板改用 Ctrl/Cmd+Shift+P
  monaco.editor.addKeybindingRules([
    { keybinding: monaco.KeyCode.F1, command: '-editor.action.quickCommand' },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyP,
      command: 'editor.action.quickCommand',
    },
  ])

  monaco.languages.registerHoverProvider('vba', {
    provideHover(model, position) {
      if (!editorPrefs.hoverHelp) return null
      const word = model.getWordAtPosition(position)
      if (!word) return null
      const lineText = model.getLineContent(position.lineNumber)
      if (isInCommentOrString(lineText, word.startColumn)) return null

      const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn)

      // 1) 用户在当前文件中定义的过程 / 常量 / 类型（优先，避免与同名内置混淆）
      const sym = findUserSymbol(model, word.word)
      if (sym && sym.startLine !== position.lineNumber) {
        const comments = leadingComments(model, sym.startLine)
        const md: string[] = ['```vba\n' + sym.signature + '\n```']
        if (comments.length) md.push(comments.join('  \n'))
        md.push(
          `${t('help.userDefined', { line: sym.startLine })} · [${t('help.gotoDefinition')}](${cmdLink(
            'shiba.revealLine',
            [sym.startLine]
          )})`
        )
        return { range, contents: [{ value: md.join('\n\n'), isTrusted: true }] }
      }

      // 2) 内置 VBA / PowerPoint / Shiba 运行时帮助；`Debug.Print` 这类成员访问时也尝试前一段
      let entry = lookupVbaHelp(word.word)
      if (!entry && word.startColumn > 2 && lineText[word.startColumn - 2] === '.') {
        const prev = /([A-Za-z_]\w*)\.$/.exec(lineText.slice(0, word.startColumn - 1))
        if (prev) entry = lookupVbaHelp(prev[1])
      }
      if (!entry) return null
      return {
        range,
        contents: [{ value: entryMarkdown(entry, { links: true }), isTrusted: true }],
      }
    },
  })

  monaco.languages.registerSignatureHelpProvider('vba', {
    signatureHelpTriggerCharacters: ['(', ',', ' '],
    signatureHelpRetriggerCharacters: [','],
    provideSignatureHelp(model, position) {
      if (!editorPrefs.signatureHelp) return null
      const lineText = model.getLineContent(position.lineNumber)
      const before = lineText.slice(0, position.column - 1)
      if (isInCommentOrString(lineText, position.column)) return null
      const ctx = findCallContext(before)
      if (!ctx) return null

      let label = ''
      let documentation = ''
      let paramDocs: string[] = []
      const entry = lookupVbaHelp(ctx.name)
      if (entry && (entry.category === 'function' || entry.category === 'shiba')) {
        label = entry.signature.split('\n')[0].split('  |  ')[0]
        documentation = entrySummary(entry)
        paramDocs = (entry.params || []).map(([, zh, en]) => (isZh() ? zh : en))
      } else {
        const sym = findUserSymbol(model, ctx.name)
        if (!sym || !(sym.kind === 'sub' || sym.kind === 'function' || sym.kind === 'declare')) return null
        label = sym.signature
        documentation = leadingComments(model, sym.startLine).join('\n')
      }
      // 语句式调用（无括号）时，只有函数名后已输入空格才提示
      if (ctx.openIdx < 0 && !label.includes('(')) return null

      const offsets = splitTopLevelParams(label)
      if (offsets.length === 0) return null
      return {
        value: {
          activeSignature: 0,
          activeParameter: Math.min(ctx.argIndex, offsets.length - 1),
          signatures: [
            {
              label,
              documentation,
              parameters: offsets.map((rng, i) => ({
                label: rng,
                documentation: paramDocs[i] || undefined,
              })),
            },
          ],
        },
        dispose() {},
      }
    },
  })
}

/** 内置帮助条目生成的补全项（不含带空格的复合语句名） */
export function helpCompletionItems(
  range: monaco.IRange,
  exclude: Set<string>
): monaco.languages.CompletionItem[] {
  const kindOf = (e: VbaHelpEntry) => {
    switch (e.category) {
      case 'function':
      case 'shiba':
        return monaco.languages.CompletionItemKind.Function
      case 'statement':
        return monaco.languages.CompletionItemKind.Keyword
      default:
        return monaco.languages.CompletionItemKind.Class
    }
  }
  return VBA_HELP_ENTRIES.filter((e) => !/\s/.test(e.name) && !exclude.has(e.name.toLowerCase())).map((e) => ({
    label: e.name,
    kind: kindOf(e),
    insertText: e.name,
    detail: e.signature.split('\n')[0],
    documentation: { value: entryMarkdown(e, { links: false }) },
    range,
  }))
}
