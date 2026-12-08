export type VbaSymbolKind =
  | 'sub'
  | 'function'
  | 'property'
  | 'type'
  | 'enum'
  | 'const'
  | 'declare'
  | 'event'
  | 'field'

export interface VbaOutlineSymbol {
  id: string
  name: string
  kind: VbaSymbolKind
  visibility: 'Public' | 'Private' | 'Friend' | 'Default'
  params: string
  returnType: string
  signature: string
  startLine: number
  endLine: number
  /** Whether this symbol is a macro / procedure block (Sub / Function / Property) */
  isMacro: boolean
  /** Whether it can be directly invoked as a zero-arg macro from the IDE */
  isDirectlyRunnable: boolean
}

const PROC_START_RE =
  /^\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)\s*(\([^)]*\))?(?:\s+As\s+([A-Za-z0-9_.\u4e00-\u9fff()]+))?/i
const PROC_END_RE = /^\s*End\s+(Sub|Function|Property)\b/i
const TYPE_START_RE = /^\s*(?:(Public|Private)\s+)?Type\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)/i
const TYPE_END_RE = /^\s*End\s+Type\b/i
const ENUM_START_RE = /^\s*(?:(Public|Private)\s+)?Enum\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)/i
const ENUM_END_RE = /^\s*End\s+Enum\b/i
const DECLARE_RE =
  /^\s*(?:(Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(Sub|Function)\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)/i
const CONST_RE =
  /^\s*(?:(Public|Private|Global)\s+)?Const\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)(?:\s+As\s+([A-Za-z0-9_.]+))?/i
const EVENT_RE = /^\s*(?:(Public)\s+)?Event\s+([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)\s*(\([^)]*\))?/i
const FIELD_RE =
  /^\s*(Public|Private|Dim|Global)\s+(WithEvents\s+)?([A-Za-z_\u4e00-\u9fff][\w\u4e00-\u9fff]*)(?:\([^)]*\))?(?:\s+As\s+(?:New\s+)?([A-Za-z0-9_.\u4e00-\u9fff]+))?/i

function normalizeVis(raw?: string): 'Public' | 'Private' | 'Friend' | 'Default' {
  if (!raw) return 'Default'
  const l = raw.toLowerCase()
  if (l === 'private') return 'Private'
  if (l === 'friend') return 'Friend'
  if (l === 'public' || l === 'global') return 'Public'
  return 'Default'
}

/** Checks if a parameter list string like `()` or `(Optional ByVal x As Long = 0)` can be called with 0 arguments. */
function hasOnlyOptionalOrNoParams(paramsRaw: string): boolean {
  const inner = paramsRaw.replace(/^\(/, '').replace(/\)$/, '').trim()
  if (!inner) return true
  return inner.split(',').every((part) => /\bOptional\b/i.test(part))
}

/**
 * Parses VBA module / class / form code into a structured list of code outline nodes
 * with exact `[startLine, endLine]` ranges for live cursor/mouse macro highlighting.
 */
export function parseVbaOutline(code: string): VbaOutlineSymbol[] {
  const lines = code.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n')
  const symbols: VbaOutlineSymbol[] = []

  let openBlock: {
    symbol: VbaOutlineSymbol
    endKind: 'sub' | 'function' | 'property' | 'type' | 'enum'
  } | null = null

  for (let i = 0; i < lines.length; i++) {
    const lineNo = i + 1
    const raw = lines[i]
    const trimmed = raw.trim()
    if (!trimmed || trimmed.startsWith("'") || /^Rem\b/i.test(trimmed) || trimmed.startsWith('#')) {
      continue
    }

    // Check closing of currently open block
    if (openBlock) {
      const mProcEnd = trimmed.match(PROC_END_RE)
      if (mProcEnd && mProcEnd[1].toLowerCase() === openBlock.endKind) {
        openBlock.symbol.endLine = lineNo
        openBlock = null
        continue
      }
      if (openBlock.endKind === 'type' && TYPE_END_RE.test(trimmed)) {
        openBlock.symbol.endLine = lineNo
        openBlock = null
        continue
      }
      if (openBlock.endKind === 'enum' && ENUM_END_RE.test(trimmed)) {
        openBlock.symbol.endLine = lineNo
        openBlock = null
        continue
      }
      // Inside a procedure/type/enum body — skip local Dim/Const declarations
      continue
    }

    // 1. Declare PtrSafe Sub/Function (check before PROC_START_RE)
    const mDec = trimmed.match(DECLARE_RE)
    if (mDec) {
      const vis = normalizeVis(mDec[1])
      const name = mDec[3]
      symbols.push({
        id: `declare:${name}:${lineNo}`,
        name,
        kind: 'declare',
        visibility: vis,
        params: '',
        returnType: '',
        signature: `Declare ${mDec[2]} ${name}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      })
      continue
    }

    // 2. Sub / Function / Property
    const mProc = trimmed.match(PROC_START_RE)
    if (mProc) {
      const vis = normalizeVis(mProc[1])
      const kwRaw = mProc[2].toLowerCase()
      const kind: VbaSymbolKind = kwRaw.startsWith('property')
        ? 'property'
        : kwRaw === 'function'
        ? 'function'
        : 'sub'
      const endKind = kind === 'property' ? 'property' : kind === 'function' ? 'function' : 'sub'
      const name = mProc[3]
      const params = (mProc[4] || '()').trim()
      const returnType = (mProc[5] || '').trim()
      const canRun = (kind === 'sub' || kind === 'function') && hasOnlyOptionalOrNoParams(params)
      const sym: VbaOutlineSymbol = {
        id: `${kind}:${name}:${lineNo}`,
        name,
        kind,
        visibility: vis,
        params,
        returnType,
        signature: `${name}${params}${returnType ? ' As ' + returnType : ''}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: true,
        isDirectlyRunnable: canRun,
      }
      symbols.push(sym)
      openBlock = { symbol: sym, endKind }
      continue
    }

    // 3. Type ... End Type
    const mType = trimmed.match(TYPE_START_RE)
    if (mType) {
      const sym: VbaOutlineSymbol = {
        id: `type:${mType[2]}:${lineNo}`,
        name: mType[2],
        kind: 'type',
        visibility: normalizeVis(mType[1]),
        params: '',
        returnType: '',
        signature: `Type ${mType[2]}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      }
      symbols.push(sym)
      openBlock = { symbol: sym, endKind: 'type' }
      continue
    }

    // 4. Enum ... End Enum
    const mEnum = trimmed.match(ENUM_START_RE)
    if (mEnum) {
      const sym: VbaOutlineSymbol = {
        id: `enum:${mEnum[2]}:${lineNo}`,
        name: mEnum[2],
        kind: 'enum',
        visibility: normalizeVis(mEnum[1]),
        params: '',
        returnType: '',
        signature: `Enum ${mEnum[2]}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      }
      symbols.push(sym)
      openBlock = { symbol: sym, endKind: 'enum' }
      continue
    }

    // 5. Event
    const mEvent = trimmed.match(EVENT_RE)
    if (mEvent) {
      symbols.push({
        id: `event:${mEvent[2]}:${lineNo}`,
        name: mEvent[2],
        kind: 'event',
        visibility: normalizeVis(mEvent[1]),
        params: mEvent[3] || '()',
        returnType: '',
        signature: `Event ${mEvent[2]}${mEvent[3] || '()'}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      })
      continue
    }

    // 6. Module-level Const
    const mConst = trimmed.match(CONST_RE)
    if (mConst) {
      symbols.push({
        id: `const:${mConst[2]}:${lineNo}`,
        name: mConst[2],
        kind: 'const',
        visibility: normalizeVis(mConst[1]),
        params: '',
        returnType: mConst[3] || '',
        signature: mConst[3] ? `${mConst[2]} As ${mConst[3]}` : mConst[2],
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      })
      continue
    }

    // 7. Module-level WithEvents / Public / Private variable
    const mField = trimmed.match(FIELD_RE)
    if (mField) {
      const isWithEvents = Boolean(mField[2])
      const name = mField[3]
      const fieldType = mField[4] || ''
      symbols.push({
        id: `field:${name}:${lineNo}`,
        name,
        kind: 'field',
        visibility: normalizeVis(mField[1]),
        params: '',
        returnType: fieldType,
        signature: `${isWithEvents ? 'WithEvents ' : ''}${name}${fieldType ? ' As ' + fieldType : ''}`,
        startLine: lineNo,
        endLine: lineNo,
        isMacro: false,
        isDirectlyRunnable: false,
      })
    }
  }

  // Close any unclosed block gracefully at EOF
  if (openBlock) {
    openBlock.symbol.endLine = lines.length
  }

  return symbols
}

/** Finds the outline symbol whose `[startLine, endLine]` span encloses `line`. */
export function findSymbolAtLine(symbols: VbaOutlineSymbol[], line: number | null): VbaOutlineSymbol | null {
  if (!line || line < 1) return null
  // Prefer enclosing multi-line blocks (Sub/Function/Property/Type/Enum) or exact single-line match
  for (const sym of symbols) {
    if (line >= sym.startLine && line <= sym.endLine) {
      return sym
    }
  }
  return null
}

export function getSymbolKindLabel(kind: VbaSymbolKind): string {
  switch (kind) {
    case 'sub':
      return '宏'
    case 'function':
      return '函数'
    case 'property':
      return '属性'
    case 'type':
      return '类型'
    case 'enum':
      return '枚举'
    case 'const':
      return '常量'
    case 'declare':
      return 'API'
    case 'event':
      return '事件'
    case 'field':
      return '变量'
  }
}
