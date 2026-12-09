import * as monaco from 'monaco-editor'
import { parseVbaOutline } from './vbaOutline'
import { helpCompletionItems, registerVbaHelpProviders } from '../help/vbaHelpProviders'

let registered = false

export function registerVbaLanguage() {
  if (registered) return
  registered = true

  monaco.languages.register({ id: 'vba', extensions: ['.bas', '.cls', '.vba', '.frm'] })

  monaco.languages.setMonarchTokensProvider('vba', {
    ignoreCase: true,
    defaultToken: '',
    keywords: [
      'Option', 'Explicit', 'Compare', 'Base', 'Private', 'Public', 'Friend', 'Global',
      'Static', 'Dim', 'ReDim', 'Preserve', 'Const', 'As', 'New', 'Set', 'Let', 'Get',
      'Sub', 'Function', 'Property', 'End', 'Exit', 'Call', 'ByVal', 'ByRef', 'Optional',
      'ParamArray', 'WithEvents', 'Event', 'RaiseEvent', 'Implements',
      'If', 'Then', 'Else', 'ElseIf', 'Select', 'Case', 'For', 'To', 'Step', 'Next', 'Each', 'In',
      'Do', 'While', 'Until', 'Loop', 'Wend', 'With', 'GoTo', 'GoSub', 'Return', 'Resume',
      'On', 'Error', 'And', 'Or', 'Not', 'Xor', 'Mod', 'Is', 'Like', 'True', 'False', 'Nothing',
      'Empty', 'Null', 'Me', 'Declare', 'PtrSafe', 'Lib', 'Alias', 'Type', 'Enum', 'Attribute',
    ],
    typeKeywords: [
      'Boolean', 'Byte', 'Integer', 'Long', 'LongPtr', 'LongLong', 'Single', 'Double',
      'Currency', 'Decimal', 'Date', 'String', 'Variant', 'Object', 'Collection',
      'Presentation', 'Slide', 'Shape', 'ShapeRange', 'TextRange', 'Font', 'ColorFormat',
      'IRibbonControl', 'IRibbonUI', 'MSForms', 'UserForm',
      'cls_ShibaSlider', 'cls_ShibaListView', 'cls_ShibaProgressBar', 'cls_ShibaSwitch', 'cls_ShibaFormHost',
    ],
    builtins: [
      'MsgBox', 'InputBox', 'RGB', 'CStr', 'CLng', 'CDbl', 'CInt', 'CBool', 'Val', 'Len',
      'Left', 'Right', 'Mid', 'InStr', 'InStrRev', 'Replace', 'Split', 'Join', 'Trim', 'LCase', 'UCase',
      'LBound', 'UBound', 'Array', 'IsEmpty', 'IsNull', 'IsNumeric', 'IsObject', 'TypeName', 'IIf',
      'CreateObject', 'Dir', 'Environ', 'MacScript', 'AppleScriptTask', 'DoEvents', 'Debug',
      'ShibaUI_Attach', 'ShibaUI_ResetHover', 'ShibaUI_CreateSlider', 'ShibaUI_CreateListView',
      'ShibaUI_CreateProgressBar', 'ShibaUI_CreateSwitch', 'ShibaUI_GetBtnCaption', 'ShibaUI_SetBtnCaption',
      'Shiba_IsMac', 'Shiba_TempDir', 'Shiba_AddInsDir', 'Shiba_JoinPath', 'Shiba_PickSingleFile',
      'Shiba_PickMultiFiles', 'Shiba_PickSaveFile', 'Shiba_GetClipboardText', 'Shiba_SetClipboardText',
      'Shiba_RegRead', 'Shiba_RegWrite', 'Shiba_RevealInFolder',
    ],
    tokenizer: {
      root: [
        [/^\s*#(If|ElseIf|Else|End\s+If|Const)\b.*$/, 'keyword.directive'],
        [/'.*$/, 'comment'],
        [/\bRem\b.*$/, 'comment'],
        [/"([^"]|"")*"/, 'string'],
        [/&H[0-9a-fA-F]+&?/, 'number.hex'],
        [/\b\d+(\.\d+)?\b/, 'number'],
        [
          /[a-zA-Z_\u4e00-\u9fff][\w\u4e00-\u9fff]*\$?/,
          {
            cases: {
              '@keywords': 'keyword',
              '@typeKeywords': 'type',
              '@builtins': 'predefined',
              '@default': 'identifier',
            },
          },
        ],
        [/[()[\],.:=+\-*/\\<>^&]/, 'delimiter'],
      ],
    },
  })

  monaco.languages.setLanguageConfiguration('vba', {
    comments: { lineComment: "'" },
    brackets: [['(', ')']],
    autoClosingPairs: [
      { open: '(', close: ')' },
      { open: '"', close: '"' },
    ],
    folding: {
      markers: {
        start: /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property|Type|Enum)\b/i,
        end: /^\s*End\s+(?:Sub|Function|Property|Type|Enum)\b/i,
      },
    },
  })

  monaco.languages.registerCompletionItemProvider('vba', {
    provideCompletionItems: (model, position) => {
      const word = model.getWordUntilPosition(position)
      const range = {
        startLineNumber: position.lineNumber,
        endLineNumber: position.lineNumber,
        startColumn: word.startColumn,
        endColumn: word.endColumn,
      }
      const snippets: Array<[string, string, string]> = [
        ['#If Mac', '#If Mac Then\n    $1\n#Else\n    $2\n#End If', '跨平台条件编译块 (Mac / Windows)'],
        ['Sub', 'Public Sub ${1:MacroName}()\n    On Error GoTo ErrHandler\n    $0\n    Exit Sub\nErrHandler:\n    MsgBox Err.Description, vbExclamation\nEnd Sub', '标准过程模板（带错误处理）'],
        ['Shiba_PickSingleFile', 'Shiba_PickSingleFile("${1:选择文件}", "${2:Images}", "${3:*.png;*.jpg}")', '跨平台文件选择器（替代 FileDialog）'],
        ['Shiba_TempDir', 'Shiba_TempDir()', '跨平台临时目录（Win %TEMP% / Mac TMPDIR）'],
        ['Shiba_JoinPath', 'Shiba_JoinPath(${1:baseDir}, ${2:childName})', '跨平台路径拼接'],
        ['ShibaUI_CreateSlider', 'ShibaUI_CreateSlider(Me.shs_${1:Slider1}, ${2:0}, ${3:100}, ${4:50}, "${1:Slider1}")', '纯 MSForms 自绘滑块（零 ActiveX）'],
        ['ShibaUI_CreateListView', 'ShibaUI_CreateListView(Me.shlv_${1:ListView1})', '纯 MSForms 自绘列表视图（零 ActiveX）'],
        ['ShibaUI_CreateProgressBar', 'ShibaUI_CreateProgressBar(Me.shpb_${1:Progress1}, 0, 100, 0, True, "${1:Progress1}")', '纯 MSForms 自绘进度条'],
        ['ShibaUI_CreateSwitch', 'ShibaUI_CreateSwitch(Me.shsw_${1:Switch1}, False, "${2:启用选项}", "${1:Switch1}")', '纯 MSForms 自绘开关'],
      ]
      const snippetItems: monaco.languages.CompletionItem[] = snippets.map(([label, insertText, detail]) => ({
        label,
        kind: monaco.languages.CompletionItemKind.Snippet,
        insertText,
        insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
        detail,
        range,
      }))
      const exclude = new Set(snippets.map(([label]) => label.toLowerCase()))
      return { suggestions: [...snippetItems, ...helpCompletionItems(range, exclude)] }
    },
  })

  registerVbaHelpProviders()

  monaco.languages.registerDocumentSymbolProvider('vba', {
    provideDocumentSymbols(model) {
      const syms = parseVbaOutline(model.getValue())
      const kindMap: Record<string, monaco.languages.SymbolKind> = {
        sub: monaco.languages.SymbolKind.Method,
        function: monaco.languages.SymbolKind.Function,
        property: monaco.languages.SymbolKind.Property,
        type: monaco.languages.SymbolKind.Struct,
        enum: monaco.languages.SymbolKind.Enum,
        const: monaco.languages.SymbolKind.Constant,
        declare: monaco.languages.SymbolKind.Interface,
        event: monaco.languages.SymbolKind.Event,
        field: monaco.languages.SymbolKind.Field,
      }
      return syms.map((s) => {
        const endCol = Math.max(1, model.getLineMaxColumn(Math.min(model.getLineCount(), s.endLine)))
        const headCol = Math.max(1, model.getLineMaxColumn(Math.min(model.getLineCount(), s.startLine)))
        return {
          name: s.name,
          detail: s.params || s.returnType || s.kind,
          kind: kindMap[s.kind] ?? monaco.languages.SymbolKind.Method,
          tags: [],
          range: new monaco.Range(s.startLine, 1, s.endLine, endCol),
          selectionRange: new monaco.Range(s.startLine, 1, s.startLine, headCol),
        }
      })
    },
  })

  monaco.editor.defineTheme('shiba-vba-dark', {
    base: 'vs-dark',
    inherit: true,
    rules: [
      { token: 'keyword', foreground: '569CD6' },
      { token: 'keyword.directive', foreground: 'C586C0', fontStyle: 'bold' },
      { token: 'type', foreground: '4EC9B0' },
      { token: 'predefined', foreground: 'DCDCAA' },
      { token: 'string', foreground: 'CE9178' },
      { token: 'comment', foreground: '6A9955' },
      { token: 'number', foreground: 'B5CEA8' },
      { token: 'number.hex', foreground: 'B5CEA8' },
    ],
    colors: {
      'editor.background': '#1E1E1E',
      'editorGutter.background': '#1E1E1E',
      'editor.lineHighlightBackground': '#282828',
      'editorCursor.foreground': '#AEAFAD',
      'editor.selectionBackground': '#264F78',
      'editorLineNumber.foreground': '#858585',
      'editorLineNumber.activeForeground': '#C6C6C6',
    },
  })

  monaco.editor.defineTheme('shiba-vba-light', {
    base: 'vs',
    inherit: true,
    rules: [
      { token: 'keyword', foreground: '0000FF' },
      { token: 'keyword.directive', foreground: 'AF00DB', fontStyle: 'bold' },
      { token: 'type', foreground: '267F99' },
      { token: 'predefined', foreground: '795E26' },
      { token: 'string', foreground: 'A31515' },
      { token: 'comment', foreground: '008000' },
      { token: 'number', foreground: '098658' },
    ],
    colors: {
      'editor.background': '#FFFFFF',
      'editorGutter.background': '#FFFFFF',
      'editor.lineHighlightBackground': '#F3F3F3',
      'editorCursor.foreground': '#000000',
      'editor.selectionBackground': '#ADD6FF',
    },
  })
}
