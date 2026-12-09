Option Explicit

' =============================================================================
' mod_LibString — 跨平台字符串处理库（零 VBScript.RegExp，100% 兼容 Mac）
' 常用功能：前后缀判断、补齐填充、纯 VBA 提取数字、模板占位符、Slugify、集合拼接
' =============================================================================

Public Function Str_StartsWith(ByVal text As String, ByVal prefix As String, Optional ByVal ignoreCase As Boolean = False) As Boolean
    If Len(prefix) > Len(text) Then Exit Function
    Dim mode As VbCompareMethod
    mode = IIf(ignoreCase, vbTextCompare, vbBinaryCompare)
    Str_StartsWith = (StrComp(Left$(text, Len(prefix)), prefix, mode) = 0)
End Function

Public Function Str_EndsWith(ByVal text As String, ByVal suffix As String, Optional ByVal ignoreCase As Boolean = False) As Boolean
    If Len(suffix) > Len(text) Then Exit Function
    Dim mode As VbCompareMethod
    mode = IIf(ignoreCase, vbTextCompare, vbBinaryCompare)
    Str_EndsWith = (StrComp(Right$(text, Len(suffix)), suffix, mode) = 0)
End Function

Public Function Str_Contains(ByVal text As String, ByVal needle As String, Optional ByVal ignoreCase As Boolean = True) As Boolean
    Dim mode As VbCompareMethod
    mode = IIf(ignoreCase, vbTextCompare, vbBinaryCompare)
    Str_Contains = (InStr(1, text, needle, mode) > 0)
End Function

Public Function Str_PadLeft(ByVal text As String, ByVal totalLen As Long, Optional ByVal padChar As String = " ") As String
    If Len(text) >= totalLen Or Len(padChar) = 0 Then
        Str_PadLeft = text
    Else
        Str_PadLeft = String$(totalLen - Len(text), Left$(padChar, 1)) & text
    End If
End Function

Public Function Str_PadRight(ByVal text As String, ByVal totalLen As Long, Optional ByVal padChar As String = " ") As String
    If Len(text) >= totalLen Or Len(padChar) = 0 Then
        Str_PadRight = text
    Else
        Str_PadRight = text & String$(totalLen - Len(text), Left$(padChar, 1))
    End If
End Function

' 去除所有首尾空白（包括全角空格、制表符、换行符）
Public Function Str_TrimAll(ByVal text As String) As String
    Dim s As String
    s = Replace$(text, vbTab, " ")
    s = Replace$(s, vbCr, " ")
    s = Replace$(s, vbLf, " ")
    s = Replace$(s, ChrW(&H3000), " ")
    Do While InStr(s, "  ") > 0
        s = Replace$(s, "  ", " ")
    Loop
    Str_TrimAll = Trim$(s)
End Function

' 纯 VBA 提取字符串中第一段数字/小数（免依赖仅限 Windows 的 VBScript.RegExp）
Public Function Str_ExtractNumbers(ByVal text As String) As String
    Dim i As Long, ch As String, buf As String
    Dim started As Boolean, hasDot As Boolean
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If ch >= "0" And ch <= "9" Then
            buf = buf & ch
            started = True
        ElseIf ch = "." And started And Not hasDot Then
            buf = buf & ch
            hasDot = True
        ElseIf ch = "-" And Not started Then
            buf = "-"
            started = True
        ElseIf started Then
            Exit For
        End If
    Next i
    If buf = "-" Then buf = ""
    Str_ExtractNumbers = buf
End Function

' 生成 URL / 文件名友好的短横线标识（如 "Shiba VBA Studio!" -> "shiba-vba-studio"）
Public Function Str_Slugify(ByVal text As String) As String
    Dim i As Long, ch As String, res As String, lastDash As Boolean
    Dim lower As String
    lower = LCase$(Trim$(text))
    For i = 1 To Len(lower)
        ch = Mid$(lower, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            res = res & ch
            lastDash = False
        ElseIf Not lastDash And Len(res) > 0 Then
            res = res & "-"
            lastDash = True
        End If
    Next i
    If Right$(res, 1) = "-" Then res = Left$(res, Len(res) - 1)
    Str_Slugify = res
End Function

' 支持 {0} {1} {2} 占位符的轻量模板格式化函数
Public Function Str_Template(ByVal tpl As String, ParamArray args() As Variant) As String
    Dim res As String, i As Long
    res = tpl
    For i = LBound(args) To UBound(args)
        res = Replace$(res, "{" & CStr(i - LBound(args)) & "}", CStr(args(i)))
    Next i
    Str_Template = res
End Function

' 将 Collection 元素按分隔符拼接为字符串
Public Function Str_JoinCollection(ByVal col As Collection, Optional ByVal delimiter As String = ", ") As String
    If col Is Nothing Then Exit Function
    If col.Count = 0 Then Exit Function
    Dim arr() As String
    ReDim arr(1 To col.Count)
    Dim i As Long
    For i = 1 To col.Count
        arr(i) = CStr(col(i))
    Next i
    Str_JoinCollection = Join(arr, delimiter)
End Function
