Option Explicit

' =============================================================================
' mod_LibJson — 纯 VBA 轻量 JSON 构造与字段解析库（零外部库，Win & Mac 通用）
' 常用功能：字符串转义、数组转 JSON 对象、按字段名读取字符串 / 数值 / 布尔值
' =============================================================================

Public Function Json_Escape(ByVal text As String) As String
    Dim s As String
    s = Replace$(text, "\", "\\")
    s = Replace$(s, """", "\""")
    s = Replace$(s, vbCrLf, "\n")
    s = Replace$(s, vbCr, "\r")
    s = Replace$(s, vbLf, "\n")
    s = Replace$(s, vbTab, "\t")
    Json_Escape = s
End Function

Public Function Json_Unescape(ByVal text As String) As String
    Dim s As String
    s = Replace$(text, "\n", vbCrLf)
    s = Replace$(s, "\r", vbCr)
    s = Replace$(s, "\t", vbTab)
    s = Replace$(s, "\""", """")
    s = Replace$(s, "\\", "\")
    Json_Unescape = s
End Function

' 将任意基础 Variant 值序列化为合法 JSON 字面量
Public Function Json_EncodeValue(ByVal val As Variant) As String
    If IsNull(val) Or IsEmpty(val) Then
        Json_EncodeValue = "null"
    ElseIf VarType(val) = vbBoolean Then
        Json_EncodeValue = IIf(CBool(val), "true", "false")
    ElseIf IsNumeric(val) And VarType(val) <> vbString Then
        Json_EncodeValue = Replace$(Trim$(CStr(val)), ",", ".")
    Else
        Json_EncodeValue = """" & Json_Escape(CStr(val)) & """"
    End If
End Function

' 快速构建扁平 JSON 对象：Json_BuildObject(Array("k1","k2"), Array("v1", 42))
Public Function Json_BuildObject(ByVal keys As Variant, ByVal values As Variant) As String
    If Not Arr_IsInitialized(keys) Or Not Arr_IsInitialized(values) Then
        Json_BuildObject = "{}"
        Exit Function
    End If

    Dim parts() As String
    Dim count As Long, i As Long
    count = Arr_Length(keys)
    If Arr_Length(values) < count Then count = Arr_Length(values)
    If count <= 0 Then
        Json_BuildObject = "{}"
        Exit Function
    End If

    ReDim parts(0 To count - 1)
    Dim lbK As Long, lbV As Long
    lbK = LBound(keys)
    lbV = LBound(values)
    For i = 0 To count - 1
        parts(i) = """" & Json_Escape(CStr(keys(lbK + i))) & """:" & Json_EncodeValue(values(lbV + i))
    Next i
    Json_BuildObject = "{" & Join(parts, ",") & "}"
End Function

' 按字段名提取 JSON 字符串值（支持转义引号）
Public Function Json_GetString(ByVal jsonText As String, ByVal key As String) As String
    Dim valPos As Long
    valPos = FindJsonValueStart(jsonText, key)
    If valPos = 0 Then Exit Function
    If Mid$(jsonText, valPos, 1) <> """" Then Exit Function

    Dim i As Long, ch As String, escaped As Boolean, buf As String
    For i = valPos + 1 To Len(jsonText)
        ch = Mid$(jsonText, i, 1)
        If escaped Then
            buf = buf & "\" & ch
            escaped = False
        ElseIf ch = "\" Then
            escaped = True
        ElseIf ch = """" Then
            Json_GetString = Json_Unescape(buf)
            Exit Function
        Else
            buf = buf & ch
        End If
    Next i
End Function

' 按字段名提取 JSON 数值
Public Function Json_GetNumber(ByVal jsonText As String, ByVal key As String, Optional ByVal defaultVal As Double = 0#) As Double
    Dim raw As String
    raw = ReadJsonRawToken(jsonText, key)
    If Len(raw) > 0 And IsNumeric(raw) Then
        Json_GetNumber = CDbl(Val(raw))
    Else
        Json_GetNumber = defaultVal
    End If
End Function

' 按字段名提取 JSON 布尔值
Public Function Json_GetBool(ByVal jsonText As String, ByVal key As String, Optional ByVal defaultVal As Boolean = False) As Boolean
    Dim raw As String
    raw = LCase$(ReadJsonRawToken(jsonText, key))
    If raw = "true" Then
        Json_GetBool = True
    ElseIf raw = "false" Then
        Json_GetBool = False
    Else
        Json_GetBool = defaultVal
    End If
End Function

Private Function FindJsonValueStart(ByVal jsonText As String, ByVal key As String) As Long
    Dim pattern As String
    pattern = """" & key & """"
    Dim p As Long, colonPos As Long, i As Long, ch As String
    p = InStr(1, jsonText, pattern, vbBinaryCompare)
    If p = 0 Then Exit Function
    colonPos = InStr(p + Len(pattern), jsonText, ":")
    If colonPos = 0 Then Exit Function
    For i = colonPos + 1 To Len(jsonText)
        ch = Mid$(jsonText, i, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf Then
            FindJsonValueStart = i
            Exit Function
        End If
    Next i
End Function

Private Function ReadJsonRawToken(ByVal jsonText As String, ByVal key As String) As String
    Dim valPos As Long
    valPos = FindJsonValueStart(jsonText, key)
    If valPos = 0 Then Exit Function
    Dim i As Long, ch As String, buf As String
    For i = valPos To Len(jsonText)
        ch = Mid$(jsonText, i, 1)
        If ch = "," Or ch = "}" Or ch = "]" Or ch = " " Or ch = vbCr Or ch = vbLf Or ch = vbTab Then
            Exit For
        End If
        buf = buf & ch
    Next i
    ReadJsonRawToken = buf
End Function
