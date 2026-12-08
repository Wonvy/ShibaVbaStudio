Attribute VB_Name = "mod_ShibaUpdate"
Option Explicit

' =============================================================================
' 小顽简报 跨平台在线检查更新（Cloudflare R2）与邮箱反馈模块
' - 零额外 VBA 引用（Windows 晚期绑定 WinHttp / ServerXMLHTTP，macOS 原生 curl）
' - 纯 VBA UTF-8 解码、JSON 字符串解析（支持 \uXXXX 转义）、版本号比较与 URL 编码
' - 与 shibappt 共用 Cloudflare R2 存储桶 (shiba) 的独立子路径 xiaowanppt/
' =============================================================================

Public Const XW_APP_NAME As String = "小顽简报"
Public Const XW_APP_VERSION As String = "2.1.0"
Public Const XW_UPDATE_MANIFEST_URL As String = "https://dl.shibappt.com/xiaowanppt/version.json"
Public Const XW_TRUSTED_HOST_PREFIX As String = "https://dl.shibappt.com/"
Public Const XW_FEEDBACK_EMAIL As String = "iamwonvy@sohu.com"

' 检查云端 Cloudflare R2 更新清单（兼容 Windows 与 macOS PowerPoint）
Public Sub Shiba_CheckForUpdates()
    On Error GoTo errH

    Dim reqUrl As String
    Dim errMsg As String
    Dim jsonText As String

    reqUrl = XW_UPDATE_MANIFEST_URL & "?t=" & Format$(Now, "yyyymmddhhnnss")
    jsonText = Shiba_HttpGetText(reqUrl, errMsg)

    If Len(Trim$(jsonText)) = 0 Then
        If Len(errMsg) = 0 Then errMsg = "未获取到云端版本清单，请检查网络连接后重试。"
        MsgBox "检查更新失败：" & errMsg & vbNewLine & vbNewLine & _
               "当前版本：v" & XW_APP_VERSION & "（" & Shiba_GetPlatformLabel() & "）", _
               vbExclamation, XW_APP_NAME & " - 检查更新"
        Exit Sub
    End If

    Dim latestVer As String
    Dim downloadUrl As String
    Dim notes As String
    Dim releasedAt As String

    latestVer = Shiba_NormalizeVersion(Shiba_JsonGetString(jsonText, "version"))
    downloadUrl = Trim$(Shiba_JsonGetString(jsonText, "downloadUrl"))
    notes = Trim$(Shiba_JsonGetString(jsonText, "notes"))
    releasedAt = Trim$(Shiba_JsonGetString(jsonText, "releasedAt"))

    If Len(latestVer) = 0 Then
        MsgBox "云端版本清单格式无效，无法解析最新版本号。" & vbNewLine & _
               "当前版本：v" & XW_APP_VERSION, _
               vbExclamation, XW_APP_NAME & " - 检查更新"
        Exit Sub
    End If

    If Len(downloadUrl) = 0 Then
        downloadUrl = XW_TRUSTED_HOST_PREFIX & "xiaowanppt/xiaowanppt-mac-v" & latestVer & ".ppam"
    End If

    If Not Shiba_IsTrustedUpdateUrl(downloadUrl) Then
        MsgBox "更新清单中的下载地址不在受信任域名白名单内，已取消更新。", _
               vbExclamation, XW_APP_NAME & " - 检查更新"
        Exit Sub
    End If

    Dim cmp As Long
    cmp = Shiba_CompareVersions(latestVer, XW_APP_VERSION)

    Dim msg As String
    If cmp > 0 Then
        msg = "发现 " & XW_APP_NAME & " 新版本！" & vbNewLine & vbNewLine & _
              "当前版本：v" & XW_APP_VERSION & vbNewLine & _
              "最新版本：v" & latestVer
        If Len(releasedAt) > 0 Then
            msg = msg & "（" & releasedAt & "）"
        End If
        If Len(notes) > 0 Then
            msg = msg & vbNewLine & vbNewLine & "更新内容：" & vbNewLine & notes
        End If
        msg = msg & vbNewLine & vbNewLine & _
              "是否立即打开浏览器下载新版加载项？" & vbNewLine & _
              "（下载链接也将同步复制到剪贴板，下载后在「加载项」中替换即可）"

        If MsgBox(msg, vbYesNo + vbQuestion, XW_APP_NAME & " - 发现新版本") = vbYes Then
            Shiba_SetClipboardText downloadUrl
            Shiba_OpenPath downloadUrl
        End If
    Else
        msg = "当前已是最新版本！" & vbNewLine & vbNewLine & _
              "当前版本：v" & XW_APP_VERSION & "（Win / macOS 通用版）" & vbNewLine & _
              "云端版本：v" & latestVer
        If Len(releasedAt) > 0 Then
            msg = msg & "（" & releasedAt & "）"
        End If
        If Len(notes) > 0 Then
            msg = msg & vbNewLine & vbNewLine & "当前版本说明：" & vbNewLine & notes
        End If
        MsgBox msg, vbInformation, XW_APP_NAME & " - 检查更新"
    End If
    Exit Sub

errH:
    MsgBox "检查更新时发生异常：" & Err.Description & vbNewLine & _
           "当前版本：v" & XW_APP_VERSION, _
           vbExclamation, XW_APP_NAME & " - 检查更新"
End Sub

' 通过邮箱反馈（自动复制收件地址，并可选唤起系统默认邮件客户端）
Public Sub Shiba_OpenFeedbackEmail()
    On Error GoTo errH

    Dim osName As String
    Dim pptVer As String
    Dim envLine As String
    Dim msg As String

    osName = Shiba_GetPlatformLabel()
    On Error Resume Next
    pptVer = CStr(Application.Version)
    On Error GoTo errH
    If Len(pptVer) = 0 Then pptVer = "未知"
    envLine = XW_APP_NAME & " v" & XW_APP_VERSION & " / " & osName & " / PowerPoint " & pptVer

    ' 自动将反馈邮箱复制到剪贴板，方便网页邮箱用户直接粘贴
    Shiba_SetClipboardText XW_FEEDBACK_EMAIL

    msg = "欢迎向作者反馈使用问题或提交功能建议！" & vbNewLine & vbNewLine & _
          "反馈邮箱：" & XW_FEEDBACK_EMAIL & "（已自动复制到剪贴板）" & vbNewLine & _
          "运行环境：" & envLine & vbNewLine & vbNewLine & _
          "点击「是」立即打开系统默认邮件客户端撰写邮件；" & vbNewLine & _
          "点击「否」可直接在网页邮箱中粘贴上述地址发送。"

    If MsgBox(msg, vbYesNo + vbInformation, XW_APP_NAME & " - 邮箱反馈") = vbYes Then
        Dim subj As String
        Dim body As String
        Dim mailtoUrl As String

        subj = XW_APP_NAME & " v" & XW_APP_VERSION & " (" & osName & ") 问题与建议反馈"
        body = "【运行环境】" & envLine & vbLf & _
               "【反馈类型】问题反馈 / 功能建议" & vbLf & _
               "【详细描述】" & vbLf & _
               "请在此描述您遇到的问题或建议（可附带截图）：" & vbLf

        mailtoUrl = "mailto:" & XW_FEEDBACK_EMAIL & _
                    "?subject=" & Shiba_UrlEncodeUtf8(subj) & _
                    "&body=" & Shiba_UrlEncodeUtf8(body)
        Shiba_OpenPath mailtoUrl
    End If
    Exit Sub

errH:
    MsgBox "反馈邮箱：" & XW_FEEDBACK_EMAIL & "（已复制到剪贴板）" & vbNewLine & _
           "打开邮件客户端失败：" & Err.Description, _
           vbInformation, XW_APP_NAME & " - 邮箱反馈"
End Sub

Private Function Shiba_GetPlatformLabel() As String
    If Shiba_IsMac() Then
        Shiba_GetPlatformLabel = "macOS"
    Else
        Shiba_GetPlatformLabel = "Windows"
    End If
End Function

' 跨平台 HTTP GET（返回文本；失败时返回空串并填充 errMsg）
Public Function Shiba_HttpGetText(ByVal url As String, ByRef errMsg As String) As String
    errMsg = ""
    If LCase$(Left$(Trim$(url), 8)) <> "https://" Then
        errMsg = "仅允许使用 HTTPS 协议请求更新清单。"
        Exit Function
    End If

    #If Mac Then
        On Error GoTo errMac
        If Not Shiba_IsSafeShellUrl(url) Then
            errMsg = "更新请求地址包含非法字符。"
            Exit Function
        End If
        Dim sc As String
        sc = "do shell script ""curl -fsSL --connect-timeout 6 --max-time 12 "" & quoted form of """ & url & """"
        Shiba_HttpGetText = MacScript(sc)
        Exit Function
errMac:
        If InStr(1, Err.Description, "404", vbTextCompare) > 0 Then
            errMsg = "云端尚未发布版本清单（HTTP 404）。"
        ElseIf InStr(1, Err.Description, "timed out", vbTextCompare) > 0 Or InStr(1, Err.Description, "(28)", vbTextCompare) > 0 Then
            errMsg = "连接更新服务器超时，请检查网络后重试。"
        Else
            errMsg = "网络请求失败：" & Err.Description
        End If
        Exit Function
    #Else
        Dim http As Object
        Dim statusCode As Long
        Dim ok As Boolean

        On Error Resume Next
        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        If Not http Is Nothing Then
            http.SetTimeouts 5000, 5000, 8000, 10000
            http.Open "GET", url, False
            http.SetRequestHeader "User-Agent", "XiaowanPPT-Updater/" & XW_APP_VERSION
            http.SetRequestHeader "Cache-Control", "no-cache"
            http.Send
            If Err.Number = 0 Then
                statusCode = CLng(http.Status)
                ok = True
            Else
                errMsg = Err.Description
                Err.Clear
            End If
        End If

        ' WinHttp 失败时回退至 MSXML2.ServerXMLHTTP.6.0（同样晚期绑定，无引用依赖）
        If Not ok Then
            Set http = Nothing
            Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
            If Not http Is Nothing Then
                http.setTimeouts 5000, 5000, 8000, 10000
                http.Open "GET", url, False
                http.setRequestHeader "User-Agent", "XiaowanPPT-Updater/" & XW_APP_VERSION
                http.setRequestHeader "Cache-Control", "no-cache"
                http.Send
                If Err.Number = 0 Then
                    statusCode = CLng(http.Status)
                    ok = True
                    errMsg = ""
                Else
                    errMsg = Err.Description
                    Err.Clear
                End If
            End If
        End If
        On Error GoTo 0

        If Not ok Then
            If Len(errMsg) = 0 Then errMsg = "无法连接更新服务器，请检查网络设置。"
            Set http = Nothing
            Exit Function
        End If

        If statusCode = 404 Then
            errMsg = "云端尚未发布版本清单（HTTP 404）。"
        ElseIf statusCode < 200 Or statusCode >= 300 Then
            errMsg = "更新服务器返回异常状态码：HTTP " & CStr(statusCode)
        Else
            On Error Resume Next
            Shiba_HttpGetText = Shiba_Utf8BytesToString(http.ResponseBody)
            If Len(Shiba_HttpGetText) = 0 Then
                Shiba_HttpGetText = CStr(http.ResponseText)
            End If
            Err.Clear
            On Error GoTo 0
        End If
        Set http = Nothing
    #End If
End Function

' 校验下载地址必须使用受信任的 HTTPS 域名且不含命令注入字符
Public Function Shiba_IsTrustedUpdateUrl(ByVal url As String) As Boolean
    Dim u As String
    u = Trim$(url)
    If Len(u) <= Len(XW_TRUSTED_HOST_PREFIX) Then Exit Function
    If LCase$(Left$(u, Len(XW_TRUSTED_HOST_PREFIX))) <> LCase$(XW_TRUSTED_HOST_PREFIX) Then Exit Function
    Shiba_IsTrustedUpdateUrl = Shiba_IsSafeShellUrl(u)
End Function

Private Function Shiba_IsSafeShellUrl(ByVal url As String) As Boolean
    Dim i As Long, ch As String, code As Long
    If Len(url) = 0 Then Exit Function
    For i = 1 To Len(url)
        ch = Mid$(url, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If code < 33 Or code > 126 Then Exit Function
        Select Case ch
            Case """", "'", "`", ";", "|", "$", "<", ">", "\"
                Exit Function
        End Select
    Next i
    Shiba_IsSafeShellUrl = True
End Function

' 规范版本号（去除首尾空格及前导 v/V）
Public Function Shiba_NormalizeVersion(ByVal verText As String) As String
    Dim s As String
    s = Trim$(verText)
    Do While Len(s) > 0 And (Left$(s, 1) = "v" Or Left$(s, 1) = "V")
        s = Mid$(s, 2)
    Loop
    Shiba_NormalizeVersion = Trim$(s)
End Function

' 语义版本号比较：v1 > v2 返回 1，v1 < v2 返回 -1，相等返回 0
Public Function Shiba_CompareVersions(ByVal v1 As String, ByVal v2 As String) As Long
    Dim a1() As String, a2() As String
    Dim n1 As Long, n2 As Long, maxN As Long, i As Long
    Dim p1 As Long, p2 As Long

    v1 = Shiba_NormalizeVersion(v1)
    v2 = Shiba_NormalizeVersion(v2)
    If Len(v1) = 0 And Len(v2) = 0 Then Exit Function

    a1 = Split(v1, ".")
    a2 = Split(v2, ".")
    n1 = UBound(a1)
    n2 = UBound(a2)
    maxN = IIf(n1 > n2, n1, n2)

    For i = 0 To maxN
        p1 = IIf(i <= n1, Shiba_ParseLeadingLong(a1(i)), 0)
        p2 = IIf(i <= n2, Shiba_ParseLeadingLong(a2(i)), 0)
        If p1 > p2 Then
            Shiba_CompareVersions = 1
            Exit Function
        ElseIf p1 < p2 Then
            Shiba_CompareVersions = -1
            Exit Function
        End If
    Next i
    Shiba_CompareVersions = 0
End Function

Private Function Shiba_ParseLeadingLong(ByVal seg As String) As Long
    Dim i As Long, ch As String, digits As String
    seg = Trim$(seg)
    For i = 1 To Len(seg)
        ch = Mid$(seg, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits & ch
        Else
            Exit For
        End If
    Next i
    If Len(digits) > 0 Then
        On Error Resume Next
        Shiba_ParseLeadingLong = CLng(digits)
        On Error GoTo 0
    End If
End Function

' 纯 VBA JSON 字符串字段提取器（完整支持 \uXXXX、\n、\"、\\ 转义，忽略值内同名文本）
Public Function Shiba_JsonGetString(ByVal jsonText As String, ByVal keyName As String) As String
    Dim n As Long, i As Long, ch As String
    Dim inQuotes As Boolean, escaped As Boolean
    Dim strStart As Long, token As String
    Dim j As Long

    n = Len(jsonText)
    i = 1
    Do While i <= n
        ch = Mid$(jsonText, i, 1)
        If inQuotes Then
            If escaped Then
                escaped = False
            ElseIf ch = "\" Then
                escaped = True
            ElseIf ch = """" Then
                inQuotes = False
                token = Mid$(jsonText, strStart, i - strStart)
                If token = keyName Then
                    ' 跳过空白检查是否为冒号（确认这是一个 JSON 键而非普通字符串值）
                    j = i + 1
                    Do While j <= n And Shiba_IsJsonWs(Mid$(jsonText, j, 1))
                        j = j + 1
                    Loop
                    If j <= n And Mid$(jsonText, j, 1) = ":" Then
                        j = j + 1
                        Do While j <= n And Shiba_IsJsonWs(Mid$(jsonText, j, 1))
                            j = j + 1
                        Loop
                        If j <= n And Mid$(jsonText, j, 1) = """" Then
                            Shiba_JsonGetString = Shiba_ReadJsonStringAt(jsonText, j + 1)
                            Exit Function
                        End If
                    End If
                End If
            End If
        ElseIf ch = """" Then
            inQuotes = True
            escaped = False
            strStart = i + 1
        End If
        i = i + 1
    Loop
End Function

Private Function Shiba_IsJsonWs(ByVal ch As String) As Boolean
    Shiba_IsJsonWs = (ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf)
End Function

Private Function Shiba_ReadJsonStringAt(ByVal jsonText As String, ByVal startPos As Long) As String
    Dim n As Long, i As Long, ch As String, nextCh As String
    Dim hexPart As String, cp As Long
    Dim res As String

    n = Len(jsonText)
    i = startPos
    Do While i <= n
        ch = Mid$(jsonText, i, 1)
        If ch = """" Then
            Exit Do
        ElseIf ch = "\" And i < n Then
            i = i + 1
            nextCh = Mid$(jsonText, i, 1)
            Select Case nextCh
                Case """", "\", "/": res = res & nextCh
                Case "n": res = res & vbNewLine
                Case "r"
                    If i + 2 <= n And Mid$(jsonText, i + 1, 2) = "\n" Then
                        ' 交给紧随的 \n 统一输出换行，避免双空行
                    Else
                        res = res & vbNewLine
                    End If
                Case "t": res = res & vbTab
                Case "b": res = res & Chr$(8)
                Case "f": res = res & Chr$(12)
                Case "u"
                    If i + 4 <= n Then
                        hexPart = Mid$(jsonText, i + 1, 4)
                        On Error Resume Next
                        cp = CLng("&H" & hexPart)
                        If Err.Number = 0 Then
                            If cp < 0 Then cp = cp + 65536
                            res = res & ChrW$(cp)
                        Else
                            Err.Clear
                        End If
                        On Error GoTo 0
                        i = i + 4
                    End If
                Case Else
                    res = res & nextCh
            End Select
        Else
            res = res & ch
        End If
        i = i + 1
    Loop
    Shiba_ReadJsonStringAt = res
End Function

' 纯 VBA UTF-8 字节数组解码（无需 ADODB.Stream，兼容 Windows 与 macOS）
Public Function Shiba_Utf8BytesToString(ByVal body As Variant) As String
    On Error GoTo errH
    If Not IsArray(body) Then Exit Function

    Dim b() As Byte
    b = body
    Dim lo As Long, hi As Long, i As Long
    lo = LBound(b)
    hi = UBound(b)
    If hi < lo Then Exit Function

    i = lo
    ' 跳过 UTF-8 BOM (EF BB BF)
    If hi - lo >= 2 Then
        If b(i) = &HEF And b(i + 1) = &HBB And b(i + 2) = &HBF Then
            i = i + 3
        End If
    End If

    Dim res As String
    Dim c1 As Long, c2 As Long, c3 As Long, c4 As Long, cp As Long
    Do While i <= hi
        c1 = b(i)
        If c1 < &H80& Then
            res = res & ChrW$(c1)
            i = i + 1
        ElseIf (c1 And &HE0&) = &HC0& And i + 1 <= hi Then
            c2 = b(i + 1)
            cp = ((c1 And &H1F&) * 64&) Or (c2 And &H3F&)
            res = res & ChrW$(cp)
            i = i + 2
        ElseIf (c1 And &HF0&) = &HE0& And i + 2 <= hi Then
            c2 = b(i + 1)
            c3 = b(i + 2)
            cp = ((c1 And &HF&) * 4096&) Or ((c2 And &H3F&) * 64&) Or (c3 And &H3F&)
            res = res & ChrW$(cp)
            i = i + 3
        ElseIf (c1 And &HF8&) = &HF0& And i + 3 <= hi Then
            c2 = b(i + 1)
            c3 = b(i + 2)
            c4 = b(i + 3)
            cp = ((c1 And &H7&) * 262144&) Or ((c2 And &H3F&) * 4096&) Or ((c3 And &H3F&) * 64&) Or (c4 And &H3F&)
            cp = cp - &H10000
            res = res & ChrW$(&HD800& + (cp \ 1024&)) & ChrW$(&HDC00& + (cp And &H3FF&))
            i = i + 4
        Else
            res = res & ChrW$(c1)
            i = i + 1
        End If
    Loop
    Shiba_Utf8BytesToString = res
    Exit Function
errH:
    Shiba_Utf8BytesToString = ""
End Function

' 纯 VBA UTF-8 百分号 URL 编码（供 mailto: 中文主题与正文在 Windows / macOS 下无乱码传递）
Public Function Shiba_UrlEncodeUtf8(ByVal text As String) As String
    Dim i As Long, n As Long
    Dim u As Long, u2 As Long, cp As Long
    Dim res As String

    n = Len(text)
    i = 1
    Do While i <= n
        u = AscW(Mid$(text, i, 1))
        If u < 0 Then u = u + 65536

        If (u >= 65 And u <= 90) Or (u >= 97 And u <= 122) Or (u >= 48 And u <= 57) _
           Or u = 45 Or u = 95 Or u = 46 Or u = 126 Then
            res = res & Chr$(u)
        ElseIf u < &H80& Then
            res = res & Shiba_PctByte(u)
        ElseIf u < &H800& Then
            res = res & Shiba_PctByte(&HC0& Or (u \ 64&)) & _
                        Shiba_PctByte(&H80& Or (u And &H3F&))
        ElseIf u >= &HD800& And u <= &HDBFF& And i < n Then
            u2 = AscW(Mid$(text, i + 1, 1))
            If u2 < 0 Then u2 = u2 + 65536
            If u2 >= &HDC00& And u2 <= &HDFFF& Then
                cp = &H10000 + ((u - &HD800&) * 1024&) + (u2 - &HDC00&)
                res = res & Shiba_PctByte(&HF0& Or (cp \ 262144&)) & _
                            Shiba_PctByte(&H80& Or ((cp \ 4096&) And &H3F&)) & _
                            Shiba_PctByte(&H80& Or ((cp \ 64&) And &H3F&)) & _
                            Shiba_PctByte(&H80& Or (cp And &H3F&))
                i = i + 1
            Else
                res = res & Shiba_PctByte(&HE0& Or (u \ 4096&)) & _
                            Shiba_PctByte(&H80& Or ((u \ 64&) And &H3F&)) & _
                            Shiba_PctByte(&H80& Or (u And &H3F&))
            End If
        Else
            res = res & Shiba_PctByte(&HE0& Or (u \ 4096&)) & _
                        Shiba_PctByte(&H80& Or ((u \ 64&) And &H3F&)) & _
                        Shiba_PctByte(&H80& Or (u And &H3F&))
        End If
        i = i + 1
    Loop
    Shiba_UrlEncodeUtf8 = res
End Function

Private Function Shiba_PctByte(ByVal b As Long) As String
    Dim h As String
    h = Hex$(b And &HFF&)
    If Len(h) = 1 Then h = "0" & h
    Shiba_PctByte = "%" & h
End Function
