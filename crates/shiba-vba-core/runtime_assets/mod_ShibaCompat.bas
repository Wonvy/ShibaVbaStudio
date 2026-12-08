Attribute VB_Name = "mod_ShibaCompat"
Option Explicit

' =============================================================================
' Windows & macOS PowerPoint 跨平台兼容层（零外部 COM 强依赖）
' 1. 补齐移除 MSComctlLib 引用后的 ListView 常用常量
' 2. 封装路径分隔符、临时目录、文件复制/检测、剪贴板、文件/文件夹对话框、注册表读写、打开路径
' 3. 在 macOS 下使用原生 VBA / AppleScript 兜底，避免 WScript.Shell / FSO / Win32 API 报错
' =============================================================================

' ---- 原 MSComctlLib 兼容常量（移除 MSCOMCTL.OCX 引用后供 ListView 业务代码使用） ----
Public Const lvwIcon As Long = 0
Public Const lvwSmallIcon As Long = 1
Public Const lvwList As Long = 2
Public Const lvwReport As Long = 3
Public Const lvwColumnLeft As Long = 0
Public Const lvwColumnRight As Long = 1
Public Const lvwColumnCenter As Long = 2
Public Const lvwAscending As Long = 0
Public Const lvwDescending As Long = 1

#If Mac Then
#Else
    #If Win64 Then
        Private Declare PtrSafe Function Shiba_WinShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
            ByVal hwnd As LongPtr, _
            ByVal lpOperation As String, _
            ByVal lpFile As String, _
            ByVal lpParameters As String, _
            ByVal lpDirectory As String, _
            ByVal nShowCmd As Long) As LongPtr
    #Else
        Private Declare Function Shiba_WinShellExecute Lib "shell32.dll" Alias "ShellExecuteA" ( _
            ByVal hwnd As Long, _
            ByVal lpOperation As String, _
            ByVal lpFile As String, _
            ByVal lpParameters As String, _
            ByVal lpDirectory As String, _
            ByVal nShowCmd As Long) As Long
    #End If
#End If

Public Function Shiba_IsMac() As Boolean
    #If Mac Then
        Shiba_IsMac = True
    #Else
        Shiba_IsMac = False
    #End If
End Function

Public Function Shiba_PathSep() As String
    #If Mac Then
        Shiba_PathSep = "/"
    #Else
        Shiba_PathSep = "\"
    #End If
End Function

' 返回带末尾分隔符的临时目录
Public Function Shiba_TempDir() As String
    On Error Resume Next
    Dim p As String
    #If Mac Then
        p = Environ$("TMPDIR")
        If Len(p) = 0 Then p = "/tmp/"
        If Right$(p, 1) <> "/" Then p = p & "/"
    #Else
        p = Environ$("TEMP")
        If Len(p) = 0 Then p = Environ$("TMP")
        If Len(p) = 0 Then p = "C:\Temp"
        If Right$(p, 1) <> "\" Then p = p & "\"
    #End If
    Shiba_TempDir = p
    On Error GoTo 0
End Function

' 返回跨平台日志目录（无末尾分隔符）
Public Function Shiba_LogDir() As String
    On Error Resume Next
    #If Mac Then
        Shiba_LogDir = Shiba_TempDir() & "wonvyppt"
    #Else
        Dim appData As String
        appData = Environ$("APPDATA")
        If Len(appData) = 0 Then appData = Shiba_TempDir()
        Shiba_LogDir = Shiba_JoinPath(appData, "wonvyppt")
    #End If
    On Error GoTo 0
End Function

' 返回跨平台 PowerPoint 加载项目录（带末尾分隔符）
Public Function Shiba_AddInsDir() As String
    On Error Resume Next
    #If Mac Then
        Shiba_AddInsDir = Environ$("HOME") & "/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Add-Ins.localized/"
    #Else
        Shiba_AddInsDir = Environ$("APPDATA") & "\Microsoft\AddIns\"
    #End If
    On Error GoTo 0
End Function

Public Function Shiba_JoinPath(ByVal baseDir As String, ByVal childName As String) As String
    Dim sep As String
    sep = Shiba_PathSep()
    If Len(baseDir) = 0 Then
        Shiba_JoinPath = childName
    ElseIf Right$(baseDir, 1) = sep Or Right$(baseDir, 1) = "\" Or Right$(baseDir, 1) = "/" Then
        Shiba_JoinPath = baseDir & childName
    Else
        Shiba_JoinPath = baseDir & sep & childName
    End If
End Function

Public Function Shiba_GetBaseName(ByVal fullPath As String) As String
    Dim p1 As Long, p2 As Long, p As Long
    p1 = InStrRev(fullPath, "\")
    p2 = InStrRev(fullPath, "/")
    p = IIf(p1 > p2, p1, p2)
    If p > 0 Then
        Shiba_GetBaseName = Mid$(fullPath, p + 1)
    Else
        Shiba_GetBaseName = fullPath
    End If
End Function

' 跨平台判断文件或文件夹是否存在
Public Function Shiba_FileExists(ByVal filePath As String) As Boolean
    On Error Resume Next
    If Len(Trim$(filePath)) = 0 Then Exit Function
    #If Mac Then
        Dim r As String
        r = Dir(filePath, vbNormal Or vbDirectory)
        If Len(r) > 0 Then
            Shiba_FileExists = True
        Else
            Dim q As String
            q = Replace(filePath, "\", "\\")
            q = Replace(q, """", "\""")
            r = MacScript("do shell script ""test -e "" & quoted form of """ & q & """ & "" && echo 1 || echo 0""")
            Shiba_FileExists = (Trim$(r) = "1")
        End If
    #Else
        Shiba_FileExists = (Len(Dir(filePath, vbNormal Or vbDirectory)) > 0)
    #End If
    On Error GoTo 0
End Function

' 跨平台确保目录存在（避免 Mac 下 Dir(..., vbDirectory) 报 52/76 错误）
Public Sub Shiba_EnsureFolder(ByVal folderPath As String)
    On Error Resume Next
    If Len(Trim$(folderPath)) = 0 Then Exit Sub
    If Not Shiba_FileExists(folderPath) Then
        MkDir folderPath
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' 跨平台复制文件（不依赖 Scripting.FileSystemObject）
Public Function Shiba_CopyFile(ByVal srcPath As String, ByVal dstPath As String) As Boolean
    On Error Resume Next
    Dim finalDst As String
    finalDst = dstPath
    ' 若目标以路径分隔符结尾（传入的是目录），自动拼上源文件名
    If Right$(finalDst, 1) = "\" Or Right$(finalDst, 1) = "/" Then
        finalDst = finalDst & Shiba_GetBaseName(srcPath)
    End If
    VBA.FileCopy srcPath, finalDst
    Shiba_CopyFile = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' 跨平台获取文件修改时间（原生 VBA FileDateTime，无需 FSO）
Public Function Shiba_FileModDate(ByVal filePath As String) As String
    On Error GoTo errH
    If Shiba_FileExists(filePath) Then
        Shiba_FileModDate = Format$(VBA.FileDateTime(filePath), "yyyy-mm-dd hh:nn:ss")
    Else
        Shiba_FileModDate = ""
    End If
    Exit Function
errH:
    Shiba_FileModDate = ""
End Function

' 跨平台在资源管理器 / Finder 中定位文件或目录
Public Sub Shiba_RevealInFolder(ByVal targetPath As String)
    On Error Resume Next
    If Len(Trim$(targetPath)) = 0 Then Exit Sub
    #If Mac Then
        Dim q As String
        q = Replace(targetPath, "\", "\\")
        q = Replace(q, """", "\""")
        MacScript "do shell script ""open -R "" & quoted form of """ & q & """"
    #Else
        Shell "explorer.exe /select," & Chr$(34) & targetPath & Chr$(34), vbNormalFocus
    #End If
    On Error GoTo 0
End Sub

' 跨平台打开文件或网址
Public Sub Shiba_OpenPath(ByVal target As String)
    On Error Resume Next
    If Len(Trim$(target)) = 0 Then Exit Sub
    #If Mac Then
        Dim q As String
        q = Replace(target, "\", "\\")
        q = Replace(q, """", "\""")
        MacScript "do shell script ""open "" & quoted form of """ & q & """"
    #Else
        Shiba_WinShellExecute 0, "open", target, vbNullString, vbNullString, vbNormalFocus
    #End If
    On Error GoTo 0
End Sub

' 跨平台剪贴板读写
Public Function Shiba_GetClipboardText() As String
    On Error Resume Next
    #If Mac Then
        Shiba_GetClipboardText = MacScript("the clipboard as string")
    #Else
        Dim oData As Object
        Set oData = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
        oData.GetFromClipboard
        Shiba_GetClipboardText = oData.GetText
        Set oData = Nothing
    #End If
    On Error GoTo 0
End Function

Public Sub Shiba_SetClipboardText(ByVal text As String)
    On Error Resume Next
    #If Mac Then
        Dim q As String
        q = Replace(text, "\", "\\")
        q = Replace(q, """", "\""")
        MacScript "set the clipboard to """ & q & """"
    #Else
        Dim oData As Object
        Set oData = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
        oData.SetText text
        oData.PutInClipboard
        Set oData = Nothing
    #End If
    On Error GoTo 0
End Sub

' 跨平台选择文件夹对话框
Public Function Shiba_PickFolder(Optional ByVal dialogTitle As String = "") As String
    On Error Resume Next
    Dim picked As String
    #If Mac Then
        Dim promptStr As String
        promptStr = Replace(dialogTitle, """", "\""")
        If Len(promptStr) > 0 Then
            picked = MacScript("try" & vbCr & "return POSIX path of (choose folder with prompt """ & promptStr & """)" & vbCr & "on error" & vbCr & "return """"" & vbCr & "end try")
        Else
            picked = MacScript("try" & vbCr & "return POSIX path of (choose folder)" & vbCr & "on error" & vbCr & "return """"" & vbCr & "end try")
        End If
        If Right$(picked, 1) = "/" And Len(picked) > 1 Then
            picked = Left$(picked, Len(picked) - 1)
        End If
        Shiba_PickFolder = picked
    #Else
        Dim fd As Object
        Set fd = Application.FileDialog(msoFileDialogFolderPicker)
        With fd
            If Len(dialogTitle) > 0 Then .Title = dialogTitle
            .AllowMultiSelect = False
            If .Show <> 0 Then
                Shiba_PickFolder = .SelectedItems(1)
            End If
        End With
        Set fd = Nothing
    #End If
    On Error GoTo 0
End Function

' 跨平台单选文件对话框
Public Function Shiba_PickSingleFile(Optional ByVal dialogTitle As String = "", _
                                     Optional ByVal filterDesc As String = "", _
                                     Optional ByVal filterExt As String = "") As String
    On Error Resume Next
    #If Mac Then
        Dim promptStr As String
        promptStr = Replace(dialogTitle, """", "\""")
        If Len(promptStr) > 0 Then
            Shiba_PickSingleFile = MacScript("try" & vbCr & "return POSIX path of (choose file with prompt """ & promptStr & """)" & vbCr & "on error" & vbCr & "return """"" & vbCr & "end try")
        Else
            Shiba_PickSingleFile = MacScript("try" & vbCr & "return POSIX path of (choose file)" & vbCr & "on error" & vbCr & "return """"" & vbCr & "end try")
        End If
    #Else
        Dim fd As Object
        Set fd = Application.FileDialog(msoFileDialogOpen)
        With fd
            .AllowMultiSelect = False
            If Len(dialogTitle) > 0 Then .Title = dialogTitle
            If Len(filterExt) > 0 Then
                .Filters.Clear
                .Filters.Add IIf(Len(filterDesc) > 0, filterDesc, "Files"), filterExt
            End If
            If .Show <> 0 Then
                Shiba_PickSingleFile = .SelectedItems(1)
            End If
        End With
        Set fd = Nothing
    #End If
    On Error GoTo 0
End Function

' 跨平台多选文件对话框（返回以 "|" 分隔的路径串，前面带一个 "|" 以兼容历史 Split(tempPaths, "|") 1-based 用法）
Public Function Shiba_PickMultiFiles(Optional ByVal dialogTitle As String = "", _
                                     Optional ByVal filterDesc As String = "", _
                                     Optional ByVal filterExt As String = "") As String
    On Error Resume Next
    #If Mac Then
        Dim sc As String
        sc = "try" & vbCr & _
             "set fl to choose file with multiple selections allowed" & vbCr & _
             "set outStr to """"" & vbCr & _
             "repeat with f in fl" & vbCr & _
             "set outStr to outStr & ""|"" & POSIX path of f" & vbCr & _
             "end repeat" & vbCr & _
             "return outStr" & vbCr & _
             "on error" & vbCr & _
             "return """"" & vbCr & _
             "end try"
        Shiba_PickMultiFiles = MacScript(sc)
    #Else
        Dim fd As Object, it As Variant, res As String
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .AllowMultiSelect = True
            If Len(dialogTitle) > 0 Then .Title = dialogTitle
            If Len(filterExt) > 0 Then
                .Filters.Clear
                .Filters.Add IIf(Len(filterDesc) > 0, filterDesc, "Files"), filterExt, 1
            End If
            If .Show = -1 Then
                For Each it In .SelectedItems
                    res = res & "|" & CStr(it)
                Next it
            End If
        End With
        Set fd = Nothing
        Shiba_PickMultiFiles = res
    #End If
    On Error GoTo 0
End Function

' 跨平台另存为对话框
Public Function Shiba_PickSaveFile(Optional ByVal dialogTitle As String = "", _
                                   Optional ByVal filterExt As String = "", _
                                   Optional ByVal defaultName As String = "") As String
    On Error Resume Next
    #If Mac Then
        Dim p As String, dn As String
        p = Replace(dialogTitle, """", "\""")
        dn = Replace(defaultName, """", "\""")
        Shiba_PickSaveFile = MacScript("try" & vbCr & _
            "return POSIX path of (choose file name with prompt """ & p & """ default name """ & dn & """)" & vbCr & _
            "on error" & vbCr & "return """"" & vbCr & "end try")
    #Else
        Dim oFD As Object, i As Long, fIdx As Long
        Set oFD = Application.FileDialog(msoFileDialogSaveAs)
        With oFD
            If Len(dialogTitle) > 0 Then .Title = dialogTitle
            .AllowMultiSelect = False
            If Len(filterExt) > 0 Then
                For i = 1 To .Filters.Count
                    If LCase$(filterExt) = LCase$(.Filters(i).Extensions) Then
                        fIdx = i
                        Exit For
                    End If
                Next i
                If fIdx > 0 Then .FilterIndex = fIdx
            End If
            If Len(defaultName) > 0 Then .InitialFileName = defaultName
            If .Show <> 0 Then
                Shiba_PickSaveFile = .SelectedItems(1)
            End If
        End With
        Set oFD = Nothing
    #End If
    On Error GoTo 0
End Function

' 跨平台注册表读取（Mac 下自动安全降级至 GetSetting / 默认值，不触发 WScript.Shell 错误）
Public Function Shiba_RegRead(ByVal regKey As String, Optional ByVal defaultVal As Variant = "") As Variant
    On Error GoTo fallback
    #If Mac Then
        Dim v As String
        v = GetSetting("XiaoWan", "CompatReg", Shiba_SafeKeyName(regKey), "")
        If Len(v) > 0 Then
            Shiba_RegRead = v
        Else
            Shiba_RegRead = defaultVal
        End If
    #Else
        Dim sh As Object
        Set sh = CreateObject("WScript.Shell")
        Shiba_RegRead = sh.RegRead(regKey)
        Set sh = Nothing
    #End If
    Exit Function
fallback:
    Shiba_RegRead = defaultVal
End Function

' 跨平台注册表写入
Public Sub Shiba_RegWrite(ByVal regKey As String, ByVal regVal As Variant, Optional ByVal regType As String = "REG_SZ")
    On Error Resume Next
    #If Mac Then
        SaveSetting "XiaoWan", "CompatReg", Shiba_SafeKeyName(regKey), CStr(regVal)
    #Else
        Dim sh As Object
        Set sh = CreateObject("WScript.Shell")
        sh.RegWrite regKey, regVal, regType
        Set sh = Nothing
    #End If
    On Error GoTo 0
End Sub

Public Function Shiba_RegExists(ByVal regKey As String) As Boolean
    On Error GoTo noKey
    #If Mac Then
        Shiba_RegExists = (Len(GetSetting("XiaoWan", "CompatReg", Shiba_SafeKeyName(regKey), "")) > 0)
    #Else
        Dim sh As Object
        Set sh = CreateObject("WScript.Shell")
        Call sh.RegRead(regKey)
        Set sh = Nothing
        Shiba_RegExists = True
    #End If
    Exit Function
noKey:
    Shiba_RegExists = False
End Function

Private Function Shiba_SafeKeyName(ByVal regKey As String) As String
    Dim s As String
    s = Right$(regKey, 60)
    s = Replace(s, "\", "_")
    s = Replace(s, "/", "_")
    s = Replace(s, " ", "_")
    Shiba_SafeKeyName = s
End Function

' 纯 VBA 运算符优先级（替代 mod_Variables 中的 Scripting.Dictionary，零 COM 依赖）
Public Function Shiba_OpPrec(ByVal tok As String) As Long
    Select Case tok
        Case "+", "-": Shiba_OpPrec = 1
        Case "*", "/", "\": Shiba_OpPrec = 2
        Case Else: Shiba_OpPrec = 0
    End Select
End Function

' 纯 VBA 数值提取器（替代 frm_FieldOfView 中的 VBScript.RegExp，匹配 "Label: 123.45"）
Public Function Shiba_ExtractNumberAfter(ByVal srcText As String, ByVal patternOrPrefix As String) As String
    On Error Resume Next
    #If Not Mac Then
        Dim re As Object, ms As Object
        Set re = CreateObject("VBScript.RegExp")
        If Not re Is Nothing Then
            re.IgnoreCase = True
            re.Global = True
            re.Pattern = patternOrPrefix
            For Each ms In re.Execute(srcText)
                If ms.SubMatches.Count > 0 Then
                    Shiba_ExtractNumberAfter = CStr(ms.SubMatches.Item(0))
                End If
            Next ms
            Set re = Nothing
            Exit Function
        End If
    #End If
    ' 纯 VBA 回退：去掉正则捕获组与转义冒号，按标签前缀提取紧随的数字
    Dim pfx As String, pos As Long, i As Long, ch As String, res As String
    pfx = Replace(patternOrPrefix, "\:", ":")
    pos = InStr(1, pfx, "(")
    If pos > 0 Then pfx = Left$(pfx, pos - 1)
    pos = InStr(1, srcText, pfx, vbTextCompare)
    If pos = 0 Then Exit Function
    i = pos + Len(pfx)
    Do While i <= Len(srcText) And Mid$(srcText, i, 1) = " "
        i = i + 1
    Loop
    Do While i <= Len(srcText)
        ch = Mid$(srcText, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Or (ch = "-" And Len(res) = 0) Then
            res = res & ch
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    Shiba_ExtractNumberAfter = res
    On Error GoTo 0
End Function

' 纯 VBA 模板变量占位符替换（供 mod_Variables 在 Mac 下替代 VBScript.RegExp）
Public Function Shiba_ReplaceWordInsensitive(ByVal src As String, ByVal word As String, ByVal repl As String) As String
    Dim uSrc As String, uWord As String
    Dim pos As Long, startPos As Long, wLen As Long, sLen As Long
    Dim prevCh As String, nextCh As String
    Dim outStr As String
    uSrc = UCase$(src)
    uWord = UCase$(word)
    wLen = Len(word)
    sLen = Len(src)
    startPos = 1
    Do
        pos = InStr(startPos, uSrc, uWord, vbBinaryCompare)
        If pos = 0 Then
            outStr = outStr & Mid$(src, startPos)
            Exit Do
        End If
        prevCh = IIf(pos > 1, Mid$(uSrc, pos - 1, 1), "")
        nextCh = IIf(pos + wLen <= sLen, Mid$(uSrc, pos + wLen, 1), "")
        If Not Shiba_IsWordChar(prevCh) And Not Shiba_IsWordChar(nextCh) Then
            outStr = outStr & Mid$(src, startPos, pos - startPos) & repl
            startPos = pos + wLen
        Else
            outStr = outStr & Mid$(src, startPos, pos - startPos + 1)
            startPos = pos + 1
        End If
    Loop
    Shiba_ReplaceWordInsensitive = outStr
End Function

Private Function Shiba_IsWordChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Shiba_IsWordChar = ((ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = "_")
End Function

' 提示用户该功能仅支持 Windows（例如依赖 Windows Photoshop COM 自动化）
Public Sub Shiba_NotifyWindowsOnly(ByVal featureName As String)
    MsgBox featureName & ChrW(&HFF1A) & _
           ChrW(&H8BE5) & ChrW(&H529F) & ChrW(&H80FD) & ChrW(&H4F9D) & ChrW(&H8D56) & _
           " Windows COM " & ChrW(&H63A5) & ChrW(&H53E3) & ChrW(&HFF0C) & _
           "macOS PowerPoint " & ChrW(&H6682) & ChrW(&H4E0D) & ChrW(&H652F) & ChrW(&H6301) & ChrW(&H3002), _
           vbInformation, "ShibaPPT"
End Sub

' 纯 VBA 判断是否纯英文字体名（替代 VBScript.RegExp "^[A-Za-z\s\-]+$"）
Public Function Shiba_IsAsciiFontName(ByVal s As String) As Boolean
    Dim i As Long, ch As Integer
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If Not ((ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Or ch = 32 Or ch = 9 Or ch = 45) Then
            Exit Function
        End If
    Next i
    Shiba_IsAsciiFontName = True
End Function

' 纯 VBA 版本号递增（替代 VBScript.RegExp "(.*?)(v(\d+)(?:\.(\d+))?)(.*)"）
Public Function Shiba_IncrementVersionName(ByVal originalFileName As String) As String
    Dim dotPos As Long, ext As String, base As String
    dotPos = InStrRev(originalFileName, ".")
    If dotPos > 0 Then
        ext = Mid$(originalFileName, dotPos)
        base = Left$(originalFileName, dotPos - 1)
    Else
        ext = ""
        base = originalFileName
    End If

    Dim i As Long, n As Long, ch As String
    Dim majStart As Long, majEnd As Long, minStart As Long, minEnd As Long
    n = Len(base)
    For i = 1 To n - 1
        ch = LCase$(Mid$(base, i, 1))
        If ch = "v" And Mid$(base, i + 1, 1) >= "0" And Mid$(base, i + 1, 1) <= "9" Then
            majStart = i + 1
            majEnd = majStart
            Do While majEnd <= n And Mid$(base, majEnd, 1) >= "0" And Mid$(base, majEnd, 1) <= "9"
                majEnd = majEnd + 1
            Loop
            majEnd = majEnd - 1

            Dim prefix As String, suffix As String, majNum As Long, minNum As Long, newVer As String
            prefix = Left$(base, i - 1)
            majNum = CLng(Mid$(base, majStart, majEnd - majStart + 1))

            If majEnd + 2 <= n And Mid$(base, majEnd + 1, 1) = "." _
               And Mid$(base, majEnd + 2, 1) >= "0" And Mid$(base, majEnd + 2, 1) <= "9" Then
                minStart = majEnd + 2
                minEnd = minStart
                Do While minEnd <= n And Mid$(base, minEnd, 1) >= "0" And Mid$(base, minEnd, 1) <= "9"
                    minEnd = minEnd + 1
                Loop
                minEnd = minEnd - 1
                minNum = CLng(Mid$(base, minStart, minEnd - minStart + 1))
                suffix = Mid$(base, minEnd + 1)
                If minNum = 9 Then
                    newVer = "v" & CStr(majNum + 1) & ".0"
                Else
                    newVer = "v" & CStr(majNum) & "." & CStr(minNum + 1)
                End If
            Else
                suffix = Mid$(base, majEnd + 1)
                newVer = "v" & CStr(majNum + 1)
            End If

            Shiba_IncrementVersionName = prefix & newVer & suffix & ext
            Exit Function
        End If
    Next i

    Shiba_IncrementVersionName = base & " v1" & ext
End Function
