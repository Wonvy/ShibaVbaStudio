Option Explicit

' =============================================================================
' mod_LibFileIO — 跨平台文件与路径读写库（零 Scripting.FileSystemObject，Win & Mac 通用）
' 常用功能：路径拼接、临时目录、文件名/扩展名解析、文本读写、追加日志、安全删文件
' =============================================================================

Public Function FileIO_PathSep() As String
    #If Mac Then
        FileIO_PathSep = "/"
    #Else
        FileIO_PathSep = "\"
    #End If
End Function

' 返回跨平台临时目录（以路径分隔符结尾）
Public Function FileIO_TempDir() As String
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
    FileIO_TempDir = p
End Function

' 跨平台安全拼接目录与文件名
Public Function FileIO_JoinPath(ByVal baseDir As String, ByVal childName As String) As String
    Dim sep As String
    sep = FileIO_PathSep()
    If Len(baseDir) = 0 Then
        FileIO_JoinPath = childName
    ElseIf Right$(baseDir, 1) = "\" Or Right$(baseDir, 1) = "/" Then
        FileIO_JoinPath = baseDir & childName
    Else
        FileIO_JoinPath = baseDir & sep & childName
    End If
End Function

Public Function FileIO_GetFileName(ByVal fullPath As String) As String
    Dim p1 As Long, p2 As Long, p As Long
    p1 = InStrRev(fullPath, "\")
    p2 = InStrRev(fullPath, "/")
    p = IIf(p1 > p2, p1, p2)
    If p > 0 Then
        FileIO_GetFileName = Mid$(fullPath, p + 1)
    Else
        FileIO_GetFileName = fullPath
    End If
End Function

Public Function FileIO_GetExtension(ByVal fullPath As String) As String
    Dim nameOnly As String, dotPos As Long
    nameOnly = FileIO_GetFileName(fullPath)
    dotPos = InStrRev(nameOnly, ".")
    If dotPos > 1 Then
        FileIO_GetExtension = LCase$(Mid$(nameOnly, dotPos + 1))
    End If
End Function

Public Function FileIO_Exists(ByVal filePath As String) As Boolean
    On Error Resume Next
    If Len(Trim$(filePath)) = 0 Then Exit Function
    FileIO_Exists = (Len(Dir(filePath, vbNormal Or vbDirectory)) > 0)
    On Error GoTo 0
End Function

Public Sub FileIO_EnsureDir(ByVal folderPath As String)
    On Error Resume Next
    If Len(Trim$(folderPath)) = 0 Then Exit Sub
    If Not FileIO_Exists(folderPath) Then MkDir folderPath
    Err.Clear
    On Error GoTo 0
End Sub

' 纯 VBA 写入文本文件（覆盖模式）
Public Sub FileIO_WriteText(ByVal filePath As String, ByVal content As String)
    Dim fNum As Integer
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, content
    Close #fNum
End Sub

' 纯 VBA 读取全部文本文件内容
Public Function FileIO_ReadText(ByVal filePath As String) As String
    On Error GoTo errHandler
    If Not FileIO_Exists(filePath) Then Exit Function
    Dim fNum As Integer, lineBuf As String, allText As String
    fNum = FreeFile
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, lineBuf
        If Len(allText) > 0 Then
            allText = allText & vbCrLf & lineBuf
        Else
            allText = lineBuf
        End If
    Loop
    Close #fNum
    FileIO_ReadText = allText
    Exit Function
errHandler:
    On Error Resume Next
    Close #fNum
End Function

' 追加带时间戳的日志行到临时目录指定日志文件
Public Sub FileIO_AppendLog(ByVal logFileName As String, ByVal message As String)
    On Error Resume Next
    Dim logPath As String
    logPath = FileIO_JoinPath(FileIO_TempDir(), logFileName)
    Dim fNum As Integer
    fNum = FreeFile
    Open logPath For Append As #fNum
    Print #fNum, "[" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "] " & message
    Close #fNum
    On Error GoTo 0
End Sub

Public Sub FileIO_DeleteIfExists(ByVal filePath As String)
    On Error Resume Next
    If FileIO_Exists(filePath) Then Kill filePath
    Err.Clear
    On Error GoTo 0
End Sub
