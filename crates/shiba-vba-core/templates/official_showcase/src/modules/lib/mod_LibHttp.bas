Option Explicit

' =============================================================================
' mod_LibHttp — 跨平台 HTTP GET / POST 请求库（Windows MSXML2 + macOS curl 自动切换）
' 注意：通过 #If Mac 条件编译隔离平台差异，在 macOS 下不会触发 429 ActiveX 错误！
' =============================================================================

Public Function Http_GetText(ByVal url As String, Optional ByVal timeoutSec As Long = 10) As String
    On Error GoTo errHandler
    #If Mac Then
        Dim safeUrl As String
        safeUrl = Replace$(url, "'", "'\''")
        Http_GetText = MacScript("do shell script ""curl -fsSL --max-time " & CStr(timeoutSec) & " '" & safeUrl & "'""")
    #Else
        Dim req As Object
        Set req = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        req.SetTimeouts timeoutSec * 1000, timeoutSec * 1000, timeoutSec * 1000, timeoutSec * 1000
        req.Open "GET", url, False
        req.SetRequestHeader "Accept", "application/json, text/plain, */*"
        req.Send
        If req.Status >= 200 And req.Status < 300 Then
            Http_GetText = CStr(req.ResponseText)
        End If
        Set req = Nothing
    #End If
    Exit Function
errHandler:
    Http_GetText = ""
End Function

Public Function Http_PostJson(ByVal url As String, ByVal jsonBody As String, Optional ByVal bearerToken As String = "", Optional ByVal timeoutSec As Long = 15) As String
    On Error GoTo errHandler
    #If Mac Then
        Dim tmpBody As String
        tmpBody = FileIO_JoinPath(FileIO_TempDir(), "shiba_http_body.json")
        FileIO_WriteText tmpBody, jsonBody
        Dim authFlag As String
        If Len(bearerToken) > 0 Then
            authFlag = " -H 'Authorization: Bearer " & Replace$(bearerToken, "'", "") & "'"
        End If
        Dim cmd As String
        cmd = "curl -fsSL --max-time " & CStr(timeoutSec) & _
              " -X POST -H 'Content-Type: application/json'" & authFlag & _
              " --data-binary @'" & Replace$(tmpBody, "'", "'\''") & "' '" & Replace$(url, "'", "'\''") & "'"
        Http_PostJson = MacScript("do shell script """ & Replace$(cmd, """", "\""") & """")
        FileIO_DeleteIfExists tmpBody
    #Else
        Dim req As Object
        Set req = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        req.SetTimeouts timeoutSec * 1000, timeoutSec * 1000, timeoutSec * 1000, timeoutSec * 1000
        req.Open "POST", url, False
        req.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
        If Len(bearerToken) > 0 Then
            req.SetRequestHeader "Authorization", "Bearer " & bearerToken
        End If
        req.Send jsonBody
        If req.Status >= 200 And req.Status < 300 Then
            Http_PostJson = CStr(req.ResponseText)
        End If
        Set req = Nothing
    #End If
    Exit Function
errHandler:
    Http_PostJson = ""
End Function
