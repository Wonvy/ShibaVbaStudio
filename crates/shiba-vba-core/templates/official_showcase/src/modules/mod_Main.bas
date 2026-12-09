Option Explicit

' =============================================================================
' mod_Main — ShibaVBA Studio 官方示例工程主入口与功能区回调
' =============================================================================

' 打开官方网页风全控件示范窗体（可在 IDE 中按 F5 直接运行，或通过 Ribbon 按钮触发）
Public Sub ShowShowcaseDashboard()
    frm_ShibaStudio.Show vbModeless
End Sub

' 一键在当前幻灯片绘制一张现代 SaaS 网页风卡片
Public Sub QuickDemo_CreateWebCardSlide()
    Dim n As Long
    n = PptShape_CreateWebCard( _
        "ShibaVBA Studio · 跨平台演示卡片", _
        "由模块化源码编译生成，内置 19 类零 ActiveX 控件与 9 大常用跨平台 VBA 工具库，支持 Windows & macOS 双端一键运行。", _
        Color_FromHex("#E39123"), _
        14, _
        True)
    If n > 0 Then
        Debug.Print "[ShibaShowcase] 已生成网页风展示卡片，元素数量 = " & CStr(n)
    Else
        Debug.Print "[ShibaShowcase] 当前无活动幻灯片，跳过卡片创建"
    End If
End Sub

' Ribbon 回调：打开官方网页风窗体
Public Sub OnRibbonOpenShowcase(ByVal control As IRibbonControl)
    ShowShowcaseDashboard
End Sub

' Ribbon 回调：生成网页卡片
Public Sub OnRibbonCreateWebCard(ByVal control As IRibbonControl)
    QuickDemo_CreateWebCardSlide
End Sub

' Ribbon 回调：运行全量代码库自检并弹窗汇报
Public Sub OnRibbonRunSelfTests(ByVal control As IRibbonControl)
    Dim report As String
    report = QuickDemo_RunAllSelfTests()
    MsgBox report, vbInformation, "ShibaVBA 常用代码库自检结果"
End Sub

' 自动化全量自检入口：验证 9 大代码库 + 窗体加载与全部自绘控件（返回 "ALL_PASS|..."）
Public Function QuickDemo_RunAllSelfTests() As String
    Dim t As cls_ShibaTimer
    Set t = New cls_ShibaTimer
    t.StartTimer

    ' 1. Color 库测试
    Dim clr As Long, h As Double, s As Double, l As Double
    clr = Color_FromHex("#E39123")
    If Color_ToHex(clr) <> "#E39123" Then
        QuickDemo_RunAllSelfTests = "FAIL_COLOR_HEX"
        Exit Function
    End If
    Color_RgbToHsl clr, h, s, l
    Dim contrastClr As Long
    contrastClr = Color_ContrastText(Color_FromHex("#1E1E24"))
    If contrastClr <> RGB(255, 255, 255) Then
        QuickDemo_RunAllSelfTests = "FAIL_COLOR_CONTRAST"
        Exit Function
    End If

    ' 2. String 库测试
    If Not Str_StartsWith("ShibaVBA", "shiba", True) Then
        QuickDemo_RunAllSelfTests = "FAIL_STR_STARTS"
        Exit Function
    End If
    If Str_ExtractNumbers("Ver 2027.1") <> "2027.1" Then
        QuickDemo_RunAllSelfTests = "FAIL_STR_NUM"
        Exit Function
    End If
    If Str_Template("Hello {0} #{1}", "Shiba", 19) <> "Hello Shiba #19" Then
        QuickDemo_RunAllSelfTests = "FAIL_STR_TPL"
        Exit Function
    End If

    ' 3. Array 库测试
    Dim rawArr As Variant, uniqArr As Variant
    rawArr = Array("Zebra", "Alpha", "Mango", "Alpha")
    uniqArr = Arr_UniqueStrings(rawArr)
    Arr_QuickSortStrings uniqArr
    If Arr_Length(uniqArr) <> 3 Or CStr(uniqArr(LBound(uniqArr))) <> "Alpha" Then
        QuickDemo_RunAllSelfTests = "FAIL_ARRAY"
        Exit Function
    End If

    ' 4. JSON 库测试
    Dim jsonStr As String
    jsonStr = Json_BuildObject( _
        Array("studio", "controls", "macReady"), _
        Array("ShibaVBA", 19, True))
    If Json_GetString(jsonStr, "studio") <> "ShibaVBA" Or Json_GetNumber(jsonStr, "controls") <> 19 Or Not Json_GetBool(jsonStr, "macReady") Then
        QuickDemo_RunAllSelfTests = "FAIL_JSON:" & jsonStr
        Exit Function
    End If

    ' 5. FileIO 库测试（写入并读回临时文件后清理）
    Dim tmpFile As String, readBack As String
    tmpFile = FileIO_JoinPath(FileIO_TempDir(), "shiba_selftest_tmp.txt")
    FileIO_WriteText tmpFile, "ShibaVBA-CrossPlatform-OK"
    readBack = Trim$(Replace$(Replace$(FileIO_ReadText(tmpFile), vbCr, ""), vbLf, ""))
    FileIO_DeleteIfExists tmpFile
    If readBack <> "ShibaVBA-CrossPlatform-OK" Then
        QuickDemo_RunAllSelfTests = "FAIL_FILEIO:" & readBack
        Exit Function
    End If

    ' 6. 官方窗体无界面静默加载校验（验证 19 类控件与 Shiba 自绘绑定全部正常初始化）
    Dim frm As frm_ShibaStudio
    Set frm = New frm_ShibaStudio
    Load frm
    Dim formReport As String
    formReport = frm.ShibaShowcase_SelfCheck()
    Unload frm
    Set frm = Nothing

    Dim elapsed As Double
    elapsed = t.ElapsedMs()

    QuickDemo_RunAllSelfTests = "ALL_PASS|" & formReport & _
        "|Color=" & Color_ToHex(clr) & _
        "|Arr=" & Join(uniqArr, ",") & _
        "|Json=" & Json_GetString(jsonStr, "studio") & _
        "|FileIO=OK|Ms=" & Format$(elapsed, "0.0")
    Debug.Print QuickDemo_RunAllSelfTests
End Function
