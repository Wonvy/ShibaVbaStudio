Attribute VB_Name = "mod_ShibaUI"
Option Explicit

#If Mac Then
#ElseIf VBA7 Then
    Private Declare PtrSafe Function Shiba_AsyncKey Lib "user32" Alias "GetAsyncKeyState" (ByVal vKey As Long) As Integer
    Private Declare PtrSafe Sub Shiba_Sleep Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
#Else
    Private Declare Function Shiba_AsyncKey Lib "user32" Alias "GetAsyncKeyState" (ByVal vKey As Long) As Integer
    Private Declare Sub Shiba_Sleep Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
#End If

' =============================================================================
' ShibaPPT 风格扁平窗体主题与悬停交互引擎（纯 MSForms，兼容 Windows & macOS）
' 配色基准：shibappt-ui tokens.css（浅灰底 #F4F4F6 + 卡片白 #FFFFFF + 小柴橙 #E39123）
' =============================================================================

' ---- 主题模式（默认 "auto" 自动跟随 PowerPoint 当前亮/暗主题；也可设为 "light" 或 "dark"） ----
Public Const SHIBA_THEME_MODE As String = "auto"

' 运行时覆盖主题（"" 表示遵循 SHIBA_THEME_MODE；可动态设为 "auto" / "light" / "dark"）
Private mThemeOverride As String
Private mHostThemeCached As Boolean
Private mHostThemeIsDark As Boolean

' ---- 按钮角色常量 ----
Public Const SHIBA_ROLE_SECONDARY As Long = 0
Public Const SHIBA_ROLE_PRIMARY As Long = 1
Public Const SHIBA_ROLE_DANGER As Long = 2

' ---- 浅色主题色板（ShibaPPT Light 现代极简扁平） ----
Public Const CLR_LIGHT_BG As Long = &HF6F4F4              ' #F4F4F6 窗体柔和浅灰底
Public Const CLR_LIGHT_CARD As Long = &HFFFFFF            ' #FFFFFF 纯白卡片 / 输入框 / 次按钮
Public Const CLR_LIGHT_BAR As Long = &HEFEBEB             ' #EBEBEF 底部/顶部工具栏面（替代旧 #0078D7 蓝条）
Public Const CLR_LIGHT_DARKBAR As Long = &H2A2727         ' #27272A 深炭色顶条（如超级刷标题条）
Public Const CLR_LIGHT_FG As Long = &H2A2727              ' #27272A 主文字柔和深炭
Public Const CLR_LIGHT_MUTED As Long = &H7A7171           ' #71717A 次要文字 / 分组标题
Public Const CLR_LIGHT_BORDER As Long = &HE6E0E0          ' #E0E0E6 极细柔和 1px 扁平边框
Public Const CLR_LIGHT_INPUT_BORDER As Long = &HE2DCDC    ' #DCDCE2 输入框扁平边框
Public Const CLR_LIGHT_TRACK As Long = &HE8E2E2           ' #E2E2E8 滑块轨道底色

' ---- 小柴品牌橙主按钮（Normal / Hover / Down，纯平无外框） ----
Public Const CLR_PRIMARY As Long = &H2391E3               ' #E39123 小柴橙
Public Const CLR_PRIMARY_HOVER As Long = &H127ACC         ' #CC7A12 悬停加深橙
Public Const CLR_PRIMARY_DOWN As Long = &HB64AC           ' #AC640B 按下深橙
Public Const CLR_PRIMARY_TEXT As Long = &HA6BB8           ' #B86B0A 浅底橙色文字
Public Const CLR_WHITE As Long = &HFFFFFF                 ' #FFFFFF 纯白

' ---- 次按钮悬停与按下（暖橙微染浅底 + 细橙边） ----
Public Const CLR_SEC_HOVER As Long = &HEBF6FF             ' #FFF6EB 暖橙悬停浅底
Public Const CLR_SEC_DOWN As Long = &HC8E7FD              ' #FDE7C8 按下浅橙底

' ---- 危险操作按钮（删除 / 清空 / 卸载） ----
Public Const CLR_DANGER_FG As Long = &H2626DC             ' #DC2626 警示红字
Public Const CLR_DANGER_BORDER As Long = &HD4D4F5         ' #F5D4D4 柔和浅红细边
Public Const CLR_DANGER_HOVER As Long = &H4444EF          ' #EF4444 悬停红底白字
Public Const CLR_DANGER_DOWN As Long = &H1C1CB9           ' #B91C1C 按下深红底

' ---- 深色主题色板（ShibaPPT / Office Dark 现代极夜扁平） ----
Public Const CLR_DARK_BG As Long = &H1B1818               ' #18181B
Public Const CLR_DARK_CARD As Long = &H2A2626             ' #26262A
Public Const CLR_DARK_BAR As Long = &H241E1E              ' #1E1E24
Public Const CLR_DARK_FG As Long = &HF6F4F4               ' #F4F4F6
Public Const CLR_DARK_MUTED As Long = &HAAA1A1            ' #A1A1AA
Public Const CLR_DARK_BORDER As Long = &H463F3F           ' #3F3F46
Public Const CLR_DARK_INPUT_BORDER As Long = &H544A4A     ' #4A4A54
Public Const CLR_DARK_TRACK As Long = &H423838            ' #383842
Public Const CLR_DARK_THUMB As Long = &H665A5A            ' #5A5A66
Public Const CLR_DARK_DIVIDER As Long = &H383030          ' #303038
Public Const CLR_DARK_ZEBRA As Long = &H272222            ' #222227
Public Const CLR_DARK_ROW_HOVER As Long = &H352E2E        ' #2E2E35
Public Const CLR_DARK_ACCENT_TEXT As Long = &H63B7F5      ' #F5B763 高对比暖橙文字
Public Const CLR_DARK_SEC_HOVER As Long = &H1E2E3B        ' #3B2E1E
Public Const CLR_DARK_SEC_DOWN As Long = &H223B4F         ' #4F3B22
Public Const CLR_DARK_DANGER_FG As Long = &H7171F8        ' #F87171 暗色柔和警示红
Public Const CLR_DARK_DANGER_BORDER As Long = &H2C2C6B    ' #6B2C2C
Public Const CLR_LIGHT_THUMB As Long = &HCCC4C4           ' #C4C4CC
Public Const CLR_LIGHT_DIVIDER As Long = &HF2EFEF         ' #EFEFF2
Public Const CLR_LIGHT_ZEBRA As Long = &HFCFAFA           ' #FAFAFC
Public Const CLR_LIGHT_ROW_HOVER As Long = &HF9F7F7       ' #F7F7F9
Public Const CLR_LIGHT_STATUS_BG As Long = &HF5FDEC       ' #ECFDF5
Public Const CLR_LIGHT_STATUS_FG As Long = &H699605       ' #059669
Public Const CLR_DARK_STATUS_BG As Long = &H252F13        ' #132F25
Public Const CLR_DARK_STATUS_FG As Long = &H99D334        ' #34D399

' ---- 旧 Win10 蓝色常量（用于自动识别并替换为小柴风格） ----
Private Const CLR_OLD_WIN_BLUE As Long = &HD77800         ' #0078D7 = RGB(0, 120, 215)
Private Const CLR_OLD_SYS_HIGHLIGHT As Long = &H8000000D  ' System Highlight
Private Const CLR_OLD_SYS_BTNFACE As Long = &H8000000F    ' System ButtonFace

' 活跃窗体宿主注册表（供 UserForm_MouseMove 快速复位）
Private mActiveHosts As Collection
Private mLastSkinSync As Single

' =============================================================================
' 对外主入口：在 UserForm_Initialize 中调用 Set mShibaUI = ShibaUI_Attach(Me)
' =============================================================================
Public Function ShibaUI_Attach(ByVal frm As Object) As cls_ShibaFormHost
    On Error Resume Next
    Dim host As cls_ShibaFormHost
    ' 每次打开窗体都重新检测，切换 Office 主题后不必重启 PowerPoint
    mHostThemeCached = False
    Set host = New cls_ShibaFormHost
    host.AttachForm frm
    RegisterHost frm, host
    Set ShibaUI_Attach = host
    On Error GoTo 0
End Function

' 供窗体空白处 UserForm_MouseMove 调用：立刻复位当前悬停状态
Public Sub ShibaUI_ResetHover(ByVal frm As Object)
    On Error Resume Next
    If frm Is Nothing Then Exit Sub
    If mActiveHosts Is Nothing Then Exit Sub
    Dim key As String
    key = GetFormKey(frm)
    Dim host As cls_ShibaFormHost
    Set host = mActiveHosts(key)
    If Not host Is Nothing Then host.ResetHover
    ' 顺带同步皮肤（限频），业务代码改了控件的显示状态后无需手动调用
    If Abs(Timer - mLastSkinSync) > 0.5 Then
        mLastSkinSync = Timer
        ShibaUI_SyncSkins frm
    End If
    On Error GoTo 0
End Sub

' 让自绘皮肤跟随原控件的 Visible / Enabled（以及 Label 按钮的位置）。
' 业务代码在运行时改了这些属性后调用；鼠标划过窗体时也会自动同步。
Public Sub ShibaUI_SyncSkins(ByVal frm As Object)
    On Error Resume Next
    If frm Is Nothing Then Exit Sub
    Dim host As cls_ShibaFormHost
    If mActiveHosts Is Nothing Then Exit Sub
    Set host = mActiveHosts(GetFormKey(frm))
    If Not host Is Nothing Then host.SyncAll
    On Error GoTo 0
End Sub

' 窗体激活时：外观跟上初始化代码改过的内容，并立刻整窗画好，避免先闪出原生控件
Public Sub ShibaUI_FirstPaint(ByVal frm As Object)
    On Error Resume Next
    ShibaUI_SyncSkins frm
    frm.Repaint
    On Error GoTo 0
End Sub

' 控件所在位置实际看到的底色：容器底色，或盖在容器上的不透明底板。圆角四周要用它填。
' cache 由窗体管理器传入，避免每个控件都把同容器的控件扫一遍
Public Function ShibaUI_SurfaceBehind(ByVal ctl As Object, Optional ByVal cache As Collection = Nothing) As Long
    On Error Resume Next
    Dim p As Object, x As Object, cx As Single, cy As Single, plates As Collection, k As String
    ShibaUI_SurfaceBehind = ShibaUI_BgColor()
    Set p = ctl.Parent
    If p Is Nothing Then Exit Function
    If TypeName(p) = "Page" Then ShibaUI_SurfaceBehind = ShibaUI_CardColor() Else ShibaUI_SurfaceBehind = p.BackColor
    k = CStr(ObjPtr(p))
    If Not cache Is Nothing Then Set plates = cache(k)
    If plates Is Nothing Then
        Set plates = New Collection
        For Each x In p.Controls
            If TypeName(x) = "Label" Or TypeName(x) = "Image" Then
                If x.BackStyle = fmBackStyleOpaque And Left$(x.Name, 4) <> "__sb" And Left$(x.Name, 2) <> "sh" Then
                    If x.Parent Is p Then plates.Add x
                End If
            End If
        Next x
        If Not cache Is Nothing Then cache.Add plates, k
    End If
    cx = ctl.Left + IIf(ctl.Width > 12, 5!, ctl.Width / 2!)
    cy = ctl.Top + ctl.Height / 2!
    For Each x In plates
        If Not x Is ctl Then
            If x.Visible And x.Left <= cx And x.Left + x.Width > cx And x.Top <= cy And x.Top + x.Height > cy Then
                If x.Width * x.Height > ctl.Width * ctl.Height Then ShibaUI_SurfaceBehind = x.BackColor
            End If
        End If
    Next x
    On Error GoTo 0
End Function

' 自绘控件替原生控件触发事件。用代码改 Value 只会引发 Change，SpinUp / SpinDown / Scroll
' 不会触发；MSForms 的 Label 快速连点时第二下也只有 DblClick 没有 Click。
' 构建时会在窗体里织入 ShibaUI_RaiseEvent，由它调用窗体自己的事件过程。
Public Sub ShibaUI_FireEvent(ByVal ctl As Object, ByVal evt As String)
    Dim f As Object, ok As Boolean, nm As String
    Set f = ShibaUI_HostForm(ctl)
    If f Is Nothing Then Exit Sub
    On Error Resume Next
    nm = ctl.Name
    ok = f.ShibaUI_RaiseEvent("") ' 旧版构建的窗体没有这个过程
    On Error GoTo 0
    If ok Then f.ShibaUI_RaiseEvent nm & "_" & evt
End Sub

' 控件所在的窗体（穿过 Frame / Page / MultiPage）
Public Function ShibaUI_HostForm(ByVal ctl As Object) As Object
    On Error Resume Next
    Dim p As Object, f As Object
    Set p = ctl.Parent
    Do While TypeName(p) = "Frame" Or TypeName(p) = "Page" Or TypeName(p) = "MultiPage"
        Set p = p.Parent
    Loop
    If p Is Nothing Then Exit Function
    For Each f In VBA.UserForms
        If f Is p Then Set ShibaUI_HostForm = f: Exit Function
    Next f
    Set ShibaUI_HostForm = p
End Function

' 等待 secs 秒：鼠标左键一直按着返回 True，中途松开返回 False
Public Function ShibaUI_HoldWait(ByVal secs As Single) As Boolean
    #If Mac Then
        Exit Function
    #Else
        Dim t As Single
        t = Timer
        Do
            DoEvents
            If Not ShibaUI_MouseHeld() Then Exit Function
            If Timer - t >= secs Or Timer < t Then Exit Do
            Shiba_Sleep 8
        Loop
        ShibaUI_HoldWait = True
    #End If
End Function

Private Function ShibaUI_MouseHeld() As Boolean
    #If Mac Then
    #Else
        ' 左右键互换时系统报告的是物理键，两个都查
        ShibaUI_MouseHeld = (Shiba_AsyncKey(1) < 0) Or (Shiba_AsyncKey(2) < 0)
    #End If
End Function

' 注销已关闭窗体（由 cls_ShibaFormHost.Class_Terminate 自动调用）
Public Sub ShibaUI_UnregisterKey(ByVal key As String)
    On Error Resume Next
    If mActiveHosts Is Nothing Then Exit Sub
    If Len(key) > 0 Then mActiveHosts.Remove key
    On Error GoTo 0
End Sub

' 读取扁平按钮文案（兼容三层垂直居中按钮与普通按钮）
Public Function ShibaUI_GetBtnCaption(ByVal frm As Object, ByVal btnCtrl As Object) As String
    On Error Resume Next
    If Not frm Is Nothing And Not btnCtrl Is Nothing And Not mActiveHosts Is Nothing Then
        Dim host As cls_ShibaFormHost
        Set host = mActiveHosts(GetFormKey(frm))
        If Not host Is Nothing Then
            Dim cap As String
            cap = host.GetBtnCaption(btnCtrl.Name)
            If Len(cap) > 0 Then
                ShibaUI_GetBtnCaption = cap
                Exit Function
            End If
        End If
    End If
    If Not btnCtrl Is Nothing Then ShibaUI_GetBtnCaption = CStr(btnCtrl.Caption)
    On Error GoTo 0
End Function

' 动态更新扁平按钮文案（同步刷新垂直居中显示层）
Public Sub ShibaUI_SetBtnCaption(ByVal frm As Object, ByVal btnCtrl As Object, ByVal newCaption As String)
    On Error Resume Next
    If Not frm Is Nothing And Not btnCtrl Is Nothing And Not mActiveHosts Is Nothing Then
        Dim host As cls_ShibaFormHost
        Set host = mActiveHosts(GetFormKey(frm))
        If Not host Is Nothing Then
            If host.SetBtnCaption(btnCtrl.Name, newCaption) Then Exit Sub
        End If
    End If
    If Not btnCtrl Is Nothing Then btnCtrl.Caption = newCaption
    On Error GoTo 0
End Sub

' 判断 Label 是否为构建期由 CommandButton 转换而来的纯扁平按钮
Public Function ShibaUI_IsConvertedFlatButton(ByVal lbl As MSForms.Label) As Boolean
    On Error Resume Next
    If lbl Is Nothing Then Exit Function
    ShibaUI_IsConvertedFlatButton = (Left$(CStr(lbl.Tag), 11) = "__SHIBABTN|")
    On Error GoTo 0
End Function

' 创建并挂载纯 MSForms 自绘扁平滑块（替代 ActiveX Slider）
Public Function ShibaUI_CreateSlider(ByVal hostFrame As MSForms.Frame, _
                                     Optional ByVal minVal As Long = 0, _
                                     Optional ByVal maxVal As Long = 100, _
                                     Optional ByVal initVal As Long = 0, _
                                     Optional ByVal logicalName As String = "") As cls_ShibaSlider
    Dim s As cls_ShibaSlider
    Set s = New cls_ShibaSlider
    s.Attach hostFrame, minVal, maxVal, initVal, logicalName
    Set ShibaUI_CreateSlider = s
End Function

' 创建并挂载纯 MSForms 扁平多列表视图（替代 ActiveX ListView）
Public Function ShibaUI_CreateListView(ByVal hostFrame As MSForms.Frame) As cls_ShibaListView
    Dim lv As cls_ShibaListView
    Set lv = New cls_ShibaListView
    lv.Attach hostFrame
    Set ShibaUI_CreateListView = lv
End Function

' 创建并挂载纯 MSForms 扁平进度条（替代 ActiveX ProgressBar）
Public Function ShibaUI_CreateProgressBar(ByVal hostFrame As MSForms.Frame, _
                                          Optional ByVal minVal As Long = 0, _
                                          Optional ByVal maxVal As Long = 100, _
                                          Optional ByVal initVal As Long = 0, _
                                          Optional ByVal showText As Boolean = True, _
                                          Optional ByVal logicalName As String = "") As cls_ShibaProgressBar
    Dim pb As cls_ShibaProgressBar
    Set pb = New cls_ShibaProgressBar
    pb.Attach hostFrame, minVal, maxVal, initVal, showText, logicalName
    Set ShibaUI_CreateProgressBar = pb
End Function

' 创建并挂载纯 MSForms 现代开关（Switch）
Public Function ShibaUI_CreateSwitch(ByVal hostFrame As MSForms.Frame, _
                                     Optional ByVal initVal As Boolean = False, _
                                     Optional ByVal captionText As String = "", _
                                     Optional ByVal logicalName As String = "") As cls_ShibaSwitch
    Dim sw As cls_ShibaSwitch
    Set sw = New cls_ShibaSwitch
    sw.Attach hostFrame, initVal, captionText, logicalName
    Set ShibaUI_CreateSwitch = sw
End Function

' 自动检测当前 PowerPoint / Office 宿主主题是否为深色（Windows Office 注册表 & macOS 外观）
Public Function ShibaUI_DetectHostThemeIsDark(Optional ByVal forceRefresh As Boolean = False) As Boolean
    On Error Resume Next
    If mHostThemeCached And Not forceRefresh Then
        ShibaUI_DetectHostThemeIsDark = mHostThemeIsDark
        Exit Function
    End If

    Dim detectedDark As Boolean
    detectedDark = False

    #If Mac Then
        Dim aquaOverride As String
        aquaOverride = Trim$(MacScript("do shell script ""defaults read com.microsoft.Powerpoint NSRequiresAquaSystemAppearance 2>/dev/null || echo 0"""))
        If aquaOverride <> "1" Then
            Dim macStyle As String
            macStyle = Trim$(MacScript("do shell script ""defaults read -g AppleInterfaceStyle 2>/dev/null || echo Light"""))
            detectedDark = (StrComp(macStyle, "Dark", vbTextCompare) = 0)
        End If
    #Else
        Dim sh As Object
        Set sh = CreateObject("WScript.Shell")
        If Not sh Is Nothing Then
            Dim uiTheme As Variant
            uiTheme = Empty
            Err.Clear
            uiTheme = sh.RegRead("HKCU\Software\Microsoft\Office\16.0\Common\UI Theme")
            If Err.Number <> 0 Then
                Err.Clear
                uiTheme = sh.RegRead("HKCU\Software\Microsoft\Office\15.0\Common\UI Theme")
            End If
            If Err.Number = 0 And IsNumeric(uiTheme) Then
                Select Case CLng(uiTheme)
                    Case 3, 4 ' Dark Gray / Black
                        detectedDark = True
                    Case 0, 5 ' Colorful / White
                        detectedDark = False
                    Case Else ' 6/7 = Use System Setting -> 回退检测 Windows 系统应用亮暗主题
                        Err.Clear
                        Dim sysLight As Variant
                        sysLight = sh.RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize\AppsUseLightTheme")
                        If Err.Number = 0 And IsNumeric(sysLight) Then
                            detectedDark = (CLng(sysLight) = 0)
                        End If
                End Select
            Else
                ' 未显式配置 Office UI Theme 时，回退跟随 Windows 系统亮暗主题
                Err.Clear
                Dim winLight As Variant
                winLight = sh.RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize\AppsUseLightTheme")
                If Err.Number = 0 And IsNumeric(winLight) Then
                    detectedDark = (CLng(winLight) = 0)
                End If
            End If
            Set sh = Nothing
        End If
    #End If

    mHostThemeIsDark = detectedDark
    mHostThemeCached = True
    ShibaUI_DetectHostThemeIsDark = mHostThemeIsDark
    On Error GoTo 0
End Function

Public Sub ShibaUI_RefreshHostTheme()
    mHostThemeCached = False
    Call ShibaUI_DetectHostThemeIsDark(True)
End Sub

Public Sub ShibaUI_SetThemeMode(ByVal mode As String)
    mThemeOverride = LCase$(Trim$(mode))
    If mThemeOverride = "auto" Or Len(mThemeOverride) = 0 Then
        ShibaUI_RefreshHostTheme
    End If
End Sub

Public Function ShibaUI_GetEffectiveTheme() As String
    If ShibaUI_IsDark() Then
        ShibaUI_GetEffectiveTheme = "dark"
    Else
        ShibaUI_GetEffectiveTheme = "light"
    End If
End Function

Public Function ShibaUI_IsDark() As Boolean
    Dim m As String
    If Len(mThemeOverride) > 0 Then
        m = mThemeOverride
    Else
        m = LCase$(Trim$(SHIBA_THEME_MODE))
    End If
    Select Case m
        Case "dark":  ShibaUI_IsDark = True
        Case "light": ShibaUI_IsDark = False
        Case Else:    ShibaUI_IsDark = ShibaUI_DetectHostThemeIsDark(False)
    End Select
End Function

Public Function ShibaUI_BgColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_BgColor = CLR_DARK_BG Else ShibaUI_BgColor = CLR_LIGHT_BG
End Function

Public Function ShibaUI_CardColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_CardColor = CLR_DARK_CARD Else ShibaUI_CardColor = CLR_LIGHT_CARD
End Function

Public Function ShibaUI_BarColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_BarColor = CLR_DARK_BAR Else ShibaUI_BarColor = CLR_LIGHT_BAR
End Function

Public Function ShibaUI_FgColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_FgColor = CLR_DARK_FG Else ShibaUI_FgColor = CLR_LIGHT_FG
End Function

Public Function ShibaUI_MutedColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_MutedColor = CLR_DARK_MUTED Else ShibaUI_MutedColor = CLR_LIGHT_MUTED
End Function

Public Function ShibaUI_BorderColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_BorderColor = CLR_DARK_BORDER Else ShibaUI_BorderColor = CLR_LIGHT_BORDER
End Function

Public Function ShibaUI_InputBorderColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_InputBorderColor = CLR_DARK_INPUT_BORDER Else ShibaUI_InputBorderColor = CLR_LIGHT_INPUT_BORDER
End Function

Public Function ShibaUI_TrackColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_TrackColor = CLR_DARK_TRACK Else ShibaUI_TrackColor = CLR_LIGHT_TRACK
End Function

Public Function ShibaUI_ThumbColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_ThumbColor = CLR_DARK_THUMB Else ShibaUI_ThumbColor = CLR_LIGHT_THUMB
End Function

Public Function ShibaUI_RowDividerColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_RowDividerColor = CLR_DARK_DIVIDER Else ShibaUI_RowDividerColor = CLR_LIGHT_DIVIDER
End Function

Public Function ShibaUI_ZebraColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_ZebraColor = CLR_DARK_ZEBRA Else ShibaUI_ZebraColor = CLR_LIGHT_ZEBRA
End Function

Public Function ShibaUI_RowHoverColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_RowHoverColor = CLR_DARK_ROW_HOVER Else ShibaUI_RowHoverColor = CLR_LIGHT_ROW_HOVER
End Function

Public Function ShibaUI_AccentTextColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_AccentTextColor = CLR_DARK_ACCENT_TEXT Else ShibaUI_AccentTextColor = CLR_PRIMARY_TEXT
End Function

' 是否为接近白色的中性浅灰（各通道 >= 224 且彼此接近）；系统颜色返回 False
Public Function ShibaUI_IsLightNeutral(ByVal clr As Long) As Boolean
    Dim r As Long, g As Long, b As Long
    If clr < 0 Then Exit Function
    r = clr And &HFF&: g = (clr \ &H100&) And &HFF&: b = (clr \ &H10000) And &HFF&
    ShibaUI_IsLightNeutral = (r >= 224 And g >= 224 And b >= 224 And Abs(r - g) <= 10 And Abs(g - b) <= 10 And Abs(r - b) <= 10)
End Function

' 业务代码写死的文字颜色在深色主题下的适配：黑 / 深灰改为主文字色，纯红改为柔和红，其余保持
Public Function ShibaUI_AdaptTextColor(ByVal clr As Long) As Long
    ShibaUI_AdaptTextColor = clr
    If clr <= 0 Then
        ShibaUI_AdaptTextColor = ShibaUI_FgColor()
    ElseIf ShibaUI_IsDark() Then
        If clr = vbRed Then
            ShibaUI_AdaptTextColor = CLR_DARK_DANGER_FG
        ElseIf ShibaUI_IsDarkSurface(clr) Then
            ShibaUI_AdaptTextColor = ShibaUI_FgColor()
        End If
    End If
End Function

Public Function ShibaUI_DangerFgColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_DangerFgColor = CLR_DARK_DANGER_FG Else ShibaUI_DangerFgColor = CLR_DANGER_FG
End Function

Public Function ShibaUI_DangerBorderColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_DangerBorderColor = CLR_DARK_DANGER_BORDER Else ShibaUI_DangerBorderColor = CLR_DANGER_BORDER
End Function

Public Function ShibaUI_StatusPillBg() As Long
    If ShibaUI_IsDark() Then ShibaUI_StatusPillBg = CLR_DARK_STATUS_BG Else ShibaUI_StatusPillBg = CLR_LIGHT_STATUS_BG
End Function

Public Function ShibaUI_StatusPillFg() As Long
    If ShibaUI_IsDark() Then ShibaUI_StatusPillFg = CLR_DARK_STATUS_FG Else ShibaUI_StatusPillFg = CLR_LIGHT_STATUS_FG
End Function

Public Function ShibaUI_SecHoverColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_SecHoverColor = CLR_DARK_SEC_HOVER Else ShibaUI_SecHoverColor = CLR_SEC_HOVER
End Function

Public Function ShibaUI_SecDownColor() As Long
    If ShibaUI_IsDark() Then ShibaUI_SecDownColor = CLR_DARK_SEC_DOWN Else ShibaUI_SecDownColor = CLR_SEC_DOWN
End Function

Public Function ShibaUI_FontName() As String
    #If Mac Then
        ShibaUI_FontName = "PingFang SC"
    #Else
        ShibaUI_FontName = "Microsoft YaHei UI"
    #End If
End Function

Public Function ShibaUI_IsOldWinBlue(ByVal clr As Long) As Boolean
    ShibaUI_IsOldWinBlue = (clr = CLR_OLD_WIN_BLUE Or clr = CLR_OLD_SYS_HIGHLIGHT)
End Function

Public Function ShibaUI_IsSystemGray(ByVal clr As Long) As Boolean
    ShibaUI_IsSystemGray = (clr = CLR_OLD_SYS_BTNFACE Or clr = RGB(240, 240, 240))
End Function

Public Function ShibaUI_IsDarkSurface(ByVal clr As Long) As Boolean
    If clr < 0 Then Exit Function
    Dim r As Long, g As Long, b As Long
    r = clr And &HFF&
    g = (clr \ &H100&) And &HFF&
    b = (clr \ &H10000) And &HFF&
    ShibaUI_IsDarkSurface = ((r * 299 + g * 587 + b * 114) < 110000)
End Function

' ---- 判断按钮语义角色（Primary / Danger / Secondary） ----
Public Function ShibaUI_ClassifyButtonRole(ByVal ctrlName As String, ByVal cap As String, ByVal origBg As Long) As Long
    Dim n As String, c As String
    n = LCase$(Trim$(ctrlName))
    c = Trim$(cap)

    ' 1. 取消 / 关闭永远保持次按钮，防止误点
    If InStr(1, n, "cancel", vbTextCompare) > 0 _
       Or InStr(1, n, "close", vbTextCompare) > 0 _
       Or InStr(1, c, ChrW(&H53D6) & ChrW(&H6D88), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H5173) & ChrW(&H95ED), vbBinaryCompare) > 0 Then
        ShibaUI_ClassifyButtonRole = SHIBA_ROLE_SECONDARY
        Exit Function
    End If

    ' 2. 危险操作（删除 / 清空 / 清除 / 卸载 / 删）
    If InStr(1, n, "del", vbTextCompare) > 0 _
       Or InStr(1, n, "clear", vbTextCompare) > 0 _
       Or InStr(1, n, "remove", vbTextCompare) > 0 _
       Or InStr(1, c, ChrW(&H5220), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H6E05) & ChrW(&H7A7A), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H6E05) & ChrW(&H9664), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H5378) & ChrW(&H8F7D), vbBinaryCompare) > 0 Then
        ShibaUI_ClassifyButtonRole = SHIBA_ROLE_DANGER
        Exit Function
    End If

    ' 3. 主操作 CTA（确定 / 应用 / 导出 / 生成 / 保存 / 开始 / 下一步 / 更新 / 转曲 / 同步 / 一键 / 拷贝 / 粘贴 / 更改 / 设置 / 添加）
    If n = "btok" Or n = "bt_ok" Or n = "btn_ok" Or n = "cbn_ok" Or n = "button_ok" Or n = "btn_run" _
       Or Left$(n, 6) = "btnext" Or Left$(n, 9) = "btnexport" Or Left$(n, 9) = "cbgreate" _
       Or InStr(1, c, ChrW(&H786E) & ChrW(&H5B9A), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H5E94) & ChrW(&H7528), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H5BFC) & ChrW(&H51FA), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H751F) & ChrW(&H6210), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H4FDD) & ChrW(&H5B58), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H4E0B) & ChrW(&H4E00) & ChrW(&H6B65), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H4E00) & ChrW(&H952E), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H8F6C) & ChrW(&H66F2), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H66F4) & ChrW(&H65B0) & ChrW(&H4E3B) & ChrW(&H9898), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H540C) & ChrW(&H6B65), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H6DFB) & ChrW(&H52A0), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H66F4) & ChrW(&H6539), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H7C98) & ChrW(&H8D34) & ChrW(&H6837) & ChrW(&H5F0F), vbBinaryCompare) > 0 _
       Or InStr(1, c, ChrW(&H62F7) & ChrW(&H8D1D) & ChrW(&H6837) & ChrW(&H5F0F), vbBinaryCompare) > 0 Then
        ShibaUI_ClassifyButtonRole = SHIBA_ROLE_PRIMARY
        Exit Function
    End If

    ' 4. 原先就是 #0078D7 蓝底且带简短文案的按钮也映射为小柴橙主按钮
    If ShibaUI_IsOldWinBlue(origBg) And Len(c) > 0 And Len(c) <= 10 Then
        ShibaUI_ClassifyButtonRole = SHIBA_ROLE_PRIMARY
        Exit Function
    End If

    ShibaUI_ClassifyButtonRole = SHIBA_ROLE_SECONDARY
End Function

' ---- 判断不透明 Label 是否为“可点击扁平按钮”（避开色块、滑块、背景条、状态栏） ----
Public Function ShibaUI_IsClickableLabelButton(ByVal lbl As MSForms.Label) As Boolean
    On Error Resume Next
    If lbl Is Nothing Then Exit Function
    Dim n As String, c As String
    n = LCase$(lbl.Name)
    c = Trim$(lbl.Caption)

    ' 空文案 Label（背景条、分割线、颜色预览块）绝不作为按钮
    If Len(c) = 0 Then Exit Function
    ' 明确排除滑块、主题色块、字体预览、路径展示等特殊 Label
    If InStr(1, n, "slider", vbTextCompare) > 0 _
       Or InStr(1, n, "thumb", vbTextCompare) > 0 _
       Or InStr(1, n, "theme", vbTextCompare) > 0 _
       Or InStr(1, n, "fonttest", vbTextCompare) > 0 _
       Or InStr(1, n, "tips", vbTextCompare) > 0 _
       Or InStr(1, n, "help", vbTextCompare) > 0 _
       Or InStr(1, n, "imgpath", vbTextCompare) > 0 _
       Or InStr(1, n, "vtitle", vbTextCompare) > 0 _
       Or n = "lb_none" _
       Or Left$(n, 11) = "label_slide" _
       Or Left$(n, 8) = "label_bk" _
       Or Left$(n, 12) = "label_footer" Then
        Exit Function
    End If

    ' 仅处理不透明背景的按钮样式 Label
    If lbl.BackStyle <> fmBackStyleOpaque Then Exit Function

    ' 按命名习惯或旧蓝底样式识别按钮 Label
    If Left$(n, 2) = "bt" _
       Or Left$(n, 3) = "btn" _
       Or Left$(n, 3) = "cbn" _
       Or Left$(n, 4) = "cbtn" _
       Or Left$(n, 3) = "sbn" _
       Or Left$(n, 8) = "cbgreate" _
       Or Left$(n, 13) = "commandbutton" _
       Or n = "lb_path" _
       Or n = "lblupdate" _
       Or ShibaUI_IsOldWinBlue(lbl.BackColor) Then
        ShibaUI_IsClickableLabelButton = True
        Exit Function
    End If

    ' 窄高纯白独立操作项（如 frm_Spancing.Label18 = "取消"、frm_PhotoShop_Background 的按钮 Label）
    If lbl.BackColor = CLR_WHITE And lbl.Height >= 18 And lbl.Height <= 34 And Len(c) <= 8 Then
        If Right$(c, 1) <> ":" And Right$(c, 1) <> ChrW(&HFF1A) Then
            ShibaUI_IsClickableLabelButton = True
        End If
    End If
    On Error GoTo 0
End Function

' ---- 统一字体（保留原字号和粗体） ----
Public Sub ShibaUI_ApplyFont(ByVal ctrl As Object)
    On Error Resume Next
    Dim fName As String
    fName = LCase$(ctrl.Font.Name)
    If fName = "" Or InStr(fName, "song") > 0 Or InStr(fName, "simsun") > 0 _
       Or InStr(fName, ChrW(&H5B8B)) > 0 Or fName = "tahoma" _
       Or fName = "ms sans serif" Or fName = "arial" Or fName = "microsoft yahei" Then
        ctrl.Font.Name = ShibaUI_FontName()
    End If
    On Error GoTo 0
End Sub

Public Function GetFormKey(ByVal frm As Object) As String
    GetFormKey = "F_" & CStr(ObjPtr(frm))
End Function

Private Sub RegisterHost(ByVal frm As Object, ByVal host As cls_ShibaFormHost)
    On Error Resume Next
    If mActiveHosts Is Nothing Then Set mActiveHosts = New Collection
    Dim key As String
    key = GetFormKey(frm)
    host.HostKey = key
    mActiveHosts.Remove key
    mActiveHosts.Add host, key
    On Error GoTo 0
End Sub
