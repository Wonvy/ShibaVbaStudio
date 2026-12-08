Attribute VB_Name = "mod_ShibaUI"
Option Explicit

' =============================================================================
' ShibaPPT 风格扁平窗体主题与悬停交互引擎（纯 MSForms，兼容 Windows & macOS）
' 配色基准：shibappt-ui tokens.css（浅灰底 #F4F4F6 + 卡片白 #FFFFFF + 小柴橙 #E39123）
' =============================================================================

' ---- 主题模式（默认 light 与 MSForms 标题栏/MultiPage 融为一体；可改为 "dark"） ----
Public Const SHIBA_THEME_MODE As String = "light"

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

' ---- 深色主题备用色板（ShibaPPT Dark） ----
Public Const CLR_DARK_BG As Long = &H1B1818               ' #18181B
Public Const CLR_DARK_CARD As Long = &H2A2626             ' #26262A
Public Const CLR_DARK_BAR As Long = &H221E1E              ' #1E1E22
Public Const CLR_DARK_FG As Long = &HF6F4F4               ' #F4F4F6
Public Const CLR_DARK_MUTED As Long = &HAAA1A1            ' #A1A1AA
Public Const CLR_DARK_BORDER As Long = &H463F3F           ' #3F3F46
Public Const CLR_DARK_SEC_HOVER As Long = &H263642        ' #423626
Public Const CLR_DARK_SEC_DOWN As Long = &H2D4557         ' #57452D

' ---- 旧 Win10 蓝色常量（用于自动识别并替换为小柴风格） ----
Private Const CLR_OLD_WIN_BLUE As Long = &HD77800         ' #0078D7 = RGB(0, 120, 215)
Private Const CLR_OLD_SYS_HIGHLIGHT As Long = &H8000000D  ' System Highlight
Private Const CLR_OLD_SYS_BTNFACE As Long = &H8000000F    ' System ButtonFace

' 活跃窗体宿主注册表（供 UserForm_MouseMove 快速复位）
Private mActiveHosts As Collection

' =============================================================================
' 对外主入口：在 UserForm_Initialize 中调用 Set mShibaUI = ShibaUI_Attach(Me)
' =============================================================================
Public Function ShibaUI_Attach(ByVal frm As Object) As cls_ShibaFormHost
    On Error Resume Next
    Dim host As cls_ShibaFormHost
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
    On Error GoTo 0
End Sub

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

Public Function ShibaUI_IsDark() As Boolean
    ShibaUI_IsDark = (LCase$(SHIBA_THEME_MODE) = "dark")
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
    If ShibaUI_IsDark() Then ShibaUI_InputBorderColor = CLR_DARK_BORDER Else ShibaUI_InputBorderColor = CLR_LIGHT_INPUT_BORDER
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
