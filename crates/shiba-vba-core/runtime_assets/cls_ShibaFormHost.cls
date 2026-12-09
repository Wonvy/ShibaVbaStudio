VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaFormHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 单个 UserForm 的扁平化与悬停交互生命周期管理器
' 窗体 Unload 时自动释放全部事件监听对象，无内存泄漏、支持多非模态窗体同时打开
' =============================================================================

Public HostKey As String

Private mBtns As Collection
Private mInputs As Collection
Private mResets As Collection
Private mExtras As Collection    ' cls_ShibaTabs / cls_ShibaSpin / cls_ShibaScroll / cls_ShibaToggle
Private mStyled As Collection    ' 已处理控件名集合，防止 MSForms.Controls 扁平枚举导致二次处理
Private mActiveHover As Object   ' 当前处于悬停态的交互处理器

Private Sub Class_Initialize()
    Set mBtns = New Collection
    Set mInputs = New Collection
    Set mResets = New Collection
    Set mExtras = New Collection
    Set mStyled = New Collection
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    ShibaUI_UnregisterKey HostKey
    Set mActiveHover = Nothing
    Set mBtns = Nothing
    Set mInputs = Nothing
    Set mResets = Nothing
    Set mExtras = Nothing
    Set mStyled = Nothing
    On Error GoTo 0
End Sub

Private Function TryMarkStyled(ByVal ctrlName As String) As Boolean
    On Error GoTo dup
    mStyled.Add True, LCase$(ctrlName)
    TryMarkStyled = True
    Exit Function
dup:
    Err.Clear
    TryMarkStyled = False
End Function

Public Sub AttachForm(ByVal frm As Object)
    On Error Resume Next
    If frm Is Nothing Then Exit Sub

    ' 窗体自身底色与字体
    frm.BackColor = ShibaUI_BgColor()
    frm.ForeColor = ShibaUI_FgColor()
    ShibaUI_ApplyFont frm

    ' 递归美化并挂载全部控件（按实际父容器分层，含 Frame / MultiPage 嵌套子控件）
    StyleContainer frm, frm.Controls, False
    On Error GoTo 0
End Sub

' 设置当前悬停控件，并自动复位前一个悬停控件（解决按钮紧挨切换不复位问题）
Public Sub SetActiveHover(ByVal item As Object)
    On Error Resume Next
    If Not mActiveHover Is Nothing Then
        If Not (mActiveHover Is item) Then
            mActiveHover.ApplyNormal
        End If
    End If
    Set mActiveHover = item
    On Error GoTo 0
End Sub

' 鼠标移到窗体空白区 / Frame / 静态 Label 时复位
Public Sub ResetHover()
    On Error Resume Next
    If Not mActiveHover Is Nothing Then
        mActiveHover.ApplyNormal
        Set mActiveHover = Nothing
    End If
    On Error GoTo 0
End Sub

' 根据控件名获取或更新已挂接扁平按钮的文字（供三层垂直居中按钮使用）
Public Function GetBtnCaption(ByVal btnName As String) As String
    On Error Resume Next
    Dim b As cls_ShibaBtn
    For Each b In mBtns
        If StrComp(b.ButtonName, btnName, vbTextCompare) = 0 Then
            GetBtnCaption = b.CaptionText
            Exit Function
        End If
    Next b
    On Error GoTo 0
End Function

Public Function SetBtnCaption(ByVal btnName As String, ByVal newCaption As String) As Boolean
    On Error Resume Next
    Dim b As cls_ShibaBtn
    For Each b In mBtns
        If StrComp(b.ButtonName, btnName, vbTextCompare) = 0 Then
            b.SetCaptionText newCaption
            SetBtnCaption = True
            Exit Function
        End If
    Next b
    On Error GoTo 0
End Function

' =============================================================================
' 递归遍历容器内控件：统一扁平化 + 绑定悬停/按下交互
' （先将当前容器控件快照至 Collection，避免动态创建扁平按钮底板层时影响集合枚举）
' =============================================================================
Private Sub StyleContainer(ByVal containerObj As Object, ByVal ctrls As Object, ByVal onDarkSurface As Boolean)
    On Error Resume Next
    If ctrls Is Nothing Then Exit Sub

    ' 仅收集直接隶属于当前 containerObj 的子控件，避免 UserForm.Controls 递归枚举触发重复处理
    Dim snap As Collection
    Set snap = New Collection
    Dim c As Object
    For Each c In ctrls
        If c.Parent Is containerObj Then
            snap.Add c
        End If
    Next c

    Dim tName As String
    Dim origBg As Long
    Dim origFg As Long
    Dim childDark As Boolean

    For Each c In snap
        If Not TryMarkStyled(c.Name) Then GoTo nextCtrl
        tName = TypeName(c)
        origBg = 0
        origFg = 0
        origBg = c.BackColor
        origFg = c.ForeColor

        Select Case tName
            Case "CommandButton"
                StyleCommandButton c, origBg

            Case "Label"
                StyleLabel c, origBg, origFg, onDarkSurface

            Case "Frame"
                If Left$(LCase$(c.Name), 4) = "shs_" Or Left$(LCase$(c.Name), 5) = "shlv_" Or Left$(LCase$(c.Name), 5) = "shpb_" Or Left$(LCase$(c.Name), 5) = "shsw_" Or Left$(CStr(c.Tag), 16) = "__SHIBA_WIDGET__|" Then
                    ' 纯 MSForms 自绘滑块 / 列表视图 / 进度条 / 开关宿主，由对应组件类自行管理外观与子控件
                Else
                    childDark = StyleFrame(c, origBg)
                    StyleContainer c, c.Controls, childDark
                End If

            Case "MultiPage"
                c.BackColor = ShibaUI_BgColor()
                c.ForeColor = ShibaUI_FgColor()
                ShibaUI_ApplyFont c
                HookResetControl c
                Dim pg As Object
                For Each pg In c.Pages
                    StyleContainer pg, pg.Controls, False
                Next pg
                Dim mpTabs As cls_ShibaTabs
                Set mpTabs = New cls_ShibaTabs
                mpTabs.AttachMultiPage c, Me
                mExtras.Add mpTabs

            Case "TabStrip"
                Dim tsTabs As cls_ShibaTabs
                Set tsTabs = New cls_ShibaTabs
                tsTabs.AttachTabStrip c, Me
                mExtras.Add tsTabs

            Case "ToggleButton"
                Dim tglUI As cls_ShibaToggle
                Set tglUI = New cls_ShibaToggle
                tglUI.Attach c, Me
                mExtras.Add tglUI

            Case "TextBox"
                StyleTextBox c

            Case "ComboBox"
                StyleComboBox c

            Case "ListBox"
                c.SpecialEffect = fmSpecialEffectFlat
                c.BorderStyle = fmBorderStyleSingle
                c.BorderColor = ShibaUI_BorderColor()
                c.BackColor = ShibaUI_CardColor()
                c.ForeColor = ShibaUI_FgColor()
                ShibaUI_ApplyFont c

            Case "CheckBox", "OptionButton"
                c.BackStyle = fmBackStyleTransparent
                If onDarkSurface Then
                    c.ForeColor = CLR_WHITE
                Else
                    c.ForeColor = ShibaUI_FgColor()
                End If
                c.SpecialEffect = fmSpecialEffectFlat
                ShibaUI_ApplyFont c

            Case "SpinButton"
                Dim spnUI As cls_ShibaSpin
                Set spnUI = New cls_ShibaSpin
                spnUI.Attach c, Me
                mExtras.Add spnUI

            Case "ScrollBar"
                Dim scrUI As cls_ShibaScroll
                Set scrUI = New cls_ShibaScroll
                scrUI.Attach c, Me
                mExtras.Add scrUI

            Case "Image"
                c.SpecialEffect = fmSpecialEffectFlat
                c.BorderColor = ShibaUI_BorderColor()
                If c.BackStyle = fmBackStyleOpaque And (origBg = CLR_WHITE Or ShibaUI_IsSystemGray(origBg) Or origBg = CLR_LIGHT_BAR Or origBg = CLR_LIGHT_BG) Then
                    c.BackColor = ShibaUI_CardColor()
                End If
                HookResetControl c

            Case Else
                ' ActiveX 控件（如 Slider / ListView 等）：尽量保持温和浅色协调，不强改未知属性
                If Not ShibaUI_IsDark() Then
                    c.BackColor = ShibaUI_CardColor()
                End If
        End Select
nextCtrl:
    Next c
    On Error GoTo 0
End Sub

Private Sub StyleCommandButton(ByVal btn As MSForms.CommandButton, ByVal origBg As Long)
    On Error Resume Next
    Dim role As Long
    role = ShibaUI_ClassifyButtonRole(btn.Name, btn.Caption, origBg)

    btn.BackStyle = fmBackStyleOpaque
    btn.TakeFocusOnClick = False
    ShibaUI_ApplyFont btn

    Dim handler As cls_ShibaBtn
    Set handler = New cls_ShibaBtn
    handler.AttachCommandButton btn, Me, role
    mBtns.Add handler
    On Error GoTo 0
End Sub

Private Sub StyleLabel(ByVal lbl As MSForms.Label, ByVal origBg As Long, ByVal origFg As Long, ByVal onDarkSurface As Boolean)
    On Error Resume Next
    Dim n As String
    n = LCase$(lbl.Name)

    ' 0. 跳过由本引擎动态生成的三层扁平按钮子层（__sbbg_* / __sbtx_*）
    If Left$(n, 4) = "__sb" Then Exit Sub

    ' 0b. 构建期由 CommandButton / ShibaFlatButton 转换而来的纯扁平按钮 -> 挂载三层精确垂直居中扁平按钮
    If ShibaUI_IsConvertedFlatButton(lbl) Then
        Dim flatRole As Long
        Dim tagRole As String
        tagRole = LCase$(Trim$(Mid$(CStr(lbl.Tag), 12)))
        If tagRole = "primary" Then
            flatRole = SHIBA_ROLE_PRIMARY
        ElseIf tagRole = "danger" Then
            flatRole = SHIBA_ROLE_DANGER
        ElseIf tagRole = "secondary" Then
            flatRole = SHIBA_ROLE_SECONDARY
        Else
            flatRole = ShibaUI_ClassifyButtonRole(lbl.Name, lbl.Caption, origBg)
        End If
        ShibaUI_ApplyFont lbl

        Dim flatHandler As cls_ShibaBtn
        Set flatHandler = New cls_ShibaBtn
        flatHandler.AttachFlatButton lbl, Me, flatRole
        mBtns.Add flatHandler
        Exit Sub
    End If

    ' 1. 自定义滑块拇指（frm_ShapeZoom.lbl_SliderThumb）：换为小柴橙扁平圆角感拇指，不拦截拖拽事件
    If InStr(1, n, "sliderthumb", vbTextCompare) > 0 Then
        lbl.SpecialEffect = fmSpecialEffectFlat
        lbl.BorderStyle = fmBorderStyleNone
        lbl.BackColor = CLR_PRIMARY
        lbl.ForeColor = CLR_WHITE
        Exit Sub
    End If

    ' 2. 主题色预览块 / 字体预览 / 幻灯片比例示意块 / 网页风徽章与 Logo 胶囊：保留自身配色并在深色下自动适配浅色胶囊
    If InStr(1, n, "uithemecolor", vbTextCompare) > 0 _
       Or InStr(1, n, "fonttest", vbTextCompare) > 0 _
       Or Left$(n, 11) = "label_slide" _
       Or Left$(n, 8) = "lblbadge" _
       Or Left$(n, 7) = "lbllogo" _
       Or Left$(n, 7) = "lblpill" _
       Or Left$(n, 7) = "lblchip" _
       Or Left$(n, 9) = "lblswatch" _
       Or Left$(n, 9) = "lblaccent" Then
        ShibaUI_ApplyFont lbl
        lbl.SpecialEffect = fmSpecialEffectFlat
        If ShibaUI_IsDark() Then
            If origBg = CLR_LIGHT_STATUS_BG Then
                lbl.BackColor = ShibaUI_StatusPillBg()
                lbl.ForeColor = ShibaUI_StatusPillFg()
            ElseIf origBg = CLR_SEC_HOVER Or origBg = RGB(255, 247, 237) Then
                lbl.BackColor = ShibaUI_SecHoverColor()
                lbl.ForeColor = ShibaUI_AccentTextColor()
            ElseIf (Left$(n, 8) = "lblbadge" Or Left$(n, 7) = "lblpill" Or Left$(n, 7) = "lblchip") And lbl.BackStyle = fmBackStyleOpaque And Not ShibaUI_IsDarkSurface(origBg) And origBg <> CLR_PRIMARY Then
                lbl.BackColor = ShibaUI_BarColor()
                lbl.ForeColor = ShibaUI_FgColor()
            ElseIf Left$(n, 9) = "lblaccent" And origFg = CLR_LIGHT_FG Then
                lbl.ForeColor = ShibaUI_FgColor()
            End If
        End If
        HookResetControl lbl
        Exit Sub
    End If

    ' 3. 旧版 #0078D7 空文案底色栏 / 分割线 / 卡片底板 → 自适应深浅主题色
    If Len(Trim$(lbl.Caption)) = 0 And lbl.BackStyle = fmBackStyleOpaque Then
        lbl.SpecialEffect = fmSpecialEffectFlat
        If ShibaUI_IsOldWinBlue(origBg) Or origBg = RGB(100, 100, 100) Then
            lbl.BackColor = ShibaUI_BarColor()
            lbl.BorderStyle = fmBorderStyleSingle
            lbl.BorderColor = ShibaUI_BorderColor()
        ElseIf origBg = CLR_WHITE Then
            lbl.BackColor = ShibaUI_CardColor()
        ElseIf origBg = CLR_LIGHT_BORDER Or origBg = CLR_LIGHT_TRACK Then
            lbl.BackColor = ShibaUI_BorderColor()
        ElseIf origBg = CLR_LIGHT_BAR Then
            lbl.BackColor = ShibaUI_BarColor()
        End If
        HookResetControl lbl
        Exit Sub
    End If

    ' 4. 可点击扁平 Label 按钮（cbn_OK / bt_CopyStyle / btn_run / sbn_*Up 等）
    If ShibaUI_IsClickableLabelButton(lbl) Then
        Dim role As Long
        role = ShibaUI_ClassifyButtonRole(lbl.Name, lbl.Caption, origBg)
        lbl.SpecialEffect = fmSpecialEffectFlat
        lbl.BorderStyle = fmBorderStyleSingle
        ShibaUI_ApplyFont lbl

        Dim handler As cls_ShibaBtn
        Set handler = New cls_ShibaBtn
        handler.AttachLabelButton lbl, Me, role
        mBtns.Add handler
        Exit Sub
    End If

    ' 5. 普通文本 Label
    ShibaUI_ApplyFont lbl
    lbl.SpecialEffect = fmSpecialEffectFlat

    If lbl.BackStyle = fmBackStyleOpaque Then
        If ShibaUI_IsSystemGray(origBg) Then
            lbl.BackStyle = fmBackStyleTransparent
        ElseIf origBg = CLR_WHITE Then
            lbl.BackColor = ShibaUI_CardColor()
        End If
    End If

    ' 保留红色警告字、品牌橙、次要灰、强调绿；旧 #0078D7 蓝字改小柴橙；其余自适应深浅表面
    If origFg = vbRed Or origFg = RGB(255, 0, 0) Or origFg = CLR_DANGER_FG Then
        lbl.ForeColor = ShibaUI_DangerFgColor()
    ElseIf ShibaUI_IsOldWinBlue(origFg) Then
        lbl.ForeColor = CLR_PRIMARY
    ElseIf origFg = CLR_PRIMARY Or origFg = CLR_PRIMARY_TEXT Then
        lbl.ForeColor = IIf(ShibaUI_IsDark(), ShibaUI_AccentTextColor(), origFg)
    ElseIf origFg = CLR_LIGHT_MUTED Then
        lbl.ForeColor = ShibaUI_MutedColor()
    ElseIf onDarkSurface Then
        If origFg = CLR_DARK_MUTED Then
            lbl.ForeColor = CLR_DARK_MUTED
        Else
            lbl.ForeColor = CLR_WHITE
        End If
    Else
        lbl.ForeColor = ShibaUI_FgColor()
    End If

    HookResetControl lbl
    On Error GoTo 0
End Sub

' 返回该 Frame 表面是否为深色（供子 Label 正确选择前景色）
Private Function StyleFrame(ByVal fra As MSForms.Frame, ByVal origBg As Long) As Boolean
    On Error Resume Next
    Dim n As String
    n = LCase$(fra.Name)

    fra.SpecialEffect = fmSpecialEffectFlat
    ShibaUI_ApplyFont fra

    ' 滑块轨道 Frame（frm_ShapeZoom.fra_SliderTrack）
    If InStr(1, n, "slidertrack", vbTextCompare) > 0 Then
        fra.BorderStyle = fmBorderStyleNone
        fra.BackColor = ShibaUI_TrackColor()
        StyleFrame = ShibaUI_IsDark()
        Exit Function
    End If

    ' 原本是深黑或深色表面的无标题导航/侧边栏 Frame → 保持高级深色面板并让子文字自动反白
    If (origBg = RGB(0, 0, 0) Or ShibaUI_IsDarkSurface(origBg)) And Len(Trim$(fra.Caption)) = 0 Then
        fra.BorderStyle = fmBorderStyleNone
        If origBg = RGB(0, 0, 0) Then
            fra.BackColor = CLR_LIGHT_DARKBAR
        Else
            fra.BackColor = origBg
        End If
        fra.ForeColor = CLR_WHITE
        HookResetControl fra
        StyleFrame = True
        Exit Function
    End If

    ' 原本是 #0078D7 蓝底工具栏 Frame（如 frm_SuperStyle.Frame3）→ 柔和卡片工具栏
    If ShibaUI_IsOldWinBlue(origBg) Then
        fra.BackColor = ShibaUI_BarColor()
        fra.BorderStyle = fmBorderStyleSingle
        fra.BorderColor = ShibaUI_BorderColor()
        fra.ForeColor = ShibaUI_FgColor()
        HookResetControl fra
        StyleFrame = ShibaUI_IsDark()
        Exit Function
    End If

    Dim origBorder As Long
    origBorder = fra.BorderStyle

    If Len(Trim$(fra.Caption)) = 0 Then
        ' 无标题容器 Frame：若原本是带 1px 细框的纯白网页风卡片，保留柔和细边框
        If origBg = CLR_WHITE Then
            fra.BackColor = ShibaUI_CardColor()
            If origBorder = fmBorderStyleSingle Then
                fra.BorderStyle = fmBorderStyleSingle
                fra.BorderColor = ShibaUI_BorderColor()
            Else
                fra.BorderStyle = fmBorderStyleNone
            End If
        ElseIf origBg = CLR_LIGHT_BAR Then
            fra.BackColor = ShibaUI_BarColor()
            If origBorder = fmBorderStyleSingle Then
                fra.BorderStyle = fmBorderStyleSingle
                fra.BorderColor = ShibaUI_BorderColor()
            Else
                fra.BorderStyle = fmBorderStyleNone
            End If
        Else
            fra.BorderStyle = fmBorderStyleNone
            fra.BackColor = ShibaUI_BgColor()
        End If
    Else
        ' 带标题分组 Frame：1px 扁平细框 + 次要标题色
        fra.BorderStyle = fmBorderStyleSingle
        fra.BorderColor = ShibaUI_BorderColor()
        fra.BackColor = ShibaUI_CardColor()
        fra.ForeColor = ShibaUI_MutedColor()
    End If

    HookResetControl fra
    StyleFrame = ShibaUI_IsDark()
    On Error GoTo 0
End Function

Private Sub StyleTextBox(ByVal txt As MSForms.TextBox)
    On Error Resume Next
    txt.SpecialEffect = fmSpecialEffectFlat
    txt.BorderStyle = fmBorderStyleSingle
    txt.BackColor = ShibaUI_CardColor()
    txt.ForeColor = ShibaUI_FgColor()
    txt.BorderColor = ShibaUI_InputBorderColor()
    ShibaUI_ApplyFont txt

    Dim inp As cls_ShibaInput
    Set inp = New cls_ShibaInput
    inp.AttachTextBox txt, Me
    mInputs.Add inp
    On Error GoTo 0
End Sub

Private Sub StyleComboBox(ByVal cbo As MSForms.ComboBox)
    On Error Resume Next
    cbo.SpecialEffect = fmSpecialEffectFlat
    cbo.BorderStyle = fmBorderStyleSingle
    cbo.BackColor = ShibaUI_CardColor()
    cbo.ForeColor = ShibaUI_FgColor()
    cbo.BorderColor = ShibaUI_InputBorderColor()
    ShibaUI_ApplyFont cbo

    Dim inp As cls_ShibaInput
    Set inp = New cls_ShibaInput
    inp.AttachComboBox cbo, Me
    mInputs.Add inp
    On Error GoTo 0
End Sub

Private Sub HookResetControl(ByVal ctrl As Object)
    On Error Resume Next
    Dim rst As cls_ShibaReset
    Set rst = New cls_ShibaReset
    If rst.AttachControl(ctrl, Me) Then
        mResets.Add rst
    End If
    On Error GoTo 0
End Sub
