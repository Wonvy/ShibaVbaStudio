VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaBtn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 极简扁平按钮渲染与悬停/按下交互处理器（兼容 Windows & macOS）
' 1. 对构建期转换的纯扁平按钮（原 CommandButton）：在同父容器内生成无斜角扁平底板 +
'    精确垂直居中文字层 + 顶层全区域透明点击层，彻底消除 Windows 3D 边框与 macOS 立体按钮
' 2. 对既有可点击扁平 Label 按钮：直接应用极细 1px 扁平边框与悬停/按下反馈
' 3. 完全不干扰原窗体任何 _Click / _DblClick 事件
' =============================================================================

Private WithEvents mCmd As MSForms.CommandButton
Private WithEvents mLbl As MSForms.Label
Private mBg As MSForms.Label
Private mTxt As MSForms.Label
Private mHost As cls_ShibaFormHost
Private mBtnName As String
Private mCaption As String
Private mMode As Long            ' 0=CommandButton, 1=单层扁平Label, 2=三层垂直居中扁平按钮
Private mRole As Long
Private mIsHovered As Boolean
Private mSurface As Long           ' 按钮四角露出的底色
Private mWasOn As Boolean
Private mFontSize As Single

Private mNormalBg As Long
Private mNormalFg As Long
Private mNormalBorder As Long
Private mNormalBorderStyle As Long

Private mHoverBg As Long
Private mHoverFg As Long
Private mHoverBorder As Long
Private mHoverBorderStyle As Long

Private mDownBg As Long
Private mDownFg As Long
Private mDownBorder As Long
Private mDownBorderStyle As Long

Public Property Get ButtonName() As String
    ButtonName = mBtnName
End Property

Public Property Get CaptionText() As String
    If mMode = 2 Then
        CaptionText = mCaption
    ElseIf Not mLbl Is Nothing Then
        CaptionText = mLbl.Caption
    ElseIf Not mCmd Is Nothing Then
        CaptionText = mCmd.Caption
    End If
End Property

Public Sub SetCaptionText(ByVal newCap As String)
    On Error Resume Next
    mCaption = newCap
    If mMode = 2 And Not mTxt Is Nothing Then
        mTxt.Caption = newCap
        LayoutCenteredText
    ElseIf Not mLbl Is Nothing Then
        mLbl.Caption = newCap
    ElseIf Not mCmd Is Nothing Then
        mCmd.Caption = newCap
    End If
    On Error GoTo 0
End Sub

Public Sub AttachCommandButton(ByVal btn As MSForms.CommandButton, ByVal host As cls_ShibaFormHost, ByVal role As Long)
    On Error GoTo fallbackCmd
    Set mCmd = btn
    Set mHost = host
    mBtnName = btn.Name
    mCaption = btn.Caption
    mRole = role
    InitColors role

    Dim parentCtrls As Object
    Set parentCtrls = btn.Parent.Controls
    If parentCtrls Is Nothing Then GoTo fallbackCmd

    Dim bgName As String, txName As String, htName As String
    bgName = "__sbbg_" & btn.Name
    txName = "__sbtx_" & btn.Name
    htName = "__sbht_" & btn.Name

    Set mBg = parentCtrls.Add("Forms.Label.1", bgName, True)
    With mBg
        .Caption = ""
        .Left = btn.Left: .Top = btn.Top: .Width = btn.Width: .Height = btn.Height
        .Visible = btn.Visible ' 始终 Enabled：禁用的 Label 会把图片画成灰影
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = mNormalBorderStyle
        .BorderColor = mNormalBorder
        .BackColor = mNormalBg
    End With

    Set mTxt = parentCtrls.Add("Forms.Label.1", txName, True)
    With mTxt
        .Caption = mCaption
        .Visible = btn.Visible ' 始终 Enabled：禁用的 Label 会画成浮雕重影，改用浅色字表示
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .WordWrap = True
        .Font.Name = btn.Font.Name
        .Font.Size = btn.Font.Size
        .Font.Bold = btn.Font.Bold
        .ForeColor = IIf(btn.Enabled, mNormalFg, ShibaUI_MutedColor())
    End With

    Set mLbl = parentCtrls.Add("Forms.Label.1", htName, True)
    With mLbl
        .Caption = ""
        .Left = btn.Left: .Top = btn.Top: .Width = btn.Width: .Height = btn.Height
        .Visible = btn.Visible: .Enabled = btn.Enabled
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        If Len(btn.ControlTipText) > 0 Then .ControlTipText = btn.ControlTipText
    End With

    mMode = 3
    LayoutCenteredText
    mBg.ZOrder 0
    mTxt.ZOrder 0
    mLbl.ZOrder 0

    ' 隐藏原生 3D CommandButton（点击扁平热区时通过 mCmd.Value = True 触发原 _Click 事件）
    ' 原生控件移到可视区外而不是隐藏：业务代码之后改 Visible / Enabled 时，
    ' ShibaUI_SyncSkins 才能据此同步自绘皮肤，原生 3D 控件也不会冒出来
    btn.TabStop = False
    btn.Left = -2000
    ApplyNormal
    Exit Sub

fallbackCmd:
    Set mBg = Nothing
    Set mTxt = Nothing
    Set mLbl = Nothing
    mMode = 0
    ApplyNormal
End Sub

Public Sub AttachLabelButton(ByVal lbl As MSForms.Label, ByVal host As cls_ShibaFormHost, ByVal role As Long)
    Set mLbl = lbl
    Set mHost = host
    mBtnName = lbl.Name
    mCaption = lbl.Caption
    mMode = 1
    mRole = role
    InitColors role
    ApplyNormal
End Sub

' 三层纯扁平垂直居中按钮（专供由 CommandButton 转换而来的 __SHIBABTN| 按钮使用）
Public Sub AttachFlatButton(ByVal lbl As MSForms.Label, ByVal host As cls_ShibaFormHost, ByVal role As Long)
    On Error GoTo fallbackSingle
    Set mLbl = lbl
    Set mHost = host
    mBtnName = lbl.Name
    mCaption = lbl.Caption
    mRole = role
    InitColors role

    Dim parentCtrls As Object
    Set parentCtrls = lbl.Parent.Controls
    If parentCtrls Is Nothing Then GoTo fallbackSingle

    Dim bgName As String, txName As String
    bgName = "__sbbg_" & lbl.Name
    txName = "__sbtx_" & lbl.Name

    ' 1. 底板层：纯平 0px / 1px 细边框卡片面（无任何 3D 凸起阴影）
    Set mBg = parentCtrls.Add("Forms.Label.1", bgName, True)
    With mBg
        .Caption = ""
        .Left = lbl.Left
        .Top = lbl.Top
        .Width = lbl.Width
        .Height = lbl.Height
        .Visible = lbl.Visible ' 始终 Enabled：禁用的 Label 会把图片画成灰影
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = mNormalBorderStyle
        .BorderColor = mNormalBorder
        .BackColor = mNormalBg
    End With

    ' 2. 居中文字层：透明背景、水平 + 垂直精确居中
    Set mTxt = parentCtrls.Add("Forms.Label.1", txName, True)
    With mTxt
        .Caption = mCaption
        .Visible = lbl.Visible ' 始终 Enabled：禁用的 Label 会画成浮雕重影，改用浅色字表示
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .WordWrap = True
        .Font.Name = lbl.Font.Name
        .Font.Size = lbl.Font.Size
        .Font.Bold = lbl.Font.Bold
        .ForeColor = IIf(lbl.Enabled, mNormalFg, ShibaUI_MutedColor())
    End With

    ' 3. 顶层透明交互热区（保留原控件名与全尺寸点击/双击/悬停/ControlTipText）
    With lbl
        .Caption = ""
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
    End With

    mMode = 2
    LayoutCenteredText

    ' 保证层叠顺序：底板 -> 文字 -> 顶层热区，均位于背景横条之上
    mBg.ZOrder 0
    mTxt.ZOrder 0
    lbl.ZOrder 0

    ApplyNormal
    Exit Sub

fallbackSingle:
    Set mBg = Nothing
    Set mTxt = Nothing
    mMode = 1
    On Error Resume Next
    lbl.Caption = mCaption
    lbl.BackStyle = fmBackStyleOpaque
    lbl.SpecialEffect = fmSpecialEffectFlat
    lbl.BorderStyle = mNormalBorderStyle
    lbl.TextAlign = fmTextAlignCenter
    ApplyNormal
    On Error GoTo 0
End Sub

' 英文单词不能拆行：最长的单词放不下，或折行后超出按钮高度时，缩小字号
Private Sub FitWords(ByVal w As Single)
    On Error Resume Next
    Dim a() As String, i As Long, m As Single, cap As String, big As Single, ok As Boolean
    cap = mTxt.Caption
    If Len(cap) < 2 Then Exit Sub
    If mFontSize = 0 Then mFontSize = mTxt.Font.Size
    If mTxt.Font.Size <> mFontSize Then mTxt.Font.Size = mFontSize
    a = Split(Replace(Replace(cap, vbCr, " "), vbLf, " "), " ")
    Do
        mTxt.WordWrap = False
        big = 0
        For i = 0 To UBound(a)
            If AscW(a(i) & ChrW(&H4E00)) > 0 And AscW(a(i) & ChrW(&H4E00)) < 256 Then
                mTxt.Caption = a(i): mTxt.AutoSize = True
                m = mTxt.Width: mTxt.AutoSize = False
                If m > big Then big = m
            End If
        Next i
        mTxt.Caption = cap
        ok = (big <= w)
        If ok Then
            mTxt.WordWrap = True: mTxt.Width = w: mTxt.AutoSize = True
            ok = (mTxt.Height <= mLbl.Height + 1.5!)
            mTxt.AutoSize = False
        End If
        If ok Or mTxt.Font.Size <= 6.5 Then Exit Do
        mTxt.Font.Size = mTxt.Font.Size - 0.5!
    Loop
    On Error GoTo 0
End Sub

Private Sub LayoutCenteredText()
    On Error Resume Next
    If mLbl Is Nothing Or mTxt Is Nothing Then Exit Sub

    Dim innerW As Single, measH As Single, maxH As Single
    If mLbl.Width <= 24 Then
        innerW = mLbl.Width - 2
    Else
        innerW = mLbl.Width - 4
    End If
    If innerW < 4 Then innerW = mLbl.Width

    FitWords innerW
    mTxt.WordWrap = True
    mTxt.AutoSize = False
    mTxt.Width = innerW
    mTxt.AutoSize = True
    measH = mTxt.Height
    mTxt.AutoSize = False
    mTxt.Width = innerW

    If measH <= 0 Then
        measH = mTxt.Font.Size * 1.45
    End If
    maxH = mLbl.Height - 2
    If maxH < 6 Then maxH = mLbl.Height
    If measH > maxH Then measH = maxH

    mTxt.Height = measH + 1
    If mTxt.Height > mLbl.Height Then mTxt.Height = mLbl.Height
    mTxt.Left = mLbl.Left + (mLbl.Width - innerW) / 2!

    Dim topPos As Single
    topPos = mLbl.Top + (mLbl.Height - mTxt.Height) / 2!
    If topPos < mLbl.Top Then topPos = mLbl.Top
    mTxt.Top = topPos
    On Error GoTo 0
End Sub

Private Sub InitColors(ByVal role As Long)
    Select Case role
        Case SHIBA_ROLE_PRIMARY
            ' 主按钮：纯平实心小柴橙，无多余深色边框
            mNormalBg = CLR_PRIMARY
            mNormalFg = CLR_WHITE
            mNormalBorder = CLR_PRIMARY
            mNormalBorderStyle = fmBorderStyleNone
            mHoverBg = CLR_PRIMARY_HOVER
            mHoverFg = CLR_WHITE
            mHoverBorder = CLR_PRIMARY_HOVER
            mHoverBorderStyle = fmBorderStyleNone
            mDownBg = CLR_PRIMARY_DOWN
            mDownFg = CLR_WHITE
            mDownBorder = CLR_PRIMARY_DOWN
            mDownBorderStyle = fmBorderStyleNone

        Case SHIBA_ROLE_DANGER
            mNormalBg = ShibaUI_CardColor()
            mNormalFg = ShibaUI_DangerFgColor()
            mNormalBorder = ShibaUI_DangerBorderColor()
            mNormalBorderStyle = fmBorderStyleSingle
            mHoverBg = CLR_DANGER_HOVER
            mHoverFg = CLR_WHITE
            mHoverBorder = CLR_DANGER_HOVER
            mHoverBorderStyle = fmBorderStyleNone
            mDownBg = CLR_DANGER_DOWN
            mDownFg = CLR_WHITE
            mDownBorder = CLR_DANGER_DOWN
            mDownBorderStyle = fmBorderStyleNone

        Case Else ' SHIBA_ROLE_SECONDARY
            mNormalBg = ShibaUI_CardColor()
            mNormalFg = ShibaUI_FgColor()
            mNormalBorder = ShibaUI_BorderColor()
            mNormalBorderStyle = fmBorderStyleSingle
            mHoverBg = ShibaUI_SecHoverColor()
            mHoverFg = ShibaUI_AccentTextColor()
            mHoverBorder = CLR_PRIMARY
            mHoverBorderStyle = fmBorderStyleSingle
            mDownBg = ShibaUI_SecDownColor()
            mDownFg = mHoverFg
            mDownBorder = CLR_PRIMARY_HOVER
            mDownBorderStyle = fmBorderStyleSingle
    End Select
End Sub

Private Function IsOn() As Boolean
    On Error Resume Next
    If mMode = 3 Or mMode = 0 Then IsOn = mCmd.Enabled Else IsOn = mLbl.Enabled
End Function

' 窗体布局完成后调用：取得四周底色并正式上色
Public Sub Repaint()
    On Error Resume Next
    If mBg Is Nothing Then mSurface = mHost.SurfaceBehind(mLbl) Else mSurface = mHost.SurfaceBehind(mBg)
    mWasOn = IsOn()
    ApplyNormal
    On Error GoTo 0
End Sub

' 原控件的显示、可用状态或位置被代码改过时跟上
Public Sub Sync()
    On Error Resume Next
    Dim src As Object, dx As Single, dy As Single
    If mMode = 3 Then Set src = mCmd Else Set src = mLbl
    If mMode = 2 Or mMode = 3 Then
        If mBg.Visible <> src.Visible Then
            mBg.Visible = src.Visible: mTxt.Visible = src.Visible
            If mMode = 3 Then mLbl.Visible = src.Visible
        End If
        If mMode = 3 Then
            If mLbl.Enabled <> src.Enabled Then mLbl.Enabled = src.Enabled
        Else
            dx = src.Left - mBg.Left: dy = src.Top - mBg.Top
            If Abs(dx) > 0.5 Or Abs(dy) > 0.5 Then
                mBg.Left = src.Left: mBg.Top = src.Top
                mTxt.Left = mTxt.Left + dx: mTxt.Top = mTxt.Top + dy
            End If
        End If
    End If
    If IsOn() <> mWasOn Then
        mWasOn = IsOn()
        ApplyNormal
    End If
    On Error GoTo 0
End Sub

Public Sub ApplyNormal()
    On Error Resume Next
    mIsHovered = False
    ApplyState mNormalBg, mNormalFg, mNormalBorder, mNormalBorderStyle
    On Error GoTo 0
End Sub

Private Sub ApplyHover()
    On Error Resume Next
    If mIsHovered Or Not IsOn() Then Exit Sub
    mIsHovered = True
    If Not mHost Is Nothing Then mHost.SetActiveHover Me
    ApplyState mHoverBg, mHoverFg, mHoverBorder, mHoverBorderStyle
    On Error GoTo 0
End Sub

Private Sub ApplyDown()
    On Error Resume Next
    ApplyState mDownBg, mDownFg, mDownBorder, mDownBorderStyle
    On Error GoTo 0
End Sub

Private Sub ApplyState(ByVal bg As Long, ByVal fg As Long, ByVal bdr As Long, ByVal bdrStyle As Long)
    On Error Resume Next
    If Not mHost Is Nothing Then If Not mHost.Ready Then Exit Sub
    If bdrStyle <> fmBorderStyleSingle Then bdr = -1
    If Not IsOn() Then
        bg = ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.07!)
        fg = ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.4!)
        bdr = -1
    End If
    Select Case mMode
        Case 2, 3
            If Not mBg Is Nothing Then ShibaDraw_Plate mBg, bg, bdr, mSurface, IIf(mBg.Height < 15, 3!, 4!)
            If Not mTxt Is Nothing Then mTxt.ForeColor = fg
        Case 1
            If Not mLbl Is Nothing Then
                ShibaDraw_Plate mLbl, bg, bdr, mSurface, 4!
                mLbl.ForeColor = fg
            End If
        Case 0
            If Not mCmd Is Nothing Then
                mCmd.BackColor = bg
                mCmd.ForeColor = fg
            End If
    End Select
    On Error GoTo 0
End Sub

' ---- CommandButton 兼容事件 ----
Private Sub mCmd_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mCmd_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ApplyDown
End Sub

Private Sub mCmd_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mIsHovered = False
    ApplyHover
End Sub

' ---- 扁平 Label 按钮事件 ----
Private Sub mLbl_Click()
    On Error Resume Next
    If mMode = 3 And Not mCmd Is Nothing Then
        If mCmd.Enabled Then
            mCmd.Value = True
        End If
    End If
    On Error GoTo 0
End Sub

' 快速连点的第二下只有 DblClick 没有 Click，补上，否则连点会丢一半
Private Sub mLbl_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If mMode = 3 Then
        mLbl_Click
    Else
        ApplyDown
        ShibaUI_FireEvent mLbl, "Click"
    End If
End Sub

Private Sub mLbl_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mLbl_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ApplyDown
End Sub

Private Sub mLbl_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mIsHovered = False
    ApplyHover
End Sub
