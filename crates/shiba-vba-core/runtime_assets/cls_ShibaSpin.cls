VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaSpin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 极简扁平微调按钮（替代原生 3D 黑边 SpinButton，兼容 Win & Mac）
' 隐藏原生 3D SpinButton，在原位自绘 1px 细边框扁平上下/左右步进按钮；
' 点击直接驱动原 mSpin.Value，100% 兼容原有 _Change 事件与 Min/Max/SmallChange 属性。
' =============================================================================

Private WithEvents mSpin As MSForms.SpinButton
Private WithEvents mUpHit As MSForms.Label
Private WithEvents mDnHit As MSForms.Label
Private mBg As MSForms.Label
Private mDiv As MSForms.Label
Private mUpBg As MSForms.Label
Private mDnBg As MSForms.Label
Private mHost As cls_ShibaFormHost
Private mIsHorizontal As Boolean
Private mHoverPart As Long ' 0=none, 1=up/right, 2=down/left

Public Sub Attach(ByVal spn As MSForms.SpinButton, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mSpin = spn
    Set mHost = host

    Dim ctrls As Object
    Set ctrls = spn.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    Dim l As Single, t As Single, w As Single, h As Single
    l = spn.Left
    t = spn.Top
    w = spn.Width
    h = spn.Height
    If w < 14 Then w = 14
    If h < 14 Then h = 14

    If spn.Orientation = fmOrientationHorizontal Then
        mIsHorizontal = True
    ElseIf spn.Orientation = fmOrientationVertical Then
        mIsHorizontal = False
    Else
        mIsHorizontal = (w > h)
    End If

    Dim vis As Boolean, ena As Boolean, baseKey As String
    vis = spn.Visible
    ena = spn.Enabled
    baseKey = spn.Name

    ' 1. 扁平 1px 外框底板
    Set mBg = ctrls.Add("Forms.Label.1", "__sbspn_bg_" & baseKey, True)
    With mBg
        .Caption = ""
        .Left = l
        .Top = t
        .Width = w
        .Height = h
        .Visible = vis
        .Enabled = ena
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = ShibaUI_InputBorderColor()
        .BackColor = ShibaUI_CardColor()
    End With

    Dim halfW As Single, halfH As Single
    Dim upL As Single, upT As Single, upW As Single, upH As Single
    Dim dnL As Single, dnT As Single, dnW As Single, dnH As Single
    Dim divL As Single, divT As Single, divW As Single, divH As Single
    Dim upGlyph As String, dnGlyph As String

    If mIsHorizontal Then
        halfW = (w - 3) / 2!
        If halfW < 5 Then halfW = 5
        ' 左侧减小，右侧增大
        dnL = l + 1: dnT = t + 1: dnW = halfW: dnH = h - 2
        divL = l + 1 + halfW: divT = t + 2: divW = 0.75!: divH = h - 4
        upL = divL + 0.75!: upT = t + 1: upW = w - (upL - l) - 1: upH = h - 2
        dnGlyph = ChrW(&H25C2) ' ◂
        upGlyph = ChrW(&H25B8) ' ▸
    Else
        halfH = (h - 3) / 2!
        If halfH < 5 Then halfH = 5
        ' 上方增大，下方减小
        upL = l + 1: upT = t + 1: upW = w - 2: upH = halfH
        divL = l + 2: divT = t + 1 + halfH: divW = w - 4: divH = 0.75!
        dnL = l + 1: dnT = divT + 0.75!: dnW = w - 2: dnH = h - (dnT - t) - 1
        upGlyph = ChrW(&H25B4) ' ▴
        dnGlyph = ChrW(&H25BE) ' ▾
    End If

    ' 2. 按钮底色面
    Set mUpBg = ctrls.Add("Forms.Label.1", "__sbspn_ub_" & baseKey, True)
    SetupSubBox mUpBg, upL, upT, upW, upH, vis, ena, ""

    Set mDnBg = ctrls.Add("Forms.Label.1", "__sbspn_db_" & baseKey, True)
    SetupSubBox mDnBg, dnL, dnT, dnW, dnH, vis, ena, ""

    ' 3. 1px 柔和中分割线
    Set mDiv = ctrls.Add("Forms.Label.1", "__sbspn_dv_" & baseKey, True)
    With mDiv
        .Caption = ""
        .Left = divL
        .Top = divT
        .Width = divW
        .Height = divH
        .Visible = vis
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_BorderColor()
    End With

    ' 4. 顶层透明交互热区（含极简箭头字符）
    Dim glyphPt As Single
    glyphPt = 7.5!
    If Not mIsHorizontal And upH < 11 Then glyphPt = 6.5!

    Set mUpHit = ctrls.Add("Forms.Label.1", "__sbspn_up_" & baseKey, True)
    SetupHitBox mUpHit, upL, upT, upW, upH, vis, ena, upGlyph, glyphPt, spn.ControlTipText

    Set mDnHit = ctrls.Add("Forms.Label.1", "__sbspn_dn_" & baseKey, True)
    SetupHitBox mDnHit, dnL, dnT, dnW, dnH, vis, ena, dnGlyph, glyphPt, spn.ControlTipText

    ' 隐藏丑陋的 3D 原生 SpinButton（对象仍存活以承载属性与事件）
    spn.Visible = False
    ApplyNormal
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Private Sub SetupSubBox(ByVal lbl As MSForms.Label, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean, ByVal ena As Boolean, ByVal cap As String)
    With lbl
        .Caption = cap
        .Left = l: .Top = t: .Width = IIf(w > 1, w, 1): .Height = IIf(h > 1, h, 1)
        .Visible = vis
        .Enabled = ena
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_CardColor()
    End With
End Sub

Private Sub SetupHitBox(ByVal lbl As MSForms.Label, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean, ByVal ena As Boolean, ByVal glyph As String, ByVal fontPt As Single, ByVal tip As String)
    With lbl
        .Caption = glyph
        .Left = l: .Top = t: .Width = IIf(w > 1, w, 1): .Height = IIf(h > 1, h, 1)
        .Visible = vis
        .Enabled = ena
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .Font.Name = ShibaUI_FontName()
        .Font.Size = fontPt
        .ForeColor = ShibaUI_MutedColor()
        If Len(tip) > 0 Then .ControlTipText = tip
    End With
End Sub

Public Sub ApplyNormal()
    On Error Resume Next
    mHoverPart = 0
    If Not mBg Is Nothing Then mBg.BorderColor = ShibaUI_InputBorderColor()
    If Not mUpBg Is Nothing Then mUpBg.BackColor = ShibaUI_CardColor()
    If Not mDnBg Is Nothing Then mDnBg.BackColor = ShibaUI_CardColor()
    If Not mUpHit Is Nothing Then mUpHit.ForeColor = ShibaUI_MutedColor()
    If Not mDnHit Is Nothing Then mDnHit.ForeColor = ShibaUI_MutedColor()
    On Error GoTo 0
End Sub

Private Sub StepValue(ByVal deltaSign As Long)
    On Error Resume Next
    If mSpin Is Nothing Then Exit Sub
    If Not mSpin.Enabled Then Exit Sub
    Dim stepSz As Long
    stepSz = mSpin.SmallChange
    If stepSz = 0 Then stepSz = 1

    Dim minV As Long, maxV As Long, curV As Long, nextV As Long
    minV = mSpin.Min
    maxV = mSpin.Max
    curV = mSpin.Value

    If maxV >= minV Then
        nextV = curV + deltaSign * stepSz
        If nextV > maxV Then nextV = maxV
        If nextV < minV Then nextV = minV
    Else
        ' 处理 Min > Max 反向微调器
        nextV = curV - deltaSign * stepSz
        If nextV < maxV Then nextV = maxV
        If nextV > minV Then nextV = minV
    End If

    If nextV <> curV Then
        mSpin.Value = nextV
    End If
    On Error GoTo 0
End Sub

Private Sub mUpHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Not mSpin.Enabled Then Exit Sub
    If mHoverPart <> 1 Then
        mHoverPart = 1
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        mBg.BorderColor = CLR_PRIMARY
        mUpBg.BackColor = ShibaUI_SecHoverColor()
        mUpHit.ForeColor = CLR_PRIMARY
        mDnBg.BackColor = ShibaUI_CardColor()
        mDnHit.ForeColor = ShibaUI_MutedColor()
    End If
    On Error GoTo 0
End Sub

Private Sub mDnHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Not mSpin.Enabled Then Exit Sub
    If mHoverPart <> 2 Then
        mHoverPart = 2
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        mBg.BorderColor = CLR_PRIMARY
        mDnBg.BackColor = ShibaUI_SecHoverColor()
        mDnHit.ForeColor = CLR_PRIMARY
        mUpBg.BackColor = ShibaUI_CardColor()
        mUpHit.ForeColor = ShibaUI_MutedColor()
    End If
    On Error GoTo 0
End Sub

Private Sub mUpHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Button <> 1 Or Not mSpin.Enabled Then Exit Sub
    mUpBg.BackColor = ShibaUI_SecDownColor()
    StepValue 1
    On Error GoTo 0
End Sub

Private Sub mUpHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If mHoverPart = 1 Then mUpBg.BackColor = ShibaUI_SecHoverColor() Else ApplyNormal
    On Error GoTo 0
End Sub

Private Sub mDnHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Button <> 1 Or Not mSpin.Enabled Then Exit Sub
    mDnBg.BackColor = ShibaUI_SecDownColor()
    StepValue -1
    On Error GoTo 0
End Sub

Private Sub mDnHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If mHoverPart = 2 Then mDnBg.BackColor = ShibaUI_SecHoverColor() Else ApplyNormal
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mUpHit = Nothing
    Set mDnHit = Nothing
    Set mUpBg = Nothing
    Set mDnBg = Nothing
    Set mDiv = Nothing
    Set mBg = Nothing
    Set mSpin = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
