VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaToggle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 现代扁平切换按钮（替代原生 3D 凸起/凹陷 ToggleButton，兼容 Win & Mac）
' 隐藏原生 3D ToggleButton，自绘三层垂直居中扁平开关按钮；
' 点击驱动 mToggle.Value = Not mToggle.Value，自动触发原有 _Click/_Change 并同步文案。
' =============================================================================

Private WithEvents mToggle As MSForms.ToggleButton
Private WithEvents mHit As MSForms.Label
Private mBg As MSForms.Label
Private mTxt As MSForms.Label
Private mHost As cls_ShibaFormHost
Private mHovered As Boolean
Private mSurface As Long
Private mWasOn As Boolean

Public Sub Attach(ByVal tgl As MSForms.ToggleButton, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mToggle = tgl
    Set mHost = host

    Dim ctrls As Object
    Set ctrls = tgl.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    Dim l As Single, t As Single, w As Single, h As Single
    l = tgl.Left: t = tgl.Top: w = tgl.Width: h = tgl.Height
    Dim vis As Boolean, ena As Boolean, k As String
    vis = tgl.Visible: ena = tgl.Enabled: k = tgl.Name

    ' 1. 扁平底板
    Set mBg = ctrls.Add("Forms.Label.1", "__sbtgl_bg_" & k, True)
    With mBg
        .Caption = ""
        .Left = l: .Top = t: .Width = w: .Height = h
        .Visible = vis
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
    End With

    ' 2. 垂直居中文字层
    Set mTxt = ctrls.Add("Forms.Label.1", "__sbtgl_tx_" & k, True)
    Dim txtH As Single: txtH = 14!
    If txtH > h Then txtH = h
    With mTxt
        .Caption = tgl.Caption
        .Left = l + 4: .Top = t + (h - txtH) / 2!: .Width = IIf(w > 8, w - 8, w): .Height = txtH
        .Visible = vis
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .Font.Name = ShibaUI_FontName()
        .Font.Size = tgl.Font.Size
    End With

    ' 3. 顶层透明交互热区
    Set mHit = ctrls.Add("Forms.Label.1", "__sbtgl_ht_" & k, True)
    With mHit
        .Caption = ""
        .Left = l: .Top = t: .Width = w: .Height = h
        .Visible = vis: .Enabled = ena
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        If Len(tgl.ControlTipText) > 0 Then .ControlTipText = tgl.ControlTipText
    End With

    ' 原生控件移到可视区外而不是隐藏：业务代码之后改 Visible / Enabled 时，
    ' ShibaUI_SyncSkins 才能据此同步自绘皮肤，原生 3D 控件也不会冒出来
    tgl.TabStop = False
    tgl.Left = -2000
    SyncVisual
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Public Sub Repaint()
    On Error Resume Next
    mSurface = mHost.SurfaceBehind(mBg)
    mWasOn = mToggle.Enabled
    SyncVisual
    On Error GoTo 0
End Sub

Public Sub Sync()
    On Error Resume Next
    If mBg.Visible <> mToggle.Visible Then
        mBg.Visible = mToggle.Visible: mTxt.Visible = mToggle.Visible: mHit.Visible = mToggle.Visible
    End If
    If mToggle.Enabled <> mWasOn Then
        mWasOn = mToggle.Enabled
        mHit.Enabled = mWasOn
        SyncVisual
    End If
    On Error GoTo 0
End Sub

Public Sub ApplyNormal()
    mHovered = False
    SyncVisual
End Sub

Private Sub SyncVisual()
    On Error Resume Next
    If mToggle Is Nothing Or mBg Is Nothing Or mTxt Is Nothing Then Exit Sub
    If Not mHost Is Nothing Then If Not mHost.Ready Then Exit Sub
    Dim isOn As Boolean, bg As Long, bdr As Long, fg As Long
    isOn = IsPressed()
    mTxt.Caption = mToggle.Caption
    bg = ShibaUI_CardColor(): bdr = ShibaUI_BorderColor(): fg = ShibaUI_FgColor()
    If Not mToggle.Enabled Then
        bg = ShibaDraw_Mix(mSurface, fg, IIf(isOn, 0.14!, 0.07!)): bdr = -1: fg = ShibaDraw_Mix(mSurface, fg, 0.4!)
    ElseIf isOn Then
        bg = IIf(mHovered, ShibaUI_SecDownColor(), ShibaUI_SecHoverColor())
        bdr = CLR_PRIMARY
        fg = ShibaUI_AccentTextColor()
    ElseIf mHovered Then
        bg = ShibaUI_SecHoverColor()
        bdr = CLR_PRIMARY
    End If
    ShibaDraw_Plate mBg, bg, bdr, mSurface
    mTxt.ForeColor = fg
    mTxt.Font.Bold = isOn
    On Error GoTo 0
End Sub

Private Sub mHit_Click()
    On Error Resume Next
    If mToggle Is Nothing Then Exit Sub
    If Not mToggle.Enabled Then Exit Sub
    mToggle.Value = Not IsPressed()
    SyncVisual
    On Error GoTo 0
End Sub

' 快速连点的第二下只有 DblClick
Private Sub mHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mHit_Click
End Sub

' 没有设过初值时 Value 是 Null，按未按下处理
Private Function IsPressed() As Boolean
    If IsNull(mToggle.Value) Then Exit Function
    IsPressed = CBool(mToggle.Value)
End Function

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mHovered Then
        mHovered = True
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        SyncVisual
    End If
End Sub

Private Sub mHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And Not mBg Is Nothing Then
        ShibaDraw_Plate mBg, ShibaUI_SecDownColor(), CLR_PRIMARY, mSurface
    End If
End Sub

Private Sub mToggle_Change()
    SyncVisual
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mHit = Nothing
    Set mTxt = Nothing
    Set mBg = Nothing
    Set mToggle = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
