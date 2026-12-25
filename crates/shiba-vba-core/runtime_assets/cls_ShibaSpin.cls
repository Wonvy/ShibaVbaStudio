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
Private mHost As cls_ShibaFormHost
Private mIsHorizontal As Boolean
Private mHoverPart As Long ' 0=none, 1=up/right, 2=down/left
Private mDownPart As Long
Private mHolding As Boolean
Private mSurface As Long
Private mJoined As Boolean ' 已并进左边输入框的底框，自己不画外框
Private mWasOn As Boolean

Public Sub Attach(ByVal spn As MSForms.SpinButton, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mSpin = spn
    Set mHost = host

    Dim ctrls As Object
    Set ctrls = spn.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    Dim l As Single, t As Single, w As Single, h As Single, vis As Boolean, k As String
    l = spn.Left: t = spn.Top: w = spn.Width: h = spn.Height
    If w < 14 Then w = 14
    If h < 14 Then h = 14
    If spn.Orientation = fmOrientationHorizontal Then
        mIsHorizontal = True
    ElseIf spn.Orientation = fmOrientationVertical Then
        mIsHorizontal = False
    Else
        mIsHorizontal = (w > h)
    End If
    vis = spn.Visible: k = spn.Name

    ' 一张底图画好外框、分隔线、悬停底色和箭头，上面盖两个透明热区
    Set mBg = ShibaDraw_Layer(ctrls, "__sbspn_bg_" & k, l, t, w, h, vis)
    If mIsHorizontal Then
        Set mDnHit = ShibaDraw_Layer(ctrls, "__sbspn_dn_" & k, l, t, w / 2!, h, vis)
        Set mUpHit = ShibaDraw_Layer(ctrls, "__sbspn_up_" & k, l + w / 2!, t, w / 2!, h, vis)
    Else
        Set mUpHit = ShibaDraw_Layer(ctrls, "__sbspn_up_" & k, l, t, w, h / 2!, vis)
        Set mDnHit = ShibaDraw_Layer(ctrls, "__sbspn_dn_" & k, l, t + h / 2!, w, h / 2!, vis)
    End If
    If Len(spn.ControlTipText) > 0 Then
        mUpHit.ControlTipText = spn.ControlTipText
        mDnHit.ControlTipText = spn.ControlTipText
    End If

    ' 原生控件移到可视区外而不是隐藏：业务代码之后改 Visible / Enabled 时 Sync 才能据此跟上
    spn.TabStop = False
    spn.Left = -2000
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Public Property Get Box() As MSForms.Label
    Set Box = mBg
End Property

Public Property Get Horizontal() As Boolean
    Horizontal = mIsHorizontal
End Property

' 左边紧挨着输入框时合成一个数字框：与输入框对齐，只留箭头和分隔线
Public Sub JoinTo(ByVal t As Single, ByVal h As Single)
    On Error Resume Next
    mJoined = True
    mBg.Move mBg.Left, t + 1.5!, mBg.Width - 1.5!, h - 3!
    mUpHit.Move mBg.Left, t, mBg.Width, h / 2!
    mDnHit.Move mBg.Left, t + h / 2!, mBg.Width, h / 2!
    mBg.ZOrder 0: mUpHit.ZOrder 0: mDnHit.ZOrder 0
    On Error GoTo 0
End Sub

Public Sub Repaint()
    On Error Resume Next
    If mJoined Then mSurface = ShibaUI_CardColor() Else mSurface = mHost.SurfaceBehind(mBg)
    mWasOn = mSpin.Enabled
    Paint
    On Error GoTo 0
End Sub

Public Sub Sync()
    On Error Resume Next
    If mBg.Visible <> mSpin.Visible Then
        mBg.Visible = mSpin.Visible: mUpHit.Visible = mSpin.Visible: mDnHit.Visible = mSpin.Visible
    End If
    If mSpin.Enabled <> mWasOn Then
        mWasOn = mSpin.Enabled
        mUpHit.Enabled = mWasOn: mDnHit.Enabled = mWasOn
        Paint
    End If
    On Error GoTo 0
End Sub

Private Sub Paint()
    On Error Resume Next
    If mBg Is Nothing Then Exit Sub
    If Not mHost Is Nothing Then If Not mHost.Ready Then Exit Sub
    Dim w As Single, h As Single, fill As Long, bdr As Long, c1 As Long, c2 As Long, s As Single, p As Single, hf As Long
    w = mBg.Width: h = mBg.Height
    fill = ShibaUI_CardColor()
    If Not mSpin.Enabled Then fill = ShibaDraw_Mix(fill, ShibaUI_FgColor(), 0.05!)
    bdr = IIf(mHoverPart > 0, CLR_PRIMARY, ShibaUI_InputBorderColor())
    c1 = ArrowColor(1): c2 = ArrowColor(2)
    hf = IIf(mDownPart > 0, ShibaUI_SecDownColor(), ShibaUI_SecHoverColor())
    p = ShibaDraw_Px()
    If ShibaDraw_Begin("S" & fill & "," & bdr & "," & c1 & "," & c2 & "," & hf & mJoined & mIsHorizontal & mHoverPart, w, h, IIf(mJoined, fill, mSurface)) Then
        If Not mJoined Then ShibaDraw_Box 0, 0, w, h, 4, fill, bdr
        If mIsHorizontal Then
            If mHoverPart = 1 Then ShibaDraw_Box w / 2! + 1.5!, 2.25!, w / 2! - 3.75!, h - 4.5!, 2.5!, hf
            If mHoverPart = 2 Then ShibaDraw_Box 2.25!, 2.25!, w / 2! - 3.75!, h - 4.5!, 2.5!, hf
            ShibaDraw_Box w / 2!, 3.75!, p, h - 7.5!, 0, ShibaUI_BorderColor()
            s = ArrowSize(w / 2!, h)
            ShibaDraw_Chevron w * 0.75!, h / 2!, s, 1, c1, 1.25!
            ShibaDraw_Chevron w * 0.25!, h / 2!, s, 3, c2, 1.25!
        Else
            If mHoverPart = 1 Then ShibaDraw_Box 1.5!, IIf(mJoined, 0!, 1.5!), w - 3!, h / 2! - IIf(mJoined, 0!, 1.5!), 2.5!, hf
            If mHoverPart = 2 Then ShibaDraw_Box 1.5!, h / 2!, w - 3!, h / 2! - IIf(mJoined, 0!, 1.5!), 2.5!, hf
            If mJoined Then ShibaDraw_Box 0, 2.25!, p, h - 4.5!, 0, ShibaUI_BorderColor()
            s = ArrowSize(h / 2!, w)
            ShibaDraw_Chevron w / 2!, h * 0.27!, s, 0, c1, 1.25!
            ShibaDraw_Chevron w / 2!, h * 0.73!, s, 2, c2, 1.25!
        End If
        ShibaDraw_Show mBg, IIf(mJoined, fill, mSurface)
    Else
        mBg.BackStyle = fmBackStyleOpaque: mBg.BackColor = fill
        mBg.BorderStyle = fmBorderStyleSingle: mBg.BorderColor = bdr
        SetGlyph mUpHit, ChrW(IIf(mIsHorizontal, &H25B8, &H25B4)), c1
        SetGlyph mDnHit, ChrW(IIf(mIsHorizontal, &H25C2, &H25BE)), c2
    End If
    On Error GoTo 0
End Sub

' 箭头半宽：短边 along 是箭头尖方向可用的长度，across 是另一方向
Private Function ArrowSize(ByVal along As Single, ByVal across As Single) As Single
    ArrowSize = along * 0.4!
    If ArrowSize > across * 0.27! Then ArrowSize = across * 0.27!
    If ArrowSize > 4! Then ArrowSize = 4!
    If ArrowSize < 2.6! Then ArrowSize = 2.6!
End Function

Private Function ArrowColor(ByVal part As Long) As Long
    If Not mSpin.Enabled Then
        ArrowColor = ShibaDraw_Mix(ShibaUI_CardColor(), ShibaUI_FgColor(), 0.3!)
    ElseIf mHoverPart = part Then
        ArrowColor = CLR_PRIMARY
    Else
        ArrowColor = ShibaDraw_Mix(ShibaUI_MutedColor(), ShibaUI_FgColor(), 0.35!)
    End If
End Function

Private Sub SetGlyph(ByVal lbl As MSForms.Label, ByVal g As String, ByVal clr As Long)
    lbl.Caption = g
    lbl.TextAlign = fmTextAlignCenter
    lbl.Font.Size = 9
    lbl.ForeColor = clr
End Sub

Public Sub ApplyNormal()
    mHoverPart = 0
    Paint
End Sub

Private Sub HoverOn(ByVal part As Long)
    On Error Resume Next
    If Not mSpin.Enabled Or mHoverPart = part Then Exit Sub
    mHoverPart = part
    If Not mHost Is Nothing Then mHost.SetActiveHover Me
    Paint
    On Error GoTo 0
End Sub

Private Sub Press(ByVal part As Long)
    On Error Resume Next
    If Not mSpin.Enabled Then Exit Sub
    mHoverPart = part
    mDownPart = part
    Paint
    HoldStep IIf(part = 1, 1, -1)
    On Error GoTo 0
End Sub

Private Sub EndPress()
    mHolding = False
    mDownPart = 0
    Paint
End Sub

' 按住连续步进：先停 0.4 秒，之后每 0.05 秒一步；松开即停（Mac 无法查询按键状态，只走一步）
Private Sub HoldStep(ByVal deltaSign As Long)
    Dim d As Single
    mHolding = True
    StepValue deltaSign
    d = 0.4!
    Do While mHolding
        If Not ShibaUI_HoldWait(d) Then Exit Do
        If Not mHolding Or mSpin Is Nothing Then Exit Do
        StepValue deltaSign
        d = 0.05!
    Loop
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
    ' 与原生一致：即使 Value 已到头也触发 SpinUp / SpinDown
    ShibaUI_FireEvent mSpin, IIf(deltaSign > 0, "SpinUp", "SpinDown")
End Sub

Private Sub mUpHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HoverOn 1
End Sub

Private Sub mUpHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then Press 1
End Sub

Private Sub mUpHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EndPress
End Sub

' 快速连点的第二下没有 MouseDown，只有 DblClick
Private Sub mUpHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Press 1
End Sub

Private Sub mDnHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HoverOn 2
End Sub

Private Sub mDnHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then Press 2
End Sub

Private Sub mDnHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EndPress
End Sub

' 快速连点的第二下没有 MouseDown，只有 DblClick
Private Sub mDnHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Press 2
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mUpHit = Nothing
    Set mDnHit = Nothing
    Set mBg = Nothing
    Set mSpin = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
