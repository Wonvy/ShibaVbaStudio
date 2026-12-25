VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaScroll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 现代极简扁平滚动条（替代原生 3D 立体 ScrollBar，兼容 Win & Mac）
' 隐藏原生 3D ScrollBar，在原位自绘扁平轨道 + 可拖拽滑块 + 极简两端步进按钮；
' 交互直接驱动原 mScroll.Value，自动触发原有 _Change 与 _Scroll 事件。
' =============================================================================

Private WithEvents mScroll As MSForms.ScrollBar
Private WithEvents mTrackHit As MSForms.Label
Private WithEvents mThumb As MSForms.Label
Private WithEvents mDecBtn As MSForms.Label
Private WithEvents mIncBtn As MSForms.Label
Private mTrackBg As MSForms.Label
Private mHost As cls_ShibaFormHost

Private mIsHorizontal As Boolean
Private mDragging As Boolean
Private mDragOffset As Single
Private mTrackStart As Single
Private mTrackSpan As Single
Private mThumbLen As Single
Private mBaseLeft As Single
Private mBaseTop As Single
Private mBaseW As Single
Private mBaseH As Single
Private mHoverPart As Long ' 0=none, 1=thumb, 2=dec, 3=inc
Private mHolding As Boolean

Private mSurface As Long
Private mWasOn As Boolean

Private Const BTN_SZ As Single = 14!

Public Sub Attach(ByVal scr As MSForms.ScrollBar, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mScroll = scr
    Set mHost = host

    Dim ctrls As Object
    Set ctrls = scr.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    mBaseLeft = scr.Left
    mBaseTop = scr.Top
    mBaseW = scr.Width
    mBaseH = scr.Height
    If mBaseW < 14 Then mBaseW = 14
    If mBaseH < 14 Then mBaseH = 14

    If scr.Orientation = fmOrientationHorizontal Then
        mIsHorizontal = True
    ElseIf scr.Orientation = fmOrientationVertical Then
        mIsHorizontal = False
    Else
        mIsHorizontal = (mBaseW >= mBaseH)
    End If

    Dim vis As Boolean, ena As Boolean, k As String
    vis = scr.Visible
    ena = scr.Enabled
    k = scr.Name

    ' 1. 底图：圆角轨道 + 两端箭头；2. 箭头和轨道的透明热区；3. 圆角滑块
    Set mTrackBg = ShibaDraw_Layer(ctrls, "__sbscr_bg_" & k, mBaseLeft, mBaseTop, mBaseW, mBaseH, vis)
    mTrackSpan = IIf(mIsHorizontal, mBaseW, mBaseH) - BTN_SZ * 2!
    If mTrackSpan < 16 Then mTrackSpan = 16
    mThumbLen = ThumbLenFor()
    If mIsHorizontal Then
        mTrackStart = mBaseLeft + BTN_SZ
        Set mDecBtn = ShibaDraw_Layer(ctrls, "__sbscr_dc_" & k, mBaseLeft, mBaseTop, BTN_SZ, mBaseH, vis)
        Set mIncBtn = ShibaDraw_Layer(ctrls, "__sbscr_ic_" & k, mBaseLeft + mBaseW - BTN_SZ, mBaseTop, BTN_SZ, mBaseH, vis)
        Set mTrackHit = ShibaDraw_Layer(ctrls, "__sbscr_ht_" & k, mTrackStart, mBaseTop, mTrackSpan, mBaseH, vis)
        Set mThumb = ShibaDraw_Layer(ctrls, "__sbscr_th_" & k, mTrackStart, mBaseTop + (mBaseH - Thick()) / 2! + 1.5!, mThumbLen, Thick() - 3!, vis)
    Else
        mTrackStart = mBaseTop + BTN_SZ
        Set mDecBtn = ShibaDraw_Layer(ctrls, "__sbscr_dc_" & k, mBaseLeft, mBaseTop, mBaseW, BTN_SZ, vis)
        Set mIncBtn = ShibaDraw_Layer(ctrls, "__sbscr_ic_" & k, mBaseLeft, mBaseTop + mBaseH - BTN_SZ, mBaseW, BTN_SZ, vis)
        Set mTrackHit = ShibaDraw_Layer(ctrls, "__sbscr_ht_" & k, mBaseLeft, mTrackStart, mBaseW, mTrackSpan, vis)
        Set mThumb = ShibaDraw_Layer(ctrls, "__sbscr_th_" & k, mBaseLeft + (mBaseW - Thick()) / 2! + 1.5!, mTrackStart, Thick() - 3!, mThumbLen, vis)
    End If
    If Len(scr.ControlTipText) > 0 Then mThumb.ControlTipText = scr.ControlTipText

    ' 原生控件移到可视区外而不是隐藏：业务代码之后改 Visible / Enabled 时，
    ' ShibaUI_SyncSkins 才能据此同步自绘皮肤，原生 3D 控件也不会冒出来
    scr.TabStop = False
    scr.Left = -2000
    SyncThumbFromValue
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

' 轨道粗细：控件较粗时不跟着变粗
Private Function Thick() As Single
    Thick = IIf(mIsHorizontal, mBaseH, mBaseW)
    If Thick > 10.5! Then Thick = 10.5!
End Function

' 滑块长度按每页大小 LargeChange 占全程的比例
Private Function ThumbLenFor() As Single
    On Error Resume Next
    Dim r As Double, n As Double
    n = Abs(CDbl(mScroll.Max) - CDbl(mScroll.Min))
    r = 0.24
    If mScroll.LargeChange > 1 And n > 0 Then r = mScroll.LargeChange / (n + mScroll.LargeChange)
    If r > 0.6 Then r = 0.6
    ThumbLenFor = mTrackSpan * r
    If ThumbLenFor < 22 Then ThumbLenFor = 22
    If ThumbLenFor > mTrackSpan * 0.6! Then ThumbLenFor = mTrackSpan * 0.6!
    ThumbLenFor = ShibaDraw_Snap(ThumbLenFor)
End Function

Public Sub Repaint()
    On Error Resume Next
    mSurface = mHost.SurfaceBehind(mTrackBg)
    mWasOn = mScroll.Enabled
    Paint
    On Error GoTo 0
End Sub

Public Sub Sync()
    On Error Resume Next
    Dim v As Boolean
    v = mScroll.Visible
    If mTrackBg.Visible <> v Then
        mTrackBg.Visible = v: mDecBtn.Visible = v: mIncBtn.Visible = v: mTrackHit.Visible = v: mThumb.Visible = v
    End If
    If mScroll.Enabled <> mWasOn Then
        mWasOn = mScroll.Enabled
        mDecBtn.Enabled = mWasOn: mIncBtn.Enabled = mWasOn: mTrackHit.Enabled = mWasOn
        mHoverPart = 0
        Paint
    End If
    SyncThumbFromValue
    On Error GoTo 0
End Sub

Private Function ArrowColor(ByVal part As Long) As Long
    If Not mScroll.Enabled Then
        ArrowColor = ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.25!)
    ElseIf mHoverPart = part Then
        ArrowColor = CLR_PRIMARY
    Else
        ArrowColor = ShibaUI_MutedColor()
    End If
End Function

Private Function TrackColor() As Long
    TrackColor = ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.075!)
End Function

Private Sub Paint()
    On Error Resume Next
    If mTrackBg Is Nothing Then Exit Sub
    If Not mHost Is Nothing Then If Not mHost.Ready Then Exit Sub
    Dim w As Single, h As Single, a As Long, b As Long, tk As Single, c As Long
    w = mBaseW: h = mBaseH: tk = Thick()
    a = ArrowColor(2): b = ArrowColor(3)
    If ShibaDraw_Begin("R" & mIsHorizontal & a & "," & b, w, h, mSurface) Then
        If mIsHorizontal Then
            ShibaDraw_Box BTN_SZ, (h - tk) / 2!, w - BTN_SZ * 2!, tk, 99, TrackColor()
            ShibaDraw_Chevron BTN_SZ * 0.45!, h / 2!, 3.4!, 3, a, 1.25!
            ShibaDraw_Chevron w - BTN_SZ * 0.45!, h / 2!, 3.4!, 1, b, 1.25!
        Else
            ShibaDraw_Box (w - tk) / 2!, BTN_SZ, tk, h - BTN_SZ * 2!, 99, TrackColor()
            ShibaDraw_Chevron w / 2!, BTN_SZ * 0.45!, 3.4!, 0, a, 1.25!
            ShibaDraw_Chevron w / 2!, h - BTN_SZ * 0.45!, 3.4!, 2, b, 1.25!
        End If
        ShibaDraw_Show mTrackBg, mSurface
    Else
        mTrackBg.BackStyle = fmBackStyleOpaque
        mTrackBg.BackColor = TrackColor()
        SetGlyph mDecBtn, ChrW(IIf(mIsHorizontal, &H25C2, &H25B4)), a
        SetGlyph mIncBtn, ChrW(IIf(mIsHorizontal, &H25B8, &H25BE)), b
    End If
    If Not mScroll.Enabled Then
        c = ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.15!)
    ElseIf mDragging Then
        c = CLR_PRIMARY_HOVER
    ElseIf mHoverPart = 1 Then
        c = CLR_PRIMARY
    Else
        c = ShibaUI_ThumbColor()
    End If
    ShibaDraw_Plate mThumb, c, -1, TrackColor(), 99!
    On Error GoTo 0
End Sub

Private Sub SetGlyph(ByVal lbl As MSForms.Label, ByVal g As String, ByVal clr As Long)
    lbl.Caption = g
    lbl.TextAlign = fmTextAlignCenter
    lbl.Font.Size = 9
    lbl.ForeColor = clr
End Sub

Private Sub HoverOn(ByVal part As Long)
    On Error Resume Next
    If mHoverPart = part Or Not mScroll.Enabled Then Exit Sub
    mHoverPart = part
    If Not mHost Is Nothing Then mHost.SetActiveHover Me
    Paint
    On Error GoTo 0
End Sub

Public Sub ApplyNormal()
    mHoverPart = 0
    Paint
End Sub

Public Sub SyncThumbFromValue()
    On Error Resume Next
    If mScroll Is Nothing Or mThumb Is Nothing Then Exit Sub
    Dim span As Double, ratio As Double
    span = CDbl(mScroll.Max) - CDbl(mScroll.Min)
    If Abs(span) < 0.0001 Then
        ratio = 0#
    Else
        ratio = (CDbl(mScroll.Value) - CDbl(mScroll.Min)) / span
    End If
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#

    Dim travel As Single
    travel = mTrackSpan - mThumbLen
    If travel < 0 Then travel = 0

    If mIsHorizontal Then
        mThumb.Left = ShibaDraw_Snap(mTrackStart + CSng(ratio * travel))
    Else
        mThumb.Top = ShibaDraw_Snap(mTrackStart + CSng(ratio * travel))
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyRatio(ByVal ratio As Double)
    On Error Resume Next
    If mScroll Is Nothing Then Exit Sub
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#
    Dim newVal As Long
    newVal = CLng(Round(CDbl(mScroll.Min) + ratio * (CDbl(mScroll.Max) - CDbl(mScroll.Min)), 0))
    If newVal <> mScroll.Value Then
        mScroll.Value = newVal
    End If
    SyncThumbFromValue
    On Error GoTo 0
End Sub

' 按住连续步进：先停 0.4 秒，之后每 0.05 秒一步；松开即停（Mac 无法查询按键状态，只走一步）
Private Sub HoldBy(ByVal delta As Long)
    Dim d As Single
    mHolding = True
    StepBy delta
    d = 0.4!
    Do While mHolding
        If Not ShibaUI_HoldWait(d) Then Exit Do
        If Not mHolding Or mScroll Is Nothing Then Exit Do
        StepBy delta
        d = 0.05!
    Loop
End Sub

Private Sub StepBy(ByVal delta As Long)
    On Error Resume Next
    If mScroll Is Nothing Then Exit Sub
    Dim minV As Long, maxV As Long, nextV As Long
    minV = IIf(mScroll.Min <= mScroll.Max, mScroll.Min, mScroll.Max)
    maxV = IIf(mScroll.Min <= mScroll.Max, mScroll.Max, mScroll.Min)
    nextV = mScroll.Value + delta
    If nextV < minV Then nextV = minV
    If nextV > maxV Then nextV = maxV
    If nextV <> mScroll.Value Then mScroll.Value = nextV
    SyncThumbFromValue
    On Error GoTo 0
End Sub

Private Sub mThumb_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Or Not mScroll.Enabled Then Exit Sub
    mDragging = True
    mDragOffset = IIf(mIsHorizontal, X, Y)
    Paint
End Sub

Private Sub mThumb_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If mDragging And Button = 1 Then
        Dim travel As Single, pos As Single
        travel = mTrackSpan - mThumbLen
        If travel <= 0 Then Exit Sub
        If mIsHorizontal Then
            pos = (mThumb.Left + X - mDragOffset) - mTrackStart
        Else
            pos = (mThumb.Top + Y - mDragOffset) - mTrackStart
        End If
        ApplyRatio CDbl(pos) / CDbl(travel)
        On Error GoTo 0
        ShibaUI_FireEvent mScroll, "Scroll"
    ElseIf mDragging Then
        mDragging = False
        Paint
    Else
        HoverOn 1
    End If
    On Error GoTo 0
End Sub

Private Sub mThumb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragging = False
    Paint
End Sub

Private Sub mTrackHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mHoverPart <> 0 Then ApplyNormal
End Sub

Private Sub mTrackHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim travel As Single, clickPos As Single
    travel = mTrackSpan - mThumbLen
    If travel <= 0 Then Exit Sub
    clickPos = IIf(mIsHorizontal, X, Y) - (mThumbLen / 2!)
    ApplyRatio CDbl(clickPos) / CDbl(travel)
End Sub

Private Sub mDecBtn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HoverOn 2
End Sub

Private Sub mDecBtn_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim sc As Long: sc = mScroll.SmallChange: If sc = 0 Then sc = 1
    HoldBy -sc
End Sub

Private Sub mIncBtn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HoverOn 3
End Sub

Private Sub mIncBtn_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim sc As Long: sc = mScroll.SmallChange: If sc = 0 Then sc = 1
    HoldBy sc
End Sub

Private Sub mDecBtn_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mHolding = False
End Sub

Private Sub mIncBtn_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mHolding = False
End Sub

' 快速连点的第二下没有 MouseDown，只有 DblClick
Private Sub mDecBtn_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mDecBtn_MouseDown 1, 0, 0, 0
End Sub

Private Sub mIncBtn_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mIncBtn_MouseDown 1, 0, 0, 0
End Sub

Private Sub mThumb_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mThumb_MouseDown 1, 0, mThumb.Width / 2, mThumb.Height / 2
End Sub

Private Sub mScroll_Change()
    SyncThumbFromValue
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mThumb = Nothing
    Set mTrackHit = Nothing
    Set mDecBtn = Nothing
    Set mIncBtn = Nothing
    Set mTrackBg = Nothing
    Set mScroll = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
