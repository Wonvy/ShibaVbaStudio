VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaSlider"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 自绘扁平滑块控件（替代 Windows ActiveX MSComctlLib.Slider）
' 兼容 Windows & macOS PowerPoint，支持轨道点击定位、平滑拖拽、悬停高亮与禁用态
' =============================================================================

Public Event Scroll()
Public Event Change()
Public Event Click()

Private WithEvents mHost As MSForms.Frame
Private WithEvents mTrack As MSForms.Label
Private WithEvents mFill As MSForms.Label
Private WithEvents mThumb As MSForms.Label

Private mName As String
Private mMin As Long
Private mMax As Long
Private mValue As Long
Private mSmallChange As Long
Private mLargeChange As Long
Private mEnabled As Boolean
Private mDragging As Boolean
Private mHovered As Boolean
Private mReady As Boolean
Private mFillW As Single
Private mGrab As Single ' 按下时鼠标距滑块中心的偏移，拖动时不跳动

Private Const THUMB_W As Single = 12
Private Const TRACK_H As Single = 3

Private Sub Class_Initialize()
    mMin = 0
    mMax = 100
    mValue = 0
    mSmallChange = 1
    mLargeChange = 10
    mEnabled = True
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mThumb = Nothing
    Set mFill = Nothing
    Set mTrack = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub

Public Sub Attach(ByVal hostFrame As MSForms.Frame, _
                  Optional ByVal minVal As Long = 0, _
                  Optional ByVal maxVal As Long = 100, _
                  Optional ByVal initVal As Long = 0, _
                  Optional ByVal logicalName As String = "")
    On Error Resume Next
    Set mHost = hostFrame
    If Len(logicalName) > 0 Then
        mName = logicalName
    Else
        mName = hostFrame.Name
    End If

    If maxVal < minVal Then maxVal = minVal
    mMin = minVal
    mMax = maxVal
    mValue = ClampVal(initVal)
    mEnabled = hostFrame.Enabled

    ' 配置宿主 Frame 为无边框透明感容器，贴合父级底色
    Dim bgClr As Long
    bgClr = ShibaUI_SurfaceBehind(hostFrame)

    With mHost
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = bgClr
        .ScrollBars = fmScrollBarsNone
    End With

    ' 清理可能已存在的旧子控件（幂等）
    Dim i As Long
    For i = mHost.Controls.Count - 1 To 0 Step -1
        mHost.Controls.Remove i
    Next i

    ' 1. 轨道底条
    Set mTrack = mHost.Controls.Add("Forms.Label.1", "shs_trk", True)
    With mTrack
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_TrackColor()
    End With

    ' 2. 小柴橙已填充进度条
    Set mFill = mHost.Controls.Add("Forms.Label.1", "shs_fil", True)
    With mFill
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = CLR_PRIMARY
    End With

    ' 3. 扁平圆形感滑块拇指
    Set mThumb = mHost.Controls.Add("Forms.Label.1", "shs_thb", True)
    With mThumb
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_WHITE
        .BackStyle = fmBackStyleOpaque
        .BackColor = CLR_PRIMARY
    End With

    mReady = True
    Redraw
    On Error GoTo 0
End Sub

' ---- 属性接口（100% 兼容 MSComctlLib.Slider） ----

Public Property Get Name() As String
    Name = mName
End Property

Public Property Get Min() As Long
    Min = mMin
End Property
Public Property Let Min(ByVal v As Long)
    mMin = v
    If mMax < mMin Then mMax = mMin
    mValue = ClampVal(mValue)
    Redraw
End Property

Public Property Get Max() As Long
    Max = mMax
End Property
Public Property Let Max(ByVal v As Long)
    mMax = v
    If mMin > mMax Then mMin = mMax
    mValue = ClampVal(mValue)
    Redraw
End Property

Public Property Get Value() As Long
    Value = mValue
End Property
Public Property Let Value(ByVal v As Long)
    Dim nv As Long
    nv = ClampVal(v)
    mValue = nv
    Redraw
End Property

Public Property Get SmallChange() As Long
    SmallChange = mSmallChange
End Property
Public Property Let SmallChange(ByVal v As Long)
    If v > 0 Then mSmallChange = v
End Property

Public Property Get LargeChange() As Long
    LargeChange = mLargeChange
End Property
Public Property Let LargeChange(ByVal v As Long)
    If v > 0 Then mLargeChange = v
End Property

Public Property Get Visible() As Boolean
    If Not mHost Is Nothing Then Visible = mHost.Visible
End Property
Public Property Let Visible(ByVal v As Boolean)
    If Not mHost Is Nothing Then mHost.Visible = v
End Property

Public Property Get Enabled() As Boolean
    Enabled = mEnabled
End Property
Public Property Let Enabled(ByVal v As Boolean)
    mEnabled = v
    If Not mHost Is Nothing Then mHost.Enabled = v
    ApplyVisualColors
End Property

Public Property Get Left() As Single
    If Not mHost Is Nothing Then Left = mHost.Left
End Property
Public Property Let Left(ByVal v As Single)
    If Not mHost Is Nothing Then mHost.Left = v
End Property

Public Property Get Top() As Single
    If Not mHost Is Nothing Then Top = mHost.Top
End Property
Public Property Let Top(ByVal v As Single)
    If Not mHost Is Nothing Then mHost.Top = v
End Property

Public Property Get Width() As Single
    If Not mHost Is Nothing Then Width = mHost.Width
End Property
Public Property Let Width(ByVal v As Single)
    If Not mHost Is Nothing Then
        mHost.Width = v
        Redraw
    End If
End Property

Public Property Get Height() As Single
    If Not mHost Is Nothing Then Height = mHost.Height
End Property
Public Property Let Height(ByVal v As Single)
    If Not mHost Is Nothing Then
        mHost.Height = v
        Redraw
    End If
End Property

' ---- 内部绘制与数值换算 ----

Private Function ClampVal(ByVal v As Long) As Long
    If v < mMin Then
        ClampVal = mMin
    ElseIf v > mMax Then
        ClampVal = mMax
    Else
        ClampVal = v
    End If
End Function

Public Sub Redraw()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub

    Dim w As Single, h As Single
    w = mHost.Width
    h = mHost.Height
    If w < THUMB_W + 4 Then w = THUMB_W + 4
    If h < 10 Then h = 10

    Dim padX As Single
    padX = THUMB_W / 2
    Dim trackW As Single
    trackW = w - THUMB_W
    If trackW < 4 Then trackW = 4

    Dim trackTop As Single
    trackTop = (h - TRACK_H) / 2
    If trackTop < 1 Then trackTop = 1

    Dim thumbH As Single
    thumbH = h - 4
    If thumbH > 12 Then thumbH = 12
    If thumbH < 8 Then thumbH = 8
    Dim thumbTop As Single
    thumbTop = (h - thumbH) / 2
    If thumbTop < 0 Then thumbTop = 0

    Dim ratio As Double
    If mMax > mMin Then
        ratio = CDbl(mValue - mMin) / CDbl(mMax - mMin)
    Else
        ratio = 0#
    End If
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#

    Dim fillW As Single
    fillW = CSng(trackW * ratio)

    mFillW = fillW
    If ShibaDraw_Ready() Then
        ' 轨道、进度和滑块画在同一张图里，滑块只是一个透明热区
        mTrack.Move 0, 0, mHost.Width, mHost.Height
        mFill.Visible = False
        mThumb.Move padX + fillW - (THUMB_W / 2), 0, THUMB_W, mHost.Height
    Else
        mTrack.Move padX, trackTop, trackW, TRACK_H
        mFill.Move padX, trackTop, fillW, TRACK_H
        mThumb.Move padX + fillW - (THUMB_W / 2), thumbTop, THUMB_W, thumbH
    End If

    ApplyVisualColors
    On Error GoTo 0
End Sub

Private Sub ApplyVisualColors()
    On Error Resume Next
    If Not mReady Then Exit Sub
    If ShibaDraw_Ready() Then PaintAll: Exit Sub
    If Not mEnabled Then
        mTrack.BackColor = ShibaUI_TrackColor()
        mFill.BackColor = ShibaUI_BorderColor()
        mThumb.BackColor = ShibaUI_BorderColor()
        mThumb.BorderColor = ShibaUI_CardColor()
    ElseIf mDragging Then
        mTrack.BackColor = ShibaUI_TrackColor()
        mFill.BackColor = CLR_PRIMARY
        mThumb.BackColor = CLR_PRIMARY_DOWN
        mThumb.BorderColor = ShibaUI_CardColor()
    ElseIf mHovered Then
        mTrack.BackColor = ShibaUI_TrackColor()
        mFill.BackColor = CLR_PRIMARY
        mThumb.BackColor = CLR_PRIMARY_HOVER
        mThumb.BorderColor = ShibaUI_CardColor()
    Else
        mTrack.BackColor = ShibaUI_TrackColor()
        mFill.BackColor = CLR_PRIMARY
        mThumb.BackColor = CLR_PRIMARY
        mThumb.BorderColor = ShibaUI_CardColor()
    End If
    On Error GoTo 0
End Sub

Private Sub PaintAll()
    On Error Resume Next
    Dim w As Single, h As Single, r As Single, cy As Single, cx As Single, bg As Long, c As Long
    w = mHost.Width: h = mHost.Height: bg = mHost.BackColor
    cy = CLng(h / ShibaDraw_Px() / 2!) * ShibaDraw_Px()
    r = 6!
    If r > h / 2! Then r = h / 2!
    cx = THUMB_W / 2! + mFillW
    If Not mEnabled Then
        c = ShibaDraw_Mix(bg, ShibaUI_FgColor(), 0.28!)
    ElseIf mDragging Then
        c = CLR_PRIMARY_DOWN
    ElseIf mHovered Then
        c = CLR_PRIMARY_HOVER
    Else
        c = CLR_PRIMARY
    End If
    If Not ShibaDraw_Begin("", w, h, bg) Then Exit Sub
    ShibaDraw_Box 0.75!, cy - TRACK_H / 2!, w - 1.5!, TRACK_H, 99, ShibaDraw_Mix(bg, ShibaUI_FgColor(), 0.13!)
    If mFillW > 0 Then ShibaDraw_Box 0.75!, cy - TRACK_H / 2!, cx, TRACK_H, 99, IIf(mEnabled, CLR_PRIMARY, c)
    ShibaDraw_Dot cx, cy, r, c
    ShibaDraw_Dot cx, cy, r * IIf(mEnabled And (mHovered Or mDragging), 0.42!, 0.58!), IIf(mEnabled, CLR_WHITE, bg)
    mThumb.BackStyle = fmBackStyleTransparent
    mThumb.BorderStyle = fmBorderStyleNone
    ShibaDraw_Show mTrack, bg
    On Error GoTo 0
End Sub

Private Sub UpdateFromHostX(ByVal hostX As Single, ByVal fireClick As Boolean)
    If Not mEnabled Or Not mReady Then Exit Sub
    Dim w As Single, padX As Single, trackW As Single
    w = mHost.Width
    padX = THUMB_W / 2
    trackW = w - THUMB_W
    If trackW <= 0 Then Exit Sub

    Dim ratio As Double
    ratio = CDbl(hostX - padX) / CDbl(trackW)
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#

    Dim newVal As Long
    newVal = CLng(mMin + ratio * CDbl(mMax - mMin))
    newVal = ClampVal(newVal)

    Dim changed As Boolean
    changed = (newVal <> mValue)
    mValue = newVal
    Redraw

    If changed Then
        RaiseEvent Scroll
        RaiseEvent Change
    End If
    If fireClick Then
        RaiseEvent Click
    End If
End Sub

' ---- 鼠标交互事件（宿主、轨道、进度条、拇指统一联动） ----

Private Sub mHost_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And mEnabled Then
        mDragging = True
        UpdateFromHostX X, True
    End If
End Sub
Private Sub mHost_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mEnabled Then Exit Sub
    If Not mHovered Then
        mHovered = True
        ApplyVisualColors
    End If
    If mDragging And (Button And 1) <> 0 Then
        UpdateFromHostX X, False
    ElseIf mDragging And (Button And 1) = 0 Then
        mDragging = False
        ApplyVisualColors
    End If
End Sub
Private Sub mHost_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragging = False
    ApplyVisualColors
End Sub

Private Sub mTrack_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And mEnabled Then
        mDragging = True
        UpdateFromHostX mTrack.Left + X, True
    End If
End Sub
Private Sub mTrack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mEnabled Then Exit Sub
    If Not mHovered Then
        mHovered = True
        ApplyVisualColors
    End If
    If mDragging And (Button And 1) <> 0 Then
        UpdateFromHostX mTrack.Left + X, False
    ElseIf mDragging And (Button And 1) = 0 Then
        mDragging = False
        ApplyVisualColors
    End If
End Sub
Private Sub mTrack_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragging = False
    ApplyVisualColors
End Sub

Private Sub mFill_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And mEnabled Then
        mDragging = True
        UpdateFromHostX mFill.Left + X, True
    End If
End Sub
Private Sub mFill_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mEnabled Then Exit Sub
    If Not mHovered Then
        mHovered = True
        ApplyVisualColors
    End If
    If mDragging And (Button And 1) <> 0 Then
        UpdateFromHostX mFill.Left + X, False
    ElseIf mDragging And (Button And 1) = 0 Then
        mDragging = False
        ApplyVisualColors
    End If
End Sub
Private Sub mFill_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragging = False
    ApplyVisualColors
End Sub

Private Sub mThumb_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 And mEnabled Then
        mDragging = True
        mGrab = X - THUMB_W / 2
        If Abs(mGrab) > THUMB_W Then mGrab = 0 ' 个别情况下首次按下的坐标不可靠
        ApplyVisualColors
    End If
End Sub
Private Sub mThumb_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mEnabled Then Exit Sub
    If Not mHovered Then
        mHovered = True
        ApplyVisualColors
    End If
    If mDragging And (Button And 1) <> 0 Then
        UpdateFromHostX mThumb.Left + X - mGrab, False
    ElseIf mDragging And (Button And 1) = 0 Then
        mDragging = False
        ApplyVisualColors
    End If
End Sub
Private Sub mThumb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim wasDrag As Boolean
    wasDrag = mDragging
    mDragging = False
    ApplyVisualColors
    If wasDrag And mEnabled Then RaiseEvent Click
End Sub

' 快速连点的第二下没有 MouseDown，补上才能接着拖
Private Sub mThumb_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mThumb_MouseDown 1, 0, THUMB_W / 2, 0
End Sub

Public Sub ResetHover()
    If mHovered And Not mDragging Then
        mHovered = False
        ApplyVisualColors
    End If
End Sub
