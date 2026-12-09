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

    ' 1. 柔和扁平轨道背景
    Set mTrackBg = ctrls.Add("Forms.Label.1", "__sbscr_bg_" & k, True)
    With mTrackBg
        .Caption = ""
        .Left = mBaseLeft: .Top = mBaseTop: .Width = mBaseW: .Height = mBaseH
        .Visible = vis: .Enabled = ena
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = ShibaUI_BorderColor()
        .BackColor = ShibaUI_BarColor()
    End With

    ' 2. 两端极简步进箭头 + 中间轨道点击热区
    If mIsHorizontal Then
        mTrackStart = mBaseLeft + BTN_SZ + 2!
        mTrackSpan = mBaseW - (BTN_SZ * 2!) - 4!
        If mTrackSpan < 16 Then mTrackSpan = 16
        mThumbLen = mTrackSpan * 0.24!
        If mThumbLen < 24 Then mThumbLen = 24
        If mThumbLen > mTrackSpan * 0.6! Then mThumbLen = mTrackSpan * 0.6!

        Set mDecBtn = AddEndBtn(ctrls, "__sbscr_dc_" & k, mBaseLeft + 1!, mBaseTop + 1!, BTN_SZ, mBaseH - 2!, ChrW(&H25C2), vis, ena)
        Set mIncBtn = AddEndBtn(ctrls, "__sbscr_ic_" & k, mBaseLeft + mBaseW - BTN_SZ - 1!, mBaseTop + 1!, BTN_SZ, mBaseH - 2!, ChrW(&H25B8), vis, ena)
        Set mTrackHit = AddTrackHit(ctrls, "__sbscr_ht_" & k, mTrackStart, mBaseTop + 1!, mTrackSpan, mBaseH - 2!, vis, ena)
        Set mThumb = AddThumb(ctrls, "__sbscr_th_" & k, mTrackStart, mBaseTop + 3!, mThumbLen, IIf(mBaseH > 8, mBaseH - 6!, mBaseH - 2!), vis, ena)
    Else
        mTrackStart = mBaseTop + BTN_SZ + 2!
        mTrackSpan = mBaseH - (BTN_SZ * 2!) - 4!
        If mTrackSpan < 16 Then mTrackSpan = 16
        mThumbLen = mTrackSpan * 0.24!
        If mThumbLen < 24 Then mThumbLen = 24
        If mThumbLen > mTrackSpan * 0.6! Then mThumbLen = mTrackSpan * 0.6!

        Set mDecBtn = AddEndBtn(ctrls, "__sbscr_dc_" & k, mBaseLeft + 1!, mBaseTop + 1!, mBaseW - 2!, BTN_SZ, ChrW(&H25B4), vis, ena)
        Set mIncBtn = AddEndBtn(ctrls, "__sbscr_ic_" & k, mBaseLeft + 1!, mBaseTop + mBaseH - BTN_SZ - 1!, mBaseW - 2!, BTN_SZ, ChrW(&H25BE), vis, ena)
        Set mTrackHit = AddTrackHit(ctrls, "__sbscr_ht_" & k, mBaseLeft + 1!, mTrackStart, mBaseW - 2!, mTrackSpan, vis, ena)
        Set mThumb = AddThumb(ctrls, "__sbscr_th_" & k, mBaseLeft + 3!, mTrackStart, IIf(mBaseW > 8, mBaseW - 6!, mBaseW - 2!), mThumbLen, vis, ena)
    End If

    scr.Visible = False
    SyncThumbFromValue
    ApplyNormal
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Private Function AddEndBtn(ByVal ctrls As Object, ByVal nameStr As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal glyph As String, ByVal vis As Boolean, ByVal ena As Boolean) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = ctrls.Add("Forms.Label.1", nameStr, True)
    With lbl
        .Caption = glyph
        .Left = l: .Top = t: .Width = IIf(w > 1, w, 1): .Height = IIf(h > 1, h, 1)
        .Visible = vis: .Enabled = ena
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_BarColor()
        .ForeColor = ShibaUI_MutedColor()
        .TextAlign = fmTextAlignCenter
        .Font.Name = ShibaUI_FontName()
        .Font.Size = 8
    End With
    Set AddEndBtn = lbl
End Function

Private Function AddTrackHit(ByVal ctrls As Object, ByVal nameStr As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean, ByVal ena As Boolean) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = ctrls.Add("Forms.Label.1", nameStr, True)
    With lbl
        .Caption = ""
        .Left = l: .Top = t: .Width = IIf(w > 1, w, 1): .Height = IIf(h > 1, h, 1)
        .Visible = vis: .Enabled = ena
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
    End With
    Set AddTrackHit = lbl
End Function

Private Function AddThumb(ByVal ctrls As Object, ByVal nameStr As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean, ByVal ena As Boolean) As MSForms.Label
    Dim lbl As MSForms.Label
    Set lbl = ctrls.Add("Forms.Label.1", nameStr, True)
    With lbl
        .Caption = ""
        .Left = l: .Top = t: .Width = IIf(w > 2, w, 2): .Height = IIf(h > 2, h, 2)
        .Visible = vis: .Enabled = ena
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_ThumbColor()
    End With
    Set AddThumb = lbl
End Function

Public Sub ApplyNormal()
    On Error Resume Next
    mHoverPart = 0
    If Not mThumb Is Nothing Then mThumb.BackColor = IIf(mDragging, CLR_PRIMARY, ShibaUI_ThumbColor())
    If Not mDecBtn Is Nothing Then
        mDecBtn.BackColor = ShibaUI_BarColor()
        mDecBtn.ForeColor = ShibaUI_MutedColor()
    End If
    If Not mIncBtn Is Nothing Then
        mIncBtn.BackColor = ShibaUI_BarColor()
        mIncBtn.ForeColor = ShibaUI_MutedColor()
    End If
    On Error GoTo 0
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
        mThumb.Left = mTrackStart + CSng(ratio * travel)
    Else
        mThumb.Top = mTrackStart + CSng(ratio * travel)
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
    If Button <> 1 Then Exit Sub
    mDragging = True
    mDragOffset = IIf(mIsHorizontal, X, Y)
    mThumb.BackColor = CLR_PRIMARY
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
    ElseIf mHoverPart <> 1 Then
        mHoverPart = 1
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        mThumb.BackColor = CLR_PRIMARY
    End If
    On Error GoTo 0
End Sub

Private Sub mThumb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragging = False
    If mHoverPart = 1 Then mThumb.BackColor = CLR_PRIMARY Else ApplyNormal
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
    If mHoverPart <> 2 Then
        mHoverPart = 2
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        mDecBtn.BackColor = ShibaUI_SecHoverColor()
        mDecBtn.ForeColor = CLR_PRIMARY
    End If
End Sub

Private Sub mDecBtn_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim sc As Long: sc = mScroll.SmallChange: If sc = 0 Then sc = 1
    StepBy -sc
End Sub

Private Sub mIncBtn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mHoverPart <> 3 Then
        mHoverPart = 3
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        mIncBtn.BackColor = ShibaUI_SecHoverColor()
        mIncBtn.ForeColor = CLR_PRIMARY
    End If
End Sub

Private Sub mIncBtn_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim sc As Long: sc = mScroll.SmallChange: If sc = 0 Then sc = 1
    StepBy sc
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
