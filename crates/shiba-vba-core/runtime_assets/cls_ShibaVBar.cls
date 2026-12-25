VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaVBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 细圆角垂直滚动条（列表视图 / 列表框 / 多行文本框共用）
' 平时是一条细滑块，鼠标移上去变粗，拖动时变橙；点空白处翻一页。
' 滚动时调用 owner.OnBarScroll(newTop)，newTop 从 0 开始。
' =============================================================================

Private WithEvents mHit As MSForms.Label
Private mPic As MSForms.Label
Private mOwner As Object
Private mSurface As Long
Private mTotal As Long
Private mPage As Long
Private mTop As Long
Private mHot As Boolean
Private mDrag As Boolean
Private mGrab As Single
Private mShown As Boolean

Public Sub Attach(ByVal owner As Object, ByVal ctrls As Object, ByVal key As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal surface As Long)
    On Error Resume Next
    Set mOwner = owner
    mSurface = surface
    Set mPic = ShibaDraw_Layer(ctrls, key & "_sbp", l, t, w, h, False)
    mPic.BackStyle = fmBackStyleOpaque
    Set mHit = ShibaDraw_Layer(ctrls, key & "_sbh", l, t, w, h, False)
    On Error GoTo 0
End Sub

Public Property Get Shown() As Boolean
    Shown = mShown
End Property

Public Sub SetSurface(ByVal clr As Long)
    mSurface = clr
    Paint
End Sub

Public Sub Move(ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    On Error Resume Next
    mPic.Move l, t, w, h
    mHit.Move l, t, w, h
    Paint
    On Error GoTo 0
End Sub

' total 行里每屏 page 行、当前第一行是 topIdx；放得下时自动隐藏
Public Sub Update(ByVal total As Long, ByVal page As Long, ByVal topIdx As Long, Optional ByVal allow As Boolean = True)
    On Error Resume Next
    If page < 1 Then page = 1
    mTotal = total: mPage = page: mTop = topIdx
    mShown = allow And total > page
    If mPic.Visible <> mShown Then mPic.Visible = mShown: mHit.Visible = mShown
    If mShown Then Paint
    On Error GoTo 0
End Sub

Private Function ThumbLen() As Single
    ThumbLen = mHit.Height * mPage / mTotal
    If ThumbLen < 18 Then ThumbLen = 18
    If ThumbLen > mHit.Height Then ThumbLen = mHit.Height
End Function

Private Function ThumbTop() As Single
    Dim n As Long
    n = mTotal - mPage
    If n > 0 Then ThumbTop = (mHit.Height - ThumbLen()) * mTop / n
    If ThumbTop < 0 Then ThumbTop = 0
    If ThumbTop > mHit.Height - ThumbLen() Then ThumbTop = mHit.Height - ThumbLen()
End Function

Private Sub Paint()
    On Error Resume Next
    If Not mShown Then Exit Sub
    Dim w As Single, h As Single, tw As Single, clr As Long
    w = mHit.Width: h = mHit.Height
    tw = IIf(mHot Or mDrag, 6!, 3.75!)
    If tw > w Then tw = w
    If mDrag Then
        clr = CLR_PRIMARY
    ElseIf mHot Then
        clr = ShibaDraw_Mix(ShibaUI_ThumbColor(), ShibaUI_FgColor(), 0.25!)
    Else
        clr = ShibaUI_ThumbColor()
    End If
    If ShibaDraw_Begin("", w, h, mSurface) Then
        If mHot Or mDrag Then ShibaDraw_Box w - tw - 0.75!, 0, tw, h, 99, ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.06!)
        ShibaDraw_Box w - tw - 0.75!, ThumbTop(), tw, ThumbLen(), 99, clr
        ShibaDraw_Show mPic, mSurface
    Else
        ' 没有圆角绘制能力时用纯色滑块
        mPic.BackColor = clr
        mPic.Move mHit.Left + w - tw - 0.75!, mHit.Top + ThumbTop(), tw, ThumbLen()
    End If
    On Error GoTo 0
End Sub

Private Sub GoToY(ByVal y As Single)
    On Error Resume Next
    Dim span As Single, n As Long
    span = mHit.Height - ThumbLen()
    If span <= 0 Then Exit Sub
    n = CLng((mTotal - mPage) * (y / span))
    SetTop n
    On Error GoTo 0
End Sub

Private Sub SetTop(ByVal n As Long)
    On Error Resume Next
    If n > mTotal - mPage Then n = mTotal - mPage
    If n < 0 Then n = 0
    If n = mTop Then Exit Sub
    mTop = n
    Paint
    mOwner.OnBarScroll n
    On Error GoTo 0
End Sub

Public Sub ResetHover()
    If mHot And Not mDrag Then
        mHot = False
        Paint
    End If
End Sub

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDrag And (Button And 1) <> 0 Then
        GoToY Y - mGrab
    ElseIf mDrag Then
        mDrag = False
        Paint
    ElseIf Not mHot Then
        On Error Resume Next ' 多行文本框没有行悬停，不实现这个回调
        mOwner.OnBarHover
        On Error GoTo 0
        mHot = True
        Paint
    End If
End Sub

Private Sub mHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim t As Single
    t = ThumbTop()
    If Y >= t And Y <= t + ThumbLen() Then
        mGrab = Y - t
        mDrag = True
        Paint
    ElseIf Y < t Then
        SetTop mTop - mPage
    Else
        SetTop mTop + mPage
    End If
End Sub

Private Sub mHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDrag = False
    Paint
End Sub

Private Sub Class_Terminate()
    Set mHit = Nothing
    Set mPic = Nothing
    Set mOwner = Nothing
End Sub
