VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaCheck"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' CheckBox / OptionButton 的自绘外观：圆角勾选框 / 单选圆点 + 自排文字。
' 原生控件留在原位承担数据、键盘和分组互斥，上面盖一层同底色的面板；
' 文字由自己排版：放不下时先向右占用空白，再缩小字号，不会再折行后被截掉。
' =============================================================================

Private WithEvents mChk As MSForms.CheckBox
Private WithEvents mOpt As MSForms.OptionButton
Private WithEvents mHit As MSForms.Label
Private mCtl As Object
Private mHost As cls_ShibaFormHost
Private mCover As MSForms.Label
Private mMark As MSForms.Label
Private mTxt As MSForms.Label
Private mSurface As Long
Private mHot As Boolean
Private mFitCap As String
Private mFitW As Single
Private mState As String
Private mCap As Single             ' 与同一行其他选项统一的字号上限

Private Const MARK As Single = 10.5!   ' 标记边长（磅）
Private Const GAP As Single = 4.5!     ' 标记到文字的距离

Public Sub Attach(ByVal ctl As Object, ByVal host As cls_ShibaFormHost)
    On Error Resume Next
    If ctl.Alignment = 0 Then Exit Sub ' 标记在文字右侧的少见布局保持原生
    Dim cs As Object
    Set cs = ctl.Parent.Controls
    Set mCover = ShibaDraw_Layer(cs, "__sbckc_" & ctl.Name, ctl.Left, ctl.Top, ctl.Width, ctl.Height, ctl.Visible)
    If mCover Is Nothing Then Exit Sub
    Set mCtl = ctl
    Set mHost = host
    If TypeName(ctl) = "CheckBox" Then Set mChk = ctl Else Set mOpt = ctl
    mCover.BackStyle = fmBackStyleOpaque
    Set mMark = ShibaDraw_Layer(cs, "__sbckm_" & ctl.Name, ctl.Left, ctl.Top, MARK, MARK, ctl.Visible)
    Set mTxt = ShibaDraw_Layer(cs, "__sbckt_" & ctl.Name, ctl.Left, ctl.Top, ctl.Width, ctl.Height, ctl.Visible)
    mTxt.WordWrap = False
    Set mHit = ShibaDraw_Layer(cs, "__sbckh_" & ctl.Name, ctl.Left, ctl.Top, ctl.Width, ctl.Height, ctl.Visible)
    If Len(ctl.ControlTipText) > 0 Then mHit.ControlTipText = ctl.ControlTipText
    On Error GoTo 0
End Sub

Public Sub Repaint()
    On Error Resume Next
    If mCtl Is Nothing Then Exit Sub
    mSurface = mHost.SurfaceBehind(mCtl)
    mState = ""
    Sync
    On Error GoTo 0
End Sub

' 文字、位置、显示、选中、可用状态全部跟随原控件
Public Sub Sync()
    On Error Resume Next
    If mCtl Is Nothing Then Exit Sub
    Dim s As String, isOn As Boolean, vis As Boolean
    vis = mCtl.Visible
    If mCover.Visible <> vis Then
        mCover.Visible = vis: mMark.Visible = vis: mTxt.Visible = vis: mHit.Visible = vis
    End If
    If Not vis Then Exit Sub
    If Not IsNull(mCtl.Value) Then isOn = CBool(mCtl.Value)
    s = isOn & mCtl.Enabled & mHot & "|" & mCtl.Left & "," & mCtl.Top & "," & mCtl.Width & "|" & mCtl.Caption
    If s = mState Then Exit Sub
    mState = s
    mCover.BackColor = mSurface
    PlaceCover
    mMark.Move mCtl.Left + 0.75!, ShibaDraw_Snap(mCtl.Top + (mCtl.Height - MARK) / 2!), MARK, MARK
    ShibaDraw_Mark mMark, Not mOpt Is Nothing, isOn, mCtl.Enabled, mHot, mSurface
    FitText
    mTxt.ForeColor = IIf(mCtl.Enabled, mCtl.ForeColor, ShibaDraw_Mix(mSurface, ShibaUI_FgColor(), 0.4!))
    mHit.Move mCtl.Left, mCtl.Top, IIf(mTxt.Left + mTxt.Width - mCtl.Left > mCtl.Width, mTxt.Left + mTxt.Width - mCtl.Left, mCtl.Width), mCtl.Height
    On Error GoTo 0
End Sub

' 盖住原生控件，但不压到所在分组的边框线
Private Sub PlaceCover()
    On Error Resume Next
    Dim l As Single, t As Single, r As Single, b As Single, iw As Single, ih As Single
    l = mCtl.Left: t = mCtl.Top: r = l + mCtl.Width: b = t + mCtl.Height
    If TypeName(mCtl.Parent) = "Frame" Then
        iw = mCtl.Parent.InsideWidth - 1.5!: ih = mCtl.Parent.InsideHeight - 2.25!
        If l < 1.5! Then l = 1.5!
        If t < 1.5! Then t = 1.5!
        If iw > 0 And r > iw Then r = iw
        If ih > 0 And b > ih Then b = ih
    End If
    mCover.Move l, t, r - l, b - t
End Sub

Private Sub FitText()
    On Error Resume Next
    Dim need As Single, room As Single, sz As Single, l As Single, h As Single
    l = mCtl.Left + 0.75! + MARK + GAP
    If mCtl.Caption <> mFitCap Or mFitW <> mCtl.Width + mCtl.Left * 7! Then
        mFitCap = mCtl.Caption
        mFitW = mCtl.Width + mCtl.Left * 7!
        room = RoomRight() - l
        ' 原生控件比可用空间宽时会压住右边的控件，先收窄
        If mCtl.Width > l + room - mCtl.Left Then
            mCtl.Width = l + room - mCtl.Left
            mFitW = mCtl.Width + mCtl.Left * 7!
            PlaceCover
        End If
        mTxt.AutoSize = False
        mTxt.Caption = mFitCap
        mTxt.Font.Name = mCtl.Font.Name
        mTxt.Font.Bold = mCtl.Font.Bold
        sz = mCtl.Font.Size
        If mCap > 0 And mCap < sz Then sz = mCap
        Do
            mTxt.Font.Size = sz
            mTxt.Width = 1000
            mTxt.AutoSize = True
            need = mTxt.Width
            h = mTxt.Height
            mTxt.AutoSize = False
            If need <= room Or sz <= 7 Then Exit Do
            sz = sz - 0.5!
        Loop
        mTxt.Width = IIf(need < room, need + 1!, room)
        mTxt.Height = h
        If need > room And Len(mCtl.ControlTipText) = 0 Then mHit.ControlTipText = mFitCap
    End If
    mTxt.Left = l
    mTxt.Top = ShibaDraw_Snap(mCtl.Top + (mCtl.Height - mTxt.Height) / 2!)
    On Error GoTo 0
End Sub

' 文字最多能写到哪个横坐标：同一行右边的下一个控件，或容器右边
Private Function RoomRight() As Single
    On Error Resume Next
    Dim p As Object, x As Object, r As Single, l As Single, t As Single, b As Single
    Set p = mCtl.Parent
    r = p.InsideWidth
    If r = 0 Then r = p.Parent.Width - 6! ' Page 没有 InsideWidth
    r = r - 2!
    l = mCtl.Left: t = mCtl.Top + 3!: b = mCtl.Top + mCtl.Height - 3!
    If l > r - 14! Then RoomRight = l + mCtl.Width: Exit Function ' 本来就在可见区域外
    For Each x In p.Controls
        If Left$(x.Name, 4) <> "__sb" And Left$(x.Name, 2) <> "sh" Then
            If x.Left > l + 14! And x.Left < r And x.Visible Then
                If x.Top < b And x.Top + x.Height > t And x.Parent Is p Then r = x.Left - 1!
            End If
        End If
    Next x
    RoomRight = r
End Function

Public Property Get Native() As Object
    Set Native = mCtl
End Property

Public Property Get TextSize() As Single
    If Not mTxt Is Nothing Then TextSize = mTxt.Font.Size
End Property

Public Sub CapSize(ByVal sz As Single)
    mCap = sz
    mFitCap = ""
    mState = ""
    Sync
End Sub

Public Sub ApplyNormal()
    mHot = False
    Sync
End Sub

Private Sub mChk_Change()
    Sync
End Sub

Private Sub mOpt_Change()
    Sync
End Sub

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If mHot Or Not mCtl.Enabled Then Exit Sub
    mHot = True
    mHost.SetActiveHover Me
    Sync
    On Error GoTo 0
End Sub

Private Sub mHit_Click()
    Dim v As Boolean
    If mCtl Is Nothing Then Exit Sub
    If Not mCtl.Enabled Then Exit Sub
    If mCtl.Locked Then Exit Sub
    On Error Resume Next
    mCtl.SetFocus
    On Error GoTo 0
    If Not mOpt Is Nothing Then
        mCtl.Value = True
    Else
        If Not IsNull(mCtl.Value) Then v = CBool(mCtl.Value)
        mCtl.Value = Not v
    End If
    Sync
End Sub

' 快速连点的第二下只有 DblClick
Private Sub mHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mHit_Click
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mChk = Nothing
    Set mOpt = Nothing
    Set mHit = Nothing
    Set mCover = Nothing
    Set mMark = Nothing
    Set mTxt = Nothing
    Set mCtl = Nothing
    Set mHost = Nothing
End Sub
