VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' TextBox / ComboBox 的自绘外观：圆角底框 + 悬停 / 输入中的橙色边框。
' 原生控件去掉边框后缩进到底框里，单行文字垂直居中；禁用时改画浅色文字（原生会画成重影）。
' 下拉框右侧自绘箭头；多行文本框的立体滚动条换成细滚动条。
' 紧挨着的微调按钮会并进同一个底框（Absorb）。
' =============================================================================

Private WithEvents mTxt As MSForms.TextBox
Private WithEvents mCbo As MSForms.ComboBox
Private WithEvents mDrop As MSForms.Label
Private mCtl As Object
Private mHost As cls_ShibaFormHost
Private mBox As MSForms.Label
Private mGhost As MSForms.Label       ' 禁用时代替原生文字
Private mBar As cls_ShibaVBar
Private mSurface As Long
Private mHot As Boolean
Private mFocus As Boolean
Private mWasOn As Boolean
Private mL As Single, mT As Single, mW As Single, mH As Single      ' 底框
Private mIL As Single, mIT As Single, mIW As Single, mIH As Single  ' 原生控件缩进后的位置
Private mPad As Single
Private mExtraR As Single             ' 并进来的微调按钮宽度

Private Const DROP_W As Single = 16!
Private Const BAR_W As Single = 9!
Private Const DROP_MIN_W As Single = 36!

Public Sub AttachTextBox(ByVal txt As MSForms.TextBox, ByVal host As cls_ShibaFormHost)
    Set mTxt = txt
    Setup txt, host
End Sub

Public Sub AttachComboBox(ByVal cbo As MSForms.ComboBox, ByVal host As cls_ShibaFormHost)
    Set mCbo = cbo
    Setup cbo, host
End Sub

Private Function Multi() As Boolean
    On Error Resume Next
    If Not mTxt Is Nothing Then Multi = mTxt.MultiLine Or mH > mTxt.Font.Size * 3.2!
End Function

Private Sub Setup(ByVal ctl As Object, ByVal host As cls_ShibaFormHost)
    On Error Resume Next
    Dim cs As Object, need As Single
    Set mCtl = ctl
    Set mHost = host
    mL = ctl.Left: mT = ctl.Top: mW = ctl.Width: mH = ctl.Height
    mWasOn = ctl.Enabled
    If Not Multi() Then
        ' 框太矮时文字会被切掉下半截，向上下各长一点
        need = ctl.Font.Size * 1.34! + 3.75!
        If mH < need And need - mH < 6 Then mT = ShibaDraw_Snap(mT - (need - mH) / 2!): mH = ShibaDraw_Snap(need)
    End If
    ctl.SelectionMargin = False ' 去掉左侧一大块空白
    Set cs = ctl.Parent.Controls
    Set mBox = ShibaDraw_Layer(cs, "__sbinb_" & ctl.Name, mL, mT, mW, mH, ctl.Visible)
    If mBox Is Nothing Then Exit Sub
    If Not mCbo Is Nothing Then
        If mW >= DROP_MIN_W Then
            mCbo.ShowDropButtonWhen = fmShowDropButtonWhenNever
            If Val(mCbo.ListWidth) = 0 Then mCbo.ListWidth = mW
            Set mDrop = ShibaDraw_Layer(cs, "__sbind_" & ctl.Name, mL + mW - DROP_W, mT, DROP_W, mH, ctl.Visible)
            If Len(ctl.ControlTipText) > 0 Then mDrop.ControlTipText = ctl.ControlTipText
        End If
    End If
    ctl.SpecialEffect = fmSpecialEffectFlat
    ctl.BorderStyle = fmBorderStyleNone
    PlaceInner
    ctl.ZOrder 0
    If Not mDrop Is Nothing Then mDrop.ZOrder 0
    On Error GoTo 0
End Sub

' 原生控件在底框里的位置：单行垂直居中，多行四周留白
Private Sub PlaceInner()
    On Error Resume Next
    Dim lh As Single, r As Single
    r = 3!
    If Not mDrop Is Nothing Then r = DROP_W
    If mPad > 0 Then r = mPad
    If Multi() Then
        mIL = mL + 3!: mIT = mT + 3!: mIW = mW - 6!: mIH = mH - 6!
        If mTxt.ScrollBars <> fmScrollBarsNone Or mTxt.MultiLine Then
            mTxt.ScrollBars = fmScrollBarsNone
            mIW = mIW - BAR_W
            If mBar Is Nothing Then
                Set mBar = New cls_ShibaVBar
                mBar.Attach Me, mCtl.Parent.Controls, "__sbinv_" & mCtl.Name, mL + mW - BAR_W - 1.5!, mT + 3!, BAR_W, mH - 6!, ShibaUI_CardColor()
            End If
        End If
    Else
        lh = mCtl.Font.Size * 1.34! + 2.25!
        If lh > mH - 1.5! Then lh = mH - 1.5!
        mIL = mL + 4.5!: mIW = mW - 4.5! - r: mIH = ShibaDraw_Snap(lh)
        mIT = ShibaDraw_Snap(mT + (mH - mIH) / 2!)
    End If
    mCtl.Move mIL, mIT, mIW, mIH
    mIL = mCtl.Left: mIT = mCtl.Top: mIW = mCtl.Width: mIH = mCtl.Height
    On Error GoTo 0
End Sub

Public Property Get BoxRight() As Single
    BoxRight = mL + mW
End Property
Public Property Get BoxTop() As Single
    BoxTop = mT
End Property
Public Property Get BoxHeight() As Single
    BoxHeight = mH
End Property
Public Property Get Owner() As Object
    Set Owner = mCtl
End Property

' 把右边紧挨着的微调按钮并进底框
Public Sub Absorb(ByVal w As Single, ByVal spinLeft As Single)
    mExtraR = w
    If mL + mW > spinLeft - 1.5! Then
        mPad = mL + mW - spinLeft + 1.5! ' 微调按钮压在输入框里面时，文字区让开
        PlaceInner
    End If
End Sub

Public Sub Repaint()
    On Error Resume Next
    If mBox Is Nothing Then Exit Sub
    mSurface = mHost.SurfaceBehind(mBox)
    Paint
    On Error GoTo 0
End Sub

' 原生控件的显示、可用状态或位置被代码改过时跟上
Public Sub Sync()
    On Error Resume Next
    If mBox Is Nothing Then Exit Sub
    Dim v As Boolean, dirty As Boolean
    v = mCtl.Visible
    If mBox.Visible <> v Then
        mBox.Visible = v
        If Not mDrop Is Nothing Then mDrop.Visible = v
    End If
    If mCtl.Left <> mIL Or mCtl.Top <> mIT Or mCtl.Width <> mIW Or mCtl.Height <> mIH Then
        mL = mL + mCtl.Left - mIL: mT = mT + mCtl.Top - mIT
        mW = mW + mCtl.Width - mIW: mH = mH + mCtl.Height - mIH
        PlaceInner
        If Not mDrop Is Nothing Then mDrop.Move mL + mW - DROP_W, mT, DROP_W, mH
        If Not mBar Is Nothing Then mBar.Move mL + mW - BAR_W - 1.5!, mT + 3!, BAR_W, mH - 6!
        dirty = True
    End If
    If mCtl.Enabled <> mWasOn Then mWasOn = mCtl.Enabled: dirty = True
    If mFocus Then If mHost.FocusName(mCtl) <> mCtl.Name Then mFocus = False: dirty = True
    If dirty Or Not mGhost Is Nothing Then Paint
    UpdateBar
    On Error GoTo 0
End Sub

Private Sub Paint()
    On Error Resume Next
    If mBox Is Nothing Then Exit Sub
    If Not mHost.Ready Then Exit Sub
    Dim fill As Long, bdr As Long, w As Single, act As Boolean
    act = mCtl.Enabled
    w = mW + mExtraR
    fill = IIf(act, ShibaUI_CardColor(), ShibaDraw_Mix(ShibaUI_CardColor(), ShibaUI_FgColor(), 0.05!))
    bdr = IIf(act And (mHot Or mFocus), CLR_PRIMARY, ShibaUI_InputBorderColor())
    mBox.Move mL, mT, w, mH
    If ShibaDraw_Begin("I" & fill & "," & bdr & "," & (Not mDrop Is Nothing) & (mHot Or mFocus) & act, w, mH, mSurface) Then
        ShibaDraw_Box 0, 0, w, mH, 4, fill, bdr
        If Not mDrop Is Nothing Then ShibaDraw_Chevron mW - DROP_W / 2! - 1!, mH / 2!, 3!, 2, IIf(act And (mHot Or mFocus), CLR_PRIMARY, ShibaUI_MutedColor())
        ShibaDraw_Show mBox, mSurface
    Else
        mBox.BackStyle = fmBackStyleOpaque: mBox.BackColor = fill
        mBox.BorderStyle = fmBorderStyleSingle: mBox.BorderColor = bdr
        If Not mDrop Is Nothing Then
            mDrop.Caption = ChrW(&H25BE): mDrop.TextAlign = fmTextAlignCenter
            mDrop.ForeColor = ShibaUI_MutedColor()
        End If
    End If
    If mCtl.BackColor <> fill Then mCtl.BackColor = fill
    PaintGhost fill
    On Error GoTo 0
End Sub

' 禁用的 TextBox / ComboBox 会把文字画成浮雕重影，盖一个普通标签显示同样的文字
Private Sub PaintGhost(ByVal fill As Long)
    On Error Resume Next
    If mCtl.Enabled Then
        If Not mGhost Is Nothing Then mGhost.Visible = False
        Exit Sub
    End If
    If mGhost Is Nothing Then
        Set mGhost = ShibaDraw_Layer(mCtl.Parent.Controls, "__sbing_" & mCtl.Name, mIL, mIT, mIW, mIH, True)
        mGhost.BackStyle = fmBackStyleOpaque
        mGhost.Font.Name = mCtl.Font.Name
        mGhost.Font.Size = mCtl.Font.Size
        mGhost.Font.Bold = mCtl.Font.Bold
        mGhost.TextAlign = mCtl.TextAlign
        mGhost.WordWrap = Multi()
    End If
    mGhost.Move mIL + 1.5!, mIT, mIW - 3!, mIH
    mGhost.BackColor = fill
    mGhost.ForeColor = ShibaDraw_Mix(fill, ShibaUI_FgColor(), 0.45!)
    If mGhost.Caption <> mCtl.Text Then mGhost.Caption = mCtl.Text
    mGhost.Visible = mCtl.Visible
    On Error GoTo 0
End Sub

' ---- 多行文本框的细滚动条 ----

Private Sub UpdateBar()
    On Error Resume Next
    If mBar Is Nothing Then Exit Sub
    Dim page As Long, n As Long, cur As Long
    page = Int(mIH / (mTxt.Font.Size * 1.34!))
    n = mTxt.LineCount
    cur = mTxt.CurLine
    cur = cur - page + 1
    If cur < 0 Then cur = 0
    mBar.Update n, page, cur, mTxt.Visible
    On Error GoTo 0
End Sub

Public Sub OnBarScroll(ByVal newTop As Long)
    On Error Resume Next
    Dim page As Long, tgt As Long
    page = Int(mIH / (mTxt.Font.Size * 1.34!))
    mTxt.SetFocus
    tgt = newTop
    If newTop > mTxt.CurLine - page Then tgt = newTop + page - 1
    If tgt > mTxt.LineCount - 1 Then tgt = mTxt.LineCount - 1
    mTxt.CurLine = tgt
    On Error GoTo 0
End Sub

' ---- 状态 ----

Public Sub ApplyNormal()
    On Error Resume Next
    mHot = False
    If mFocus Then mFocus = (mHost.FocusName(mCtl) = mCtl.Name)
    Paint
    If Not mBar Is Nothing Then mBar.ResetHover
    On Error GoTo 0
End Sub

Private Sub ApplyHover()
    On Error Resume Next
    If mHot Or Not mCtl.Enabled Then Exit Sub
    mHot = True
    If Not mHost Is Nothing Then mHost.SetActiveHover Me
    Paint
    On Error GoTo 0
End Sub

Private Sub GotInput()
    On Error Resume Next
    If Not mFocus Then
        mFocus = True
        mHost.SetFocusInput Me
        Paint
    End If
    UpdateBar
    On Error GoTo 0
End Sub

' 由窗体管理器在焦点转到别的输入框时调用
Public Sub LostInput()
    mFocus = False
    Paint
End Sub

Private Sub OpenDropDown()
    On Error Resume Next
    If mCbo Is Nothing Then Exit Sub
    If Not mCbo.Enabled Then Exit Sub
    mCbo.SetFocus
    GotInput
    mCbo.DropDown
    On Error GoTo 0
End Sub

Private Sub mTxt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mTxt_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    GotInput
End Sub

Private Sub mTxt_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    GotInput
End Sub

Private Sub mTxt_Change()
    On Error Resume Next
    If Not mCtl.Enabled Then Paint
    UpdateBar
    On Error GoTo 0
End Sub

Private Sub mCbo_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mCbo_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    GotInput
End Sub

Private Sub mCbo_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    GotInput
End Sub

Private Sub mCbo_Change()
    On Error Resume Next
    If Not mCtl.Enabled Then Paint
    On Error GoTo 0
End Sub

Private Sub mDrop_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mDrop_Click()
    OpenDropDown
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mTxt = Nothing
    Set mCbo = Nothing
    Set mDrop = Nothing
    Set mBar = Nothing
    Set mGhost = Nothing
    Set mBox = Nothing
    Set mCtl = Nothing
    Set mHost = Nothing
End Sub
