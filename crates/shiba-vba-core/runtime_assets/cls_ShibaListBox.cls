VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' ListBox 的自绘外观：圆角边框、扁平行、圆角勾选框 / 单选点、细滚动条。
' 原生 ListBox 移到可视区外继续保存数据，AddItem / Selected / ListIndex 等代码照常使用；
' 只用 Label 绘制：在嵌套 Frame 里动态添加 Frame 会让 MSForms 报「对象已断开」并在关闭窗体时崩溃。
' 代码改过列表后，鼠标划过窗体或调用 ShibaUI_SyncSkins 时外观自动跟上。
' =============================================================================

Private WithEvents mLb As MSForms.ListBox
Private WithEvents mHit As MSForms.Label
Private mFra As MSForms.Label      ' 圆角底板
Private mCs As Object              ' 所在容器的 Controls
Private mAll As Collection         ' 全部行内标签
Private mPre As String
Private mL As Single, mT As Single, mW As Single, mH As Single
Private mBar As cls_ShibaVBar
Private mHost As cls_ShibaFormHost
Private mBg As Collection          ' 每个可见行的底板
Private mMark As Collection        ' 每个可见行的勾选图
Private mTxt As Collection         ' 可见行 x 列 的文字，顺序：行优先
Private mRows As Long
Private mCols As Long
Private mRowH As Single
Private mTop As Long
Private mHover As Long             ' 悬停的数据行，-1 表示没有
Private mSig As String
Private mSurface As Long

Private Const BAR_W As Single = 9!

Public Sub Attach(ByVal lb As MSForms.ListBox, ByVal host As cls_ShibaFormHost)
    On Error GoTo bad
    Set mLb = lb
    Set mHost = host
    mHover = -1
    mL = lb.Left: mT = lb.Top: mW = lb.Width: mH = lb.Height
    mPre = "__sblst_" & lb.Name
    Set mCs = lb.Parent.Controls
    Set mAll = New Collection
    Set mFra = ShibaDraw_Layer(mCs, mPre, mL, mT, mW, mH, lb.Visible)
    If mFra Is Nothing Then Exit Sub
    Set mBar = New cls_ShibaVBar
    lb.TabStop = False
    lb.Left = -2000
    Exit Sub
bad:
    Set mFra = Nothing
End Sub

Public Sub Repaint()
    On Error Resume Next
    If mFra Is Nothing Then Exit Sub
    mSurface = mHost.SurfaceBehind(mFra)
    ShibaDraw_Plate mFra, ShibaUI_CardColor(), ShibaUI_InputBorderColor(), mSurface
    mSig = ""
    Sync
    On Error GoTo 0
End Sub

Private Function HasMarks() As Boolean
    On Error Resume Next
    HasMarks = (mLb.ListStyle = fmListStyleOption)
End Function

' 按当前列数、字号建立行
Private Sub BuildRows()
    On Error Resume Next
    Dim i As Long, c As Long, x As Single, w As Single, l As MSForms.Label, cw() As Single, y As Single, tw As Single
    For Each l In mAll
        mCs.Remove l.Name
    Next l
    Set mAll = New Collection
    Set mBg = New Collection: Set mMark = New Collection: Set mTxt = New Collection
    mCols = mLb.ColumnCount
    If mCols < 1 Then mCols = 1
    If mCols > 8 Then mCols = 8
    mRowH = ShibaDraw_Snap(mLb.Font.Size * 1.33! + 6!)
    mRows = Int((mH - 6!) / mRowH)
    If mRows < 1 Then mRows = 1
    w = mW - 6!
    x = IIf(HasMarks(), 21!, 6!)
    cw = ColWidths(w - x - BAR_W)
    For i = 0 To mRows - 1
        y = mT + 3! + i * mRowH
        Set l = AddCell("bg" & i, mL + 3!, y, w, mRowH)
        l.BackStyle = fmBackStyleOpaque
        mBg.Add l
        Set l = AddCell("mk" & i, mL + 7.5!, ShibaDraw_Snap(y + (mRowH - 10.5!) / 2!), 10.5!, 10.5!)
        mMark.Add l
        tw = mL + 3! + x
        For c = 1 To mCols
            Set l = AddCell("t" & i & "_" & c, tw, y + 2.6!, cw(c), mRowH - 3!)
            l.WordWrap = False
            l.Font.Name = mLb.Font.Name
            l.Font.Size = mLb.Font.Size
            l.TextAlign = mLb.TextAlign
            mTxt.Add l
            tw = tw + cw(c)
        Next c
    Next i
    Set mHit = AddCell("hit", mL, mT, mW - BAR_W - 1.5!, mH)
    If Len(mLb.ControlTipText) > 0 Then mHit.ControlTipText = mLb.ControlTipText
    mBar.Attach Me, mCs, mPre & "_vb", mL + mW - BAR_W - 1.5!, mT + 4.5!, BAR_W, mH - 9!, ShibaUI_CardColor()
    On Error GoTo 0
End Sub

Private Function AddCell(ByVal key As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As MSForms.Label
    Set AddCell = ShibaDraw_Layer(mCs, mPre & "_" & key, l, t, w, h, True)
    mAll.Add AddCell
End Function

' ColumnWidths 形如 "120 pt;80 pt"；没写的列平分剩余宽度
Private Function ColWidths(ByVal total As Single) As Single()
    On Error Resume Next
    Dim a() As String, r() As Single, i As Long, used As Single, blank As Long
    ReDim r(1 To mCols)
    a = Split(mLb.ColumnWidths, ";")
    For i = 1 To mCols
        r(i) = -1
        If i - 1 <= UBound(a) Then If Len(Trim$(a(i - 1))) > 0 Then r(i) = Val(a(i - 1))
        If r(i) < 0 Then blank = blank + 1 Else used = used + r(i)
    Next i
    For i = 1 To mCols
        If r(i) < 0 Then r(i) = IIf(total - used > blank * 20, (total - used) / blank, 20!)
    Next i
    If blank = 0 And r(mCols) > 0 And used < total Then r(mCols) = r(mCols) + total - used
    ColWidths = r
End Function

' 跟随原生控件的数据、选中、显示状态
Public Sub Sync()
    On Error Resume Next
    If mFra Is Nothing Then Exit Sub
    Dim s As String, l As MSForms.Label
    If mFra.Visible <> mLb.Visible Then
        mFra.Visible = mLb.Visible
        For Each l In mAll
            l.Visible = mLb.Visible
        Next l
    End If
    If Not mLb.Visible Then
        mBar.Update 0, 1, 0
        Exit Sub
    End If
    s = mLb.ColumnCount & "|" & mLb.ColumnWidths & "|" & mLb.ListStyle & "|" & mLb.Font.Size
    If s <> mSig Then
        BuildRows
        mSig = s
    End If
    Render
    On Error GoTo 0
End Sub

Private Function IsSel(ByVal idx As Long) As Boolean
    On Error Resume Next
    If mLb.MultiSelect = fmMultiSelectSingle Then IsSel = (mLb.ListIndex = idx) Else IsSel = mLb.Selected(idx)
End Function

Private Sub Render()
    On Error Resume Next
    Dim n As Long, i As Long, c As Long, idx As Long, sel As Boolean, l As MSForms.Label, bg As Long, fg As Long, v As Variant
    n = mLb.ListCount
    If mTop > n - mRows Then mTop = n - mRows
    If mTop < 0 Then mTop = 0
    For i = 0 To mRows - 1
        idx = mTop + i
        sel = False
        If idx < n Then sel = IsSel(idx)
        fg = IIf(mLb.Enabled, ShibaUI_FgColor(), ShibaUI_MutedColor())
        If idx >= n Then
            bg = -1
        ElseIf sel Then
            bg = ShibaUI_SecHoverColor(): fg = ShibaUI_AccentTextColor()
        ElseIf idx = mHover Then
            bg = ShibaUI_RowHoverColor()
        Else
            bg = -1
        End If
        If bg < 0 Then
            Set mBg(i + 1).Picture = Nothing
            mBg(i + 1).BackColor = ShibaUI_CardColor()
        Else
            ShibaDraw_Plate mBg(i + 1), bg, -1, ShibaUI_CardColor(), 3!
        End If
        If HasMarks() Then
            If idx < n Then
                ShibaDraw_Mark mMark(i + 1), (mLb.MultiSelect = fmMultiSelectSingle), sel, mLb.Enabled, (idx = mHover), IIf(bg < 0, ShibaUI_CardColor(), bg)
            End If
            mMark(i + 1).Visible = (idx < n)
        End If
        For c = 1 To mCols
            Set l = mTxt(i * mCols + c)
            v = ""
            If idx < n Then v = mLb.List(idx, c - 1)
            If IsNull(v) Then v = ""
            If l.Caption <> CStr(v) Then l.Caption = CStr(v)
            If l.ForeColor <> fg Then l.ForeColor = fg
        Next c
    Next i
    mBar.Update n, mRows, mTop
    On Error GoTo 0
End Sub

Public Sub OnBarScroll(ByVal newTop As Long)
    mTop = newTop
    Render
End Sub

Public Sub OnBarHover()
    If mHover <> -1 Then mHover = -1: Render
End Sub

Public Sub ApplyNormal()
    If mHover <> -1 Then
        mHover = -1
        Render
    End If
    If Not mBar Is Nothing Then mBar.ResetHover
End Sub

Private Function RowAt(ByVal y As Single) As Long
    RowAt = -1
    If y < 3 Or mRowH <= 0 Then Exit Function
    RowAt = mTop + Int((y - 3!) / mRowH)
    If RowAt >= mTop + mRows Or RowAt >= mLb.ListCount Then RowAt = -1
End Function

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Dim r As Long
    If Not mLb.Enabled Then Exit Sub
    mBar.ResetHover
    r = RowAt(Y)
    If r = mHover Then Exit Sub
    mHover = r
    mHost.SetActiveHover Me
    Render
    On Error GoTo 0
End Sub

Private Sub mHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    Dim r As Long, i As Long
    If Button <> 1 Or Not mLb.Enabled Then Exit Sub
    r = RowAt(Y)
    If r < 0 Then r = mHover ' 坐标无效时用鼠标刚经过的那一行
    If r < 0 Then Exit Sub
    If mLb.MultiSelect = fmMultiSelectSingle Then
        mLb.SetFocus
        mLb.ListIndex = r
    ElseIf mLb.MultiSelect = fmMultiSelectExtended And (Shift And 2) = 0 Then
        For i = 0 To mLb.ListCount - 1
            If i <> r And mLb.Selected(i) Then mLb.Selected(i) = False
        Next i
        mLb.Selected(r) = True
    Else
        mLb.Selected(r) = Not mLb.Selected(r)
    End If
    If mLb.MultiSelect <> fmMultiSelectSingle Then mLb.SetFocus ' 让方向键继续由原生控件处理
    Render
    On Error GoTo 0
End Sub

Private Sub mHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If mLb.MultiSelect <> fmMultiSelectSingle And HasMarks() Then Exit Sub
    ShibaUI_FireEvent mLb, "DblClick"
End Sub

Private Sub mLb_Change()
    On Error Resume Next
    Dim i As Long
    If mBg Is Nothing Then Exit Sub
    i = mLb.ListIndex
    If mLb.MultiSelect = fmMultiSelectSingle And i >= 0 Then
        If i < mTop Then mTop = i
        If i >= mTop + mRows Then mTop = i - mRows + 1
        Render
    End If
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mHit = Nothing
    Set mBar = Nothing
    Set mBg = Nothing
    Set mMark = Nothing
    Set mTxt = Nothing
    Set mAll = Nothing
    Set mCs = Nothing
    Set mFra = Nothing
    Set mLb = Nothing
    Set mHost = Nothing
End Sub
