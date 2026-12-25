VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaListView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 自绘现代扁平多列表格（替代 Windows ActiveX ListView 与旧式 ListBox）
' 彻底移除原生 MSForms.ListBox：零 1995 3D 滚动条、零刺眼 WinXP 亮蓝、零列宽溢出！
' 自绘表头 + 虚拟行池 + 扁平 ☑/☐ 复选框 + 暖橙浅底选中态 + 极简扁平垂直滚动条
' 100% 兼容 MSComctlLib.ListView 常用属性/集合/事件，Windows & macOS 一致渲染。
' =============================================================================

Public Event Click()
Public Event DblClick()
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Public Event ItemClick(ByVal Item As cls_ShibaListItem)
Public Event ColumnClick(ByVal ColumnHeader As cls_ShibaColHeader)

Private mHost As MSForms.Frame
Private mHeaderBar As MSForms.Label
Private mHeaderLine As MSForms.Label
Private mHeaderLabels As Collection
Private mRows As Collection          ' Collection of cls_ShibaListRow

Private mBar As cls_ShibaVBar        ' 细圆角滚动条，仅在行数超过可见行时显示

Private mHeaders As cls_ShibaColHeaders
Private mItems As cls_ShibaListItems

Private mView As Long
Private mCheckboxes As Boolean
Private mMultiSelect As Boolean
Private mFullRowSelect As Boolean
Private mGridlines As Boolean
Private mActiveIndex As Long
Private mTopRow As Long              ' 0-based scroll offset
Private mVisibleRows As Long
Private mHoveredSlot As Long
Private mReady As Boolean

' ---- MSComctlLib 兼容扩展 ----
Private mSorted As Boolean
Private mSortKey As Long
Private mSortOrder As Long          ' 0 = lvwAscending, 1 = lvwDescending
Private mLabelEdit As Long
Private mHideSelection As Boolean
Private mHideHeaders As Boolean
Private mHdrSinks As Collection

Private Const HEADER_H As Single = 20!
Private Const ROW_H As Single = 19.5!
Private Const SCR_W As Single = 10!

Private Sub Class_Initialize()
    Set mHeaders = New cls_ShibaColHeaders
    mHeaders.InitOwner Me
    Set mItems = New cls_ShibaListItems
    mItems.InitOwner Me
    Set mHeaderLabels = New Collection
    Set mRows = New Collection
    Set mHdrSinks = New Collection
    mView = 3 ' lvwReport
    mFullRowSelect = True
    mHoveredSlot = -1
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mRows = Nothing
    Set mHeaderLabels = Nothing
    Set mBar = Nothing
    Set mHeaderBar = Nothing
    Set mHeaderLine = Nothing
    Set mHost = Nothing
    Set mHeaders = Nothing
    Set mItems = Nothing
    On Error GoTo 0
End Sub

' 设计器里填的列（Tag：...columns=名称:120,类型:80;checkboxes=True）。
' 占位的默认列不生成；代码里再调用 ColumnHeaders.Add 时以代码为准
Private Sub ApplyDesignColumns(ByVal tagText As String)
    On Error Resume Next
    Dim a() As String, c() As String, i As Long, j As Long, k As Long
    a = Split(tagText, ";")
    For i = 0 To UBound(a)
        If InStr(a(i), "|") > 0 Then a(i) = Mid$(a(i), InStr(a(i), "|") + 1)
        If LCase$(Left$(a(i), 8)) = "columns=" Then
            c = Split(Mid$(a(i), 9), ",")
            If UBound(c) = 1 Then
                If Left$(c(0), 3) = ChrW(&H5217) & "1:" And Left$(c(1), 3) = ChrW(&H5217) & "2:" Then ReDim c(0 To 0)
            End If
            For j = 0 To UBound(c)
                k = InStrRev(c(j), ":")
                If k > 1 Then mHeaders.AddDesign Left$(c(j), k - 1), Val(Mid$(c(j), k + 1)) * 0.75!
            Next j
        ElseIf LCase$(a(i)) = "checkboxes=true" Then
            mCheckboxes = True
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub Attach(ByVal hostFrame As MSForms.Frame)
    On Error Resume Next
    Set mHost = hostFrame

    With mHost
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_CardColor()
        .ScrollBars = fmScrollBarsNone
    End With

    ApplyDesignColumns hostFrame.Tag
    mReady = True
    RebuildLayout
    On Error GoTo 0
End Sub

' ---- MSComctlLib.ListView 兼容属性 ----

Public Property Get ColumnHeaders() As cls_ShibaColHeaders
    Set ColumnHeaders = mHeaders
End Property

Public Property Get ListItems() As cls_ShibaListItems
    Set ListItems = mItems
End Property

Public Property Get View() As Long
    View = mView
End Property
Public Property Let View(ByVal v As Long)
    mView = v
End Property

Public Property Get Checkboxes() As Boolean
    Checkboxes = mCheckboxes
End Property
Public Property Let Checkboxes(ByVal v As Boolean)
    If mCheckboxes <> v Then
        mCheckboxes = v
        RebuildLayout
    End If
End Property

Public Property Get MultiSelect() As Boolean
    MultiSelect = mMultiSelect
End Property
Public Property Let MultiSelect(ByVal v As Boolean)
    mMultiSelect = v
End Property

Public Property Get FullRowSelect() As Boolean
    FullRowSelect = mFullRowSelect
End Property
Public Property Let FullRowSelect(ByVal v As Boolean)
    mFullRowSelect = v
End Property

Public Property Get Gridlines() As Boolean
    Gridlines = mGridlines
End Property
Public Property Let Gridlines(ByVal v As Boolean)
    mGridlines = v
End Property

Public Property Get SelectedItem() As cls_ShibaListItem
    If mItems.Count = 0 Then Exit Property
    If mActiveIndex >= 1 And mActiveIndex <= mItems.Count Then
        Set SelectedItem = mItems.Item(mActiveIndex)
        Exit Property
    End If
    Dim i As Long
    For i = 1 To mItems.Count
        If mItems.Item(i).Selected Then
            Set SelectedItem = mItems.Item(i)
            Exit Property
        End If
    Next i
End Property

Public Property Set SelectedItem(ByVal li As cls_ShibaListItem)
    If li Is Nothing Then
        mActiveIndex = 0
        RenderVisibleRows
        Exit Property
    End If
    SetRowSelected li.Index, True
End Property

Public Property Get Visible() As Boolean
    If Not mHost Is Nothing Then Visible = mHost.Visible
End Property
Public Property Let Visible(ByVal v As Boolean)
    If Not mHost Is Nothing Then mHost.Visible = v
End Property

Public Property Get Enabled() As Boolean
    If Not mHost Is Nothing Then Enabled = mHost.Enabled
End Property
Public Property Let Enabled(ByVal v As Boolean)
    If Not mHost Is Nothing Then mHost.Enabled = v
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
        RebuildLayout
    End If
End Property

Public Property Get Height() As Single
    If Not mHost Is Nothing Then Height = mHost.Height
End Property
Public Property Let Height(ByVal v As Single)
    If Not mHost Is Nothing Then
        mHost.Height = v
        RebuildLayout
    End If
End Property

' ---- MSComctlLib 兼容扩展属性 ----

Public Property Get Sorted() As Boolean
    Sorted = mSorted
End Property
Public Property Let Sorted(ByVal v As Boolean)
    mSorted = v
    ApplySort
End Property

Public Property Get SortKey() As Long
    SortKey = mSortKey
End Property
Public Property Let SortKey(ByVal v As Long)
    mSortKey = v
    ApplySort
End Property

Public Property Get SortOrder() As Long
    SortOrder = mSortOrder
End Property
Public Property Let SortOrder(ByVal v As Long)
    mSortOrder = v
    ApplySort
End Property

Public Property Get LabelEdit() As Long
    LabelEdit = mLabelEdit
End Property
Public Property Let LabelEdit(ByVal v As Long)
    mLabelEdit = v
End Property

Public Property Get HideSelection() As Boolean
    HideSelection = mHideSelection
End Property
Public Property Let HideSelection(ByVal v As Boolean)
    mHideSelection = v
End Property

Public Property Get HideColumnHeaders() As Boolean
    HideColumnHeaders = mHideHeaders
End Property
Public Property Let HideColumnHeaders(ByVal v As Boolean)
    If mHideHeaders = v Then Exit Property
    mHideHeaders = v
    RebuildLayout
End Property

' 由 cls_ShibaHdrSink 调用：表头被点击
Public Sub OnHeaderClicked(ByVal idx As Long)
    If idx < 1 Or idx > mHeaders.Count Then Exit Sub
    RaiseEvent ColumnClick(mHeaders.Item(idx))
End Sub

Private Sub ApplySort()
    On Error Resume Next
    If Not mSorted Then Exit Sub
    If mItems.Count < 2 Then Exit Sub
    mItems.SortBy mSortKey, (mSortOrder = 1)
    ' 排序后重新定位当前选中行
    Dim i As Long
    mActiveIndex = 0
    For i = 1 To mItems.Count
        If mItems.Item(i).Selected Then mActiveIndex = i: Exit For
    Next i
    RenderVisibleRows
    On Error GoTo 0
End Sub

' ---- 布局重建与虚拟行池渲染 ----

Private Sub ClearHostControls()
    On Error Resume Next
    If mHost Is Nothing Then Exit Sub
    Set mRows = New Collection
    Set mHeaderLabels = New Collection
    Set mHdrSinks = New Collection
    Set mBar = Nothing
    Set mHeaderBar = Nothing
    Set mHeaderLine = Nothing
    Dim i As Long
    For i = mHost.Controls.Count - 1 To 0 Step -1
        mHost.Controls.Remove i
    Next i
    On Error GoTo 0
End Sub

Private Sub RebuildLayout()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub
    ClearHostControls

    Dim w As Single, h As Single
    w = mHost.InsideWidth
    h = mHost.InsideHeight
    If w < 30 Then w = mHost.Width - 2
    If h < 30 Then h = mHost.Height - 2
    If w < 30 Then w = 30
    If h < 36 Then h = 36

    ' 1. 扁平表头背景条 + 底部分割线
    Set mHeaderBar = mHost.Controls.Add("Forms.Label.1", "shlv_hdrbg", True)
    With mHeaderBar
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .Move 0, 0, w, HEADER_H
    End With
    ' 圆角边框和表头底色画在宿主 Frame 的底图里
    If Not ShibaDraw_Card(mHost, ShibaUI_CardColor(), ShibaUI_BorderColor(), ShibaUI_SurfaceBehind(mHost), 5!, IIf(mHideHeaders, 0!, HEADER_H), ShibaUI_BarColor()) Then
        mHost.BorderStyle = fmBorderStyleSingle
        mHost.BorderColor = ShibaUI_BorderColor()
        mHeaderBar.BackStyle = fmBackStyleOpaque
        mHeaderBar.BackColor = ShibaUI_BarColor()
    End If

    Set mHeaderLine = mHost.Controls.Add("Forms.Label.1", "shlv_hdrln", True)
    With mHeaderLine
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BorderColor()
        .Move 0.75!, HEADER_H, w - 1.5!, 0.75!
    End With

    ' 2. 计算自适应列宽（自动按容器宽度比例缩放，永不横向溢出！）
    Dim colCnt As Long
    colCnt = mHeaders.Count
    If colCnt < 1 Then colCnt = 1
    If colCnt > 10 Then colCnt = 10

    Dim bodyW As Single
    bodyW = w - SCR_W - 1!
    If bodyW < 30 Then bodyW = w

    Dim chkOffset As Single
    chkOffset = IIf(mCheckboxes, 22!, 7!)
    Dim availW As Single
    availW = bodyW - chkOffset - 4!
    If availW < 24 Then availW = 24

    Dim rawWidths() As Single
    ReDim rawWidths(1 To colCnt)
    Dim totalRaw As Single, i As Long
    For i = 1 To colCnt
        If i <= mHeaders.Count Then
            rawWidths(i) = mHeaders.Item(i).Width
            If rawWidths(i) < 16 Then rawWidths(i) = 16
        Else
            rawWidths(i) = availW
        End If
        totalRaw = totalRaw + rawWidths(i)
    Next i
    If totalRaw <= 0 Then totalRaw = availW

    Dim scaleRatio As Single
    scaleRatio = availW / totalRaw

    Dim colLefts() As Single, colWidths() As Single
    ReDim colLefts(1 To colCnt)
    ReDim colWidths(1 To colCnt)

    Dim curX As Single
    curX = chkOffset
    For i = 1 To colCnt
        colLefts(i) = curX
        colWidths(i) = rawWidths(i) * scaleRatio
        If colWidths(i) < 14 Then colWidths(i) = 14

        Dim hdrText As String
        If i <= mHeaders.Count Then hdrText = mHeaders.Item(i).Text Else hdrText = ""

        Dim hdrLbl As MSForms.Label
        Set hdrLbl = mHost.Controls.Add("Forms.Label.1", "shlv_h" & CStr(i), True)
        With hdrLbl
            .Caption = hdrText
            .SpecialEffect = fmSpecialEffectFlat
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleTransparent
            .ForeColor = ShibaUI_MutedColor()
            .Font.Name = ShibaUI_FontName()
            .Font.Size = 8.5
            .Font.Bold = True
            .Move curX, 4, colWidths(i), HEADER_H - 5
        End With
        FitHeader hdrLbl, colWidths(i)
        hdrLbl.Visible = Not mHideHeaders
        mHeaderLabels.Add hdrLbl
        Dim hdrSink As cls_ShibaHdrSink
        Set hdrSink = New cls_ShibaHdrSink
        hdrSink.Init Me, hdrLbl, i
        mHdrSinks.Add hdrSink
        curX = curX + colWidths(i)
    Next i

    ' 3. 构建虚拟可见行槽位（按容器高度精确计算，零 ListBox！）
    Dim bodyTop As Single, bodyH As Single
    If mHideHeaders Then
        bodyTop = 3!
        mHeaderBar.Visible = False
        mHeaderLine.Visible = False
    Else
        bodyTop = HEADER_H + 1!
    End If
    bodyTop = ShibaDraw_Snap(bodyTop)
    bodyH = h - bodyTop - 2!
    mVisibleRows = CLng(Int(bodyH / ROW_H))
    If mVisibleRows < 1 Then mVisibleRows = 1
    If mVisibleRows > 30 Then mVisibleRows = 30

    Dim r As Long, rowObj As cls_ShibaListRow
    For r = 0 To mVisibleRows - 1
        Set rowObj = New cls_ShibaListRow
        rowObj.InitSlot Me, r, mHost, bodyTop + r * ROW_H, bodyW, ROW_H, mCheckboxes, colLefts, colWidths
        mRows.Add rowObj
    Next r

    ' 4. 右侧细滚动条
    Set mBar = New cls_ShibaVBar
    mBar.Attach Me, mHost.Controls, "shlv", w - SCR_W - 0.75!, bodyTop + 1.5!, SCR_W, bodyH - 2.25!, ShibaUI_CardColor()

    RenderVisibleRows
    On Error GoTo 0
End Sub

Private Sub RenderVisibleRows()
    On Error Resume Next
    If Not mReady Or mRows Is Nothing Then Exit Sub

    Dim total As Long
    total = mItems.Count
    Dim maxTop As Long
    maxTop = total - mVisibleRows
    If maxTop < 0 Then maxTop = 0
    If mTopRow > maxTop Then mTopRow = maxTop
    If mTopRow < 0 Then mTopRow = 0

    Dim slot As Long, dataIdx As Long
    Dim rowObj As cls_ShibaListRow
    For slot = 1 To mRows.Count
        Set rowObj = mRows(slot)
        dataIdx = mTopRow + slot
        If dataIdx <= total Then
            rowObj.BindItem dataIdx, mItems.Item(dataIdx), (dataIdx = mActiveIndex)
        Else
            rowObj.BindItem 0, Nothing, False
        End If
    Next slot

    If Not mBar Is Nothing Then mBar.Update total, mVisibleRows, mTopRow
    On Error GoTo 0
End Sub

' ---- 数据变更回调 ----

Public Sub OnHeadersChanged()
    RebuildLayout
End Sub

Public Sub OnItemAdded(ByVal li As cls_ShibaListItem)
    RenderVisibleRows
End Sub

Public Sub OnItemsCleared()
    mActiveIndex = 0
    mTopRow = 0
    RenderVisibleRows
End Sub

Public Sub SyncRow(ByVal rowIdx As Long)
    RenderVisibleRows
End Sub

Public Sub SetRowSelected(ByVal rowIdx As Long, ByVal v As Boolean)
    On Error Resume Next
    If rowIdx < 1 Or rowIdx > mItems.Count Then Exit Sub
    If v Then
        If Not mMultiSelect Then
            Dim i As Long
            For i = 1 To mItems.Count
                mItems.Item(i).SyncSelectedInternal (i = rowIdx)
            Next i
        Else
            mItems.Item(rowIdx).SyncSelectedInternal True
        End If
        mActiveIndex = rowIdx
    Else
        mItems.Item(rowIdx).SyncSelectedInternal False
        If mActiveIndex = rowIdx Then mActiveIndex = 0
    End If
    RenderVisibleRows
    On Error GoTo 0
End Sub

Public Sub SetRowChecked(ByVal rowIdx As Long, ByVal v As Boolean)
    If rowIdx < 1 Or rowIdx > mItems.Count Then Exit Sub
    mItems.Item(rowIdx).SyncCheckedInternal v
    RenderVisibleRows
End Sub

Public Sub Refresh()
    RenderVisibleRows
End Sub

' ---- 行交互回调（由 cls_ShibaListRow 调用） ----

Public Sub OnRowClicked(ByVal dataIdx As Long)
    If dataIdx < 1 Or dataIdx > mItems.Count Then Exit Sub
    SetRowSelected dataIdx, True
    RaiseEvent ItemClick(mItems.Item(dataIdx))
    RaiseEvent Click
End Sub

Public Sub OnRowCheckboxClicked(ByVal dataIdx As Long)
    If dataIdx < 1 Or dataIdx > mItems.Count Then Exit Sub
    Dim li As cls_ShibaListItem
    Set li = mItems.Item(dataIdx)
    li.SyncCheckedInternal Not li.Checked
    SetRowSelected dataIdx, True
    RaiseEvent Click
End Sub

Public Sub OnRowDblClicked(ByVal dataIdx As Long)
    If dataIdx < 1 Or dataIdx > mItems.Count Then Exit Sub
    SetRowSelected dataIdx, True
    RaiseEvent DblClick
End Sub

Public Sub OnRowMouseUp(ByVal dataIdx As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If dataIdx < 1 Or dataIdx > mItems.Count Then Exit Sub
    SetRowSelected dataIdx, True
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

Public Sub OnRowHovered(ByVal slotIdx As Long)
    On Error Resume Next
    If mHoveredSlot = slotIdx Then Exit Sub
    If mHoveredSlot >= 0 And mHoveredSlot < mRows.Count Then
        mRows(mHoveredSlot + 1).SetHover False
    End If
    mHoveredSlot = slotIdx
    If Not mBar Is Nothing Then mBar.ResetHover
    If mHoveredSlot >= 0 And mHoveredSlot < mRows.Count Then
        mRows(mHoveredSlot + 1).SetHover True
    End If
    On Error GoTo 0
End Sub

' ---- 滚动条回调（由 cls_ShibaVBar 调用） ----

Public Sub OnBarHover()
    OnRowHovered -1
End Sub

Public Sub OnBarScroll(ByVal newTop As Long)
    mTopRow = newTop
    RenderVisibleRows
End Sub

' 表头文字比列宽时缩小字号（不低于 6.5），避免被裁掉或换行
Private Sub FitHeader(ByVal lb As Object, ByVal colW As Single)
    On Error Resume Next
    Dim need As Single
    lb.WordWrap = False
    Do
        lb.AutoSize = True
        need = lb.Width
        lb.AutoSize = False
        If need <= colW - 3 Or lb.Font.Size <= 6.5 Then Exit Do
        lb.Font.Size = lb.Font.Size - 0.5
    Loop
    lb.Width = colW
    lb.Height = HEADER_H - 5
End Sub
