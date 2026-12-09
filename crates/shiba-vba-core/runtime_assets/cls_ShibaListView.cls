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

Private mHost As MSForms.Frame
Private mHeaderBar As MSForms.Label
Private mHeaderLine As MSForms.Label
Private mHeaderLabels As Collection
Private mRows As Collection          ' Collection of cls_ShibaListRow

' 自绘极简扁平垂直滚动条（仅在总行数超过可见行时显示）
Private mScrBg As MSForms.Label
Private WithEvents mScrHit As MSForms.Label
Private WithEvents mScrThumb As MSForms.Label
Private WithEvents mScrUp As MSForms.Label
Private WithEvents mScrDn As MSForms.Label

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

Private mDraggingScr As Boolean
Private mDragOffsetY As Single
Private mScrTrackTop As Single
Private mScrTrackH As Single
Private mScrThumbH As Single

Private Const HEADER_H As Single = 20!
Private Const ROW_H As Single = 19!
Private Const SCR_W As Single = 10!
Private Const SCR_ARROW_H As Single = 11!

Private Sub Class_Initialize()
    Set mHeaders = New cls_ShibaColHeaders
    mHeaders.InitOwner Me
    Set mItems = New cls_ShibaListItems
    mItems.InitOwner Me
    Set mHeaderLabels = New Collection
    Set mRows = New Collection
    mView = 3 ' lvwReport
    mFullRowSelect = True
    mHoveredSlot = -1
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mRows = Nothing
    Set mHeaderLabels = Nothing
    Set mScrThumb = Nothing
    Set mScrHit = Nothing
    Set mScrUp = Nothing
    Set mScrDn = Nothing
    Set mScrBg = Nothing
    Set mHeaderBar = Nothing
    Set mHeaderLine = Nothing
    Set mHost = Nothing
    Set mHeaders = Nothing
    Set mItems = Nothing
    On Error GoTo 0
End Sub

Public Sub Attach(ByVal hostFrame As MSForms.Frame)
    On Error Resume Next
    Set mHost = hostFrame

    With mHost
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = ShibaUI_BorderColor()
        .BackColor = ShibaUI_CardColor()
        .ScrollBars = fmScrollBarsNone
    End With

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

' ---- 布局重建与虚拟行池渲染 ----

Private Sub ClearHostControls()
    On Error Resume Next
    If mHost Is Nothing Then Exit Sub
    Set mRows = New Collection
    Set mHeaderLabels = New Collection
    Set mScrThumb = Nothing
    Set mScrHit = Nothing
    Set mScrUp = Nothing
    Set mScrDn = Nothing
    Set mScrBg = Nothing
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
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BarColor()
        .Move 0, 0, w, HEADER_H
    End With

    Set mHeaderLine = mHost.Controls.Add("Forms.Label.1", "shlv_hdrln", True)
    With mHeaderLine
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BorderColor()
        .Move 0, HEADER_H, w, 0.75!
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
    chkOffset = IIf(mCheckboxes, 20!, 4!)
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
        mHeaderLabels.Add hdrLbl
        curX = curX + colWidths(i)
    Next i

    ' 3. 构建虚拟可见行槽位（按容器高度精确计算，零 ListBox！）
    Dim bodyTop As Single, bodyH As Single
    bodyTop = HEADER_H + 1!
    bodyH = h - bodyTop
    mVisibleRows = CLng(Int(bodyH / ROW_H))
    If mVisibleRows < 1 Then mVisibleRows = 1
    If mVisibleRows > 30 Then mVisibleRows = 30

    Dim r As Long, rowObj As cls_ShibaListRow
    For r = 0 To mVisibleRows - 1
        Set rowObj = New cls_ShibaListRow
        rowObj.InitSlot Me, r, mHost, bodyTop + r * ROW_H, bodyW, ROW_H, mCheckboxes, colLefts, colWidths
        mRows.Add rowObj
    Next r

    ' 4. 构建右侧极简扁平垂直滚动条
    Dim scrLeft As Single
    scrLeft = w - SCR_W
    mScrTrackTop = bodyTop + SCR_ARROW_H
    mScrTrackH = bodyH - SCR_ARROW_H * 2
    If mScrTrackH < 12 Then mScrTrackH = 12

    Set mScrBg = mHost.Controls.Add("Forms.Label.1", "shlv_sbg", True)
    With mScrBg
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BarColor()
        .Move scrLeft, bodyTop, SCR_W, bodyH
    End With

    Set mScrUp = mHost.Controls.Add("Forms.Label.1", "shlv_sup", True)
    With mScrUp
        .Caption = ChrW(&H25B4)
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ForeColor = ShibaUI_MutedColor()
        .Font.Name = ShibaUI_FontName()
        .Font.Size = 7
        .Move scrLeft, bodyTop, SCR_W, SCR_ARROW_H
    End With

    Set mScrDn = mHost.Controls.Add("Forms.Label.1", "shlv_sdn", True)
    With mScrDn
        .Caption = ChrW(&H25BE)
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ForeColor = ShibaUI_MutedColor()
        .Font.Name = ShibaUI_FontName()
        .Font.Size = 7
        .Move scrLeft, bodyTop + bodyH - SCR_ARROW_H, SCR_W, SCR_ARROW_H
    End With

    Set mScrHit = mHost.Controls.Add("Forms.Label.1", "shlv_sht", True)
    With mScrHit
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .Move scrLeft, mScrTrackTop, SCR_W, mScrTrackH
    End With

    Set mScrThumb = mHost.Controls.Add("Forms.Label.1", "shlv_sth", True)
    With mScrThumb
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_ThumbColor()
        .Move scrLeft + 2, mScrTrackTop, SCR_W - 4, 20
    End With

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

    UpdateScrollbar total, maxTop
    On Error GoTo 0
End Sub

Private Sub UpdateScrollbar(ByVal total As Long, ByVal maxTop As Long)
    On Error Resume Next
    Dim needScr As Boolean
    needScr = (total > mVisibleRows And maxTop > 0)
    If Not mScrBg Is Nothing Then mScrBg.Visible = needScr
    If Not mScrUp Is Nothing Then mScrUp.Visible = needScr
    If Not mScrDn Is Nothing Then mScrDn.Visible = needScr
    If Not mScrHit Is Nothing Then mScrHit.Visible = needScr
    If Not mScrThumb Is Nothing Then mScrThumb.Visible = needScr
    If Not needScr Then Exit Sub

    mScrThumbH = mScrTrackH * (CSng(mVisibleRows) / CSng(total))
    If mScrThumbH < 16 Then mScrThumbH = 16
    If mScrThumbH > mScrTrackH Then mScrThumbH = mScrTrackH

    Dim travel As Single
    travel = mScrTrackH - mScrThumbH
    Dim thumbY As Single
    thumbY = mScrTrackTop + (CSng(mTopRow) / CSng(maxTop)) * travel
    mScrThumb.Top = thumbY
    mScrThumb.Height = mScrThumbH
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
    If mHoveredSlot >= 0 And mHoveredSlot < mRows.Count Then
        mRows(mHoveredSlot + 1).SetHover True
    End If
    On Error GoTo 0
End Sub

' ---- 自绘扁平滚动条交互 ----

Private Sub ScrollBy(ByVal delta As Long)
    Dim maxTop As Long
    maxTop = mItems.Count - mVisibleRows
    If maxTop < 0 Then maxTop = 0
    mTopRow = mTopRow + delta
    If mTopRow < 0 Then mTopRow = 0
    If mTopRow > maxTop Then mTopRow = maxTop
    RenderVisibleRows
End Sub

Private Sub mScrUp_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ScrollBy -1
End Sub

Private Sub mScrDn_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ScrollBy 1
End Sub

Private Sub mScrHit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim maxTop As Long: maxTop = mItems.Count - mVisibleRows
    If maxTop <= 0 Then Exit Sub
    Dim ratio As Double
    ratio = CDbl(Y) / CDbl(mScrTrackH)
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#
    mTopRow = CLng(Round(ratio * maxTop, 0))
    RenderVisibleRows
End Sub

Private Sub mScrThumb_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    mDraggingScr = True
    mDragOffsetY = Y
    mScrThumb.BackColor = CLR_PRIMARY
End Sub

Private Sub mScrThumb_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDraggingScr And Button = 1 Then
        Dim maxTop As Long: maxTop = mItems.Count - mVisibleRows
        Dim travel As Single: travel = mScrTrackH - mScrThumbH
        If maxTop <= 0 Or travel <= 0 Then Exit Sub
        Dim pos As Single
        pos = (mScrThumb.Top + Y - mDragOffsetY) - mScrTrackTop
        Dim ratio As Double: ratio = CDbl(pos) / CDbl(travel)
        If ratio < 0# Then ratio = 0#
        If ratio > 1# Then ratio = 1#
        mTopRow = CLng(Round(ratio * maxTop, 0))
        RenderVisibleRows
    Else
        mScrThumb.BackColor = CLR_PRIMARY
    End If
End Sub

Private Sub mScrThumb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDraggingScr = False
    mScrThumb.BackColor = ShibaUI_ThumbColor()
End Sub
