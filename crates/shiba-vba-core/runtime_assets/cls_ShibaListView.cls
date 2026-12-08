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
' 纯 MSForms 扁平多列表视图（替代 Windows ActiveX MSComctlLib.ListView）
' 顶部自绘扁平列头栏 + 底部多列 MSForms.ListBox，兼容 Windows & macOS
' =============================================================================

Public Event Click()
Public Event DblClick()
Public Event MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)

Private WithEvents mList As MSForms.ListBox
Private mHost As MSForms.Frame
Private mHeaderBar As MSForms.Label
Private mHeaderLine As MSForms.Label
Private mHeaderLabels As Collection

Private mHeaders As cls_ShibaColHeaders
Private mItems As cls_ShibaListItems

Private mView As Long
Private mCheckboxes As Boolean
Private mMultiSelect As Boolean
Private mFullRowSelect As Boolean
Private mGridlines As Boolean
Private mActiveIndex As Long
Private mSyncing As Boolean
Private mReady As Boolean

Private Const HEADER_H As Single = 18

Private Sub Class_Initialize()
    Set mHeaders = New cls_ShibaColHeaders
    mHeaders.InitOwner Me
    Set mItems = New cls_ShibaListItems
    mItems.InitOwner Me
    Set mHeaderLabels = New Collection
    mView = 3 ' lvwReport
    mFullRowSelect = True
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mHeaderLabels = Nothing
    Set mList = Nothing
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

    ' 清理宿主内旧控件（幂等）
    Dim i As Long
    For i = mHost.Controls.Count - 1 To 0 Step -1
        mHost.Controls.Remove i
    Next i
    Set mHeaderLabels = New Collection

    Dim w As Single, h As Single
    w = mHost.Width - 2
    h = mHost.Height - 2
    If w < 20 Then w = 20
    If h < 30 Then h = 30

    ' 1. 扁平表头背景条
    Set mHeaderBar = mHost.Controls.Add("Forms.Label.1", "shlv_hdrbg", True)
    With mHeaderBar
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BarColor()
        .Move 0, 0, w, HEADER_H
    End With

    ' 2. 表头底部分割线
    Set mHeaderLine = mHost.Controls.Add("Forms.Label.1", "shlv_hdrln", True)
    With mHeaderLine
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_BorderColor()
        .Move 0, HEADER_H, w, 1
    End With

    ' 3. 主多列 ListBox
    Set mList = mHost.Controls.Add("Forms.ListBox.1", "shlv_lb", True)
    With mList
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_CardColor()
        .ForeColor = ShibaUI_FgColor()
        .IntegralHeight = False
        .ColumnHeads = False
        .ColumnCount = 1
        .Move 0, HEADER_H + 1, w, h - HEADER_H - 1
    End With
    ShibaUI_ApplyFont mList
    ApplySelectionMode

    mReady = True
    RebuildHeaders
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
    mCheckboxes = v
    ApplySelectionMode
    RebuildHeaders
End Property

Public Property Get MultiSelect() As Boolean
    MultiSelect = mMultiSelect
End Property
Public Property Let MultiSelect(ByVal v As Boolean)
    mMultiSelect = v
    ApplySelectionMode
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
    If Not mList Is Nothing Then
        If mList.ListIndex >= 0 And mList.ListIndex < mItems.Count Then
            Set SelectedItem = mItems.Item(mList.ListIndex + 1)
            Exit Property
        End If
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
        Exit Property
    End If
    mActiveIndex = li.Index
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
        Relayout
    End If
End Property

Public Property Get Height() As Single
    If Not mHost Is Nothing Then Height = mHost.Height
End Property
Public Property Let Height(ByVal v As Single)
    If Not mHost Is Nothing Then
        mHost.Height = v
        Relayout
    End If
End Property

' ---- 内部同步与绘制 ----

Private Sub ApplySelectionMode()
    On Error Resume Next
    If mList Is Nothing Then Exit Sub
    mSyncing = True
    If mCheckboxes Then
        mList.ListStyle = fmListStyleOption
        mList.MultiSelect = fmMultiSelectMulti
    ElseIf mMultiSelect Then
        mList.ListStyle = fmListStylePlain
        mList.MultiSelect = fmMultiSelectExtended
    Else
        mList.ListStyle = fmListStylePlain
        mList.MultiSelect = fmMultiSelectSingle
    End If
    mSyncing = False
    On Error GoTo 0
End Sub

Private Sub Relayout()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub
    Dim w As Single, h As Single
    w = mHost.Width - 2
    h = mHost.Height - 2
    If w < 20 Then w = 20
    If h < 30 Then h = 30
    mHeaderBar.Move 0, 0, w, HEADER_H
    mHeaderLine.Move 0, HEADER_H, w, 1
    mList.Move 0, HEADER_H + 1, w, h - HEADER_H - 1
    RebuildHeaders
    On Error GoTo 0
End Sub

Public Sub OnHeadersChanged()
    RebuildHeaders
End Sub

Private Sub RebuildHeaders()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub

    ' 清除旧列标题 Label
    Dim lbl As Object
    For Each lbl In mHeaderLabels
        mHost.Controls.Remove lbl.Name
    Next lbl
    Set mHeaderLabels = New Collection

    Dim colCnt As Long
    colCnt = mHeaders.Count
    If colCnt < 1 Then
        mList.ColumnCount = 1
        Exit Sub
    End If
    If colCnt > 10 Then colCnt = 10

    mList.ColumnCount = colCnt

    Dim widthsStr As String
    Dim curX As Single
    ' 若带复选框，表头文字略向右偏 14pt 以与选项框对齐
    curX = IIf(mCheckboxes, 14, 3)

    Dim i As Long
    Dim ch As cls_ShibaColHeader
    Dim colW As Single
    Dim hdrLbl As MSForms.Label

    For i = 1 To colCnt
        Set ch = mHeaders.Item(i)
        colW = ch.Width
        If colW < 10 Then colW = 10

        If i > 1 Then widthsStr = widthsStr & ";"
        widthsStr = widthsStr & CStr(CLng(colW)) & " pt"

        Set hdrLbl = mHost.Controls.Add("Forms.Label.1", "shlv_h" & CStr(i), True)
        With hdrLbl
            .Caption = ch.Text
            .SpecialEffect = fmSpecialEffectFlat
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleTransparent
            .ForeColor = ShibaUI_MutedColor()
            .Font.Bold = True
            .Move curX, 3, colW, HEADER_H - 4
        End With
        ShibaUI_ApplyFont hdrLbl
        mHeaderLabels.Add hdrLbl

        curX = curX + colW
    Next i

    mList.ColumnWidths = widthsStr
    On Error GoTo 0
End Sub

Public Sub OnItemAdded(ByVal li As cls_ShibaListItem)
    On Error Resume Next
    If Not mReady Or mList Is Nothing Then Exit Sub
    mSyncing = True
    mList.AddItem li.Text
    mSyncing = False
    On Error GoTo 0
End Sub

Public Sub OnItemsCleared()
    On Error Resume Next
    mActiveIndex = 0
    If Not mReady Or mList Is Nothing Then Exit Sub
    mSyncing = True
    mList.Clear
    mSyncing = False
    On Error GoTo 0
End Sub

Public Sub SyncRow(ByVal rowIdx As Long)
    On Error Resume Next
    If Not mReady Or mList Is Nothing Then Exit Sub
    If rowIdx < 1 Or rowIdx > mItems.Count Then Exit Sub
    If rowIdx > mList.ListCount Then
        Refresh
        Exit Sub
    End If

    Dim li As cls_ShibaListItem
    Set li = mItems.Item(rowIdx)

    ' 若子项数超过当前列数，自动扩展 ColumnCount（最多 10 列）
    Dim neededCols As Long
    neededCols = li.ListSubItems.Count + 1
    If neededCols > 10 Then neededCols = 10
    If neededCols > mList.ColumnCount Then mList.ColumnCount = neededCols

    mSyncing = True
    mList.List(rowIdx - 1, 0) = li.Text
    Dim c As Long
    For c = 1 To li.ListSubItems.Count
        If c < mList.ColumnCount Then
            mList.List(rowIdx - 1, c) = li.ListSubItems.Item(c).Text
        End If
    Next c
    mSyncing = False
    On Error GoTo 0
End Sub

Public Sub SetRowSelected(ByVal rowIdx As Long, ByVal v As Boolean)
    On Error Resume Next
    If Not mReady Or mList Is Nothing Then Exit Sub
    If rowIdx < 1 Or rowIdx > mList.ListCount Then Exit Sub
    mSyncing = True
    If mMultiSelect Or mCheckboxes Then
        mList.Selected(rowIdx - 1) = v
        If v Then mActiveIndex = rowIdx
    Else
        If v Then
            mList.ListIndex = rowIdx - 1
            mActiveIndex = rowIdx
        ElseIf mList.ListIndex = rowIdx - 1 Then
            mList.ListIndex = -1
            mActiveIndex = 0
        End If
    End If
    mSyncing = False
    On Error GoTo 0
End Sub

Public Sub SetRowChecked(ByVal rowIdx As Long, ByVal v As Boolean)
    If mCheckboxes Then SetRowSelected rowIdx, v
End Sub

Public Sub Refresh()
    On Error Resume Next
    If Not mReady Or mList Is Nothing Then Exit Sub
    RebuildHeaders

    mSyncing = True
    mList.Clear
    Dim i As Long, c As Long
    Dim li As cls_ShibaListItem
    Dim colCnt As Long
    colCnt = mList.ColumnCount
    If colCnt < 1 Then colCnt = 1

    For i = 1 To mItems.Count
        Set li = mItems.Item(i)
        If li.ListSubItems.Count + 1 > colCnt And li.ListSubItems.Count + 1 <= 10 Then
            colCnt = li.ListSubItems.Count + 1
            mList.ColumnCount = colCnt
        End If
        mList.AddItem li.Text
        For c = 1 To li.ListSubItems.Count
            If c < colCnt Then
                mList.List(i - 1, c) = li.ListSubItems.Item(c).Text
            End If
        Next c
        If mMultiSelect Or mCheckboxes Then
            mList.Selected(i - 1) = (li.Selected Or (mCheckboxes And li.Checked))
        ElseIf li.Selected Then
            mList.ListIndex = i - 1
            mActiveIndex = i
        End If
    Next i
    mSyncing = False
    On Error GoTo 0
End Sub

Private Sub PullSelectionFromListBox()
    On Error Resume Next
    If mList Is Nothing Then Exit Sub
    Dim i As Long
    Dim sel As Boolean
    If mList.ListIndex >= 0 And mList.ListIndex < mItems.Count Then
        mActiveIndex = mList.ListIndex + 1
    End If
    For i = 1 To mItems.Count
        If i <= mList.ListCount Then
            sel = mList.Selected(i - 1)
        Else
            sel = False
        End If
        mItems.Item(i).SyncSelectedInternal sel
        If mCheckboxes Then mItems.Item(i).SyncCheckedInternal sel
    Next i
    On Error GoTo 0
End Sub

' ---- ListBox 原生交互事件转发 ----

Private Sub mList_Click()
    If mSyncing Then Exit Sub
    If mMultiSelect Or mCheckboxes Then Exit Sub ' 多选/复选模式由 Change 统一触发，避免重复
    PullSelectionFromListBox
    RaiseEvent Click
End Sub

Private Sub mList_Change()
    If mSyncing Then Exit Sub
    If Not (mMultiSelect Or mCheckboxes) Then Exit Sub
    PullSelectionFromListBox
    RaiseEvent Click
End Sub

Private Sub mList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If mSyncing Then Exit Sub
    PullSelectionFromListBox
    RaiseEvent DblClick
End Sub

Private Sub mList_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mSyncing Then Exit Sub
    PullSelectionFromListBox
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub
