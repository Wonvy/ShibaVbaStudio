VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaListRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 自绘扁平表格单行槽位（供 cls_ShibaListView 虚拟滚动行池使用）
' 零 MSForms.ListBox、零 3D 滚动条、零刺眼 WinXP 亮蓝，呈现现代 Web 数据表格视觉
' =============================================================================

Private WithEvents mHit As MSForms.Label
Private WithEvents mChkHit As MSForms.Label
Private mRowBg As MSForms.Label
Private mRowDiv As MSForms.Label
Private mChkGlyph As MSForms.Label
Private mCells As Collection       ' Collection of MSForms.Label
Private mOwner As Object           ' cls_ShibaListView
Private mSlotIndex As Long         ' 0-based visible slot index
Private mDataIndex As Long         ' 1-based mItems index (0 = empty)
Private mIsSelected As Boolean
Private mIsChecked As Boolean
Private mIsHovered As Boolean
Private mShowChk As Boolean

Public Sub InitSlot( _
    ByVal owner As Object, _
    ByVal slotIdx As Long, _
    ByVal host As MSForms.Frame, _
    ByVal topY As Single, _
    ByVal rowW As Single, _
    ByVal rowH As Single, _
    ByVal showChk As Boolean, _
    ByVal colLefts As Variant, _
    ByVal colWidths As Variant)

    On Error Resume Next
    Set mOwner = owner
    mSlotIndex = slotIdx
    mShowChk = showChk
    Set mCells = New Collection

    Dim k As String
    k = "shlv_r" & CStr(slotIdx) & "_"

    ' 1. 行底板
    Set mRowBg = host.Controls.Add("Forms.Label.1", k & "bg", True)
    With mRowBg
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_CardColor()
        .Move 0, topY, rowW, rowH
    End With

    ' 2. 极细 1px 底部行分割线
    Set mRowDiv = host.Controls.Add("Forms.Label.1", k & "dv", True)
    With mRowDiv
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_RowDividerColor()
        .Move 0, topY + rowH - 0.75!, rowW, 0.75!
    End With

    ' 3. 现代扁平复选框字符（☑ / ☐）
    Dim txtTop As Single, txtH As Single
    txtH = 13!
    If txtH > rowH - 2 Then txtH = rowH - 2
    txtTop = topY + (rowH - txtH) / 2!

    If mShowChk Then
        Set mChkGlyph = host.Controls.Add("Forms.Label.1", k & "ck", True)
        With mChkGlyph
            .Caption = ChrW(&H2610) ' ☐
            .SpecialEffect = fmSpecialEffectFlat
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleTransparent
            .TextAlign = fmTextAlignCenter
            .ForeColor = ShibaUI_MutedColor()
            .Font.Name = ShibaUI_FontName()
            .Font.Size = 10
            .Move 2, topY + (rowH - 14!) / 2!, 16, 14
        End With
    End If

    ' 4. 各列单元格文本
    Dim i As Long, cell As MSForms.Label
    If IsArray(colLefts) Then
        For i = LBound(colLefts) To UBound(colLefts)
            Set cell = host.Controls.Add("Forms.Label.1", k & "c" & CStr(i), True)
            With cell
                .Caption = ""
                .SpecialEffect = fmSpecialEffectFlat
                .BorderStyle = fmBorderStyleNone
                .BackStyle = fmBackStyleTransparent
                .WordWrap = False
                .ForeColor = ShibaUI_FgColor()
                .Font.Name = ShibaUI_FontName()
                .Font.Size = 8.5
                .Move CSng(colLefts(i)), txtTop, CSng(colWidths(i)), txtH
            End With
            mCells.Add cell
        Next i
    End If

    ' 5. 顶层透明交互热区（左侧复选框独立热区 + 整行热区）
    Dim hitLeft As Single
    hitLeft = IIf(mShowChk, 20!, 0!)
    Set mHit = host.Controls.Add("Forms.Label.1", k & "ht", True)
    With mHit
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .Move hitLeft, topY, IIf(rowW - hitLeft > 4, rowW - hitLeft, 4), rowH
    End With

    If mShowChk Then
        Set mChkHit = host.Controls.Add("Forms.Label.1", k & "ch", True)
        With mChkHit
            .Caption = ""
            .SpecialEffect = fmSpecialEffectFlat
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleTransparent
            .Move 0, topY, 20, rowH
        End With
    End If

    SetVisible False
    On Error GoTo 0
End Sub

Public Sub BindItem(ByVal dataIdx As Long, ByVal li As cls_ShibaListItem, ByVal isActiveRow As Boolean)
    On Error Resume Next
    If li Is Nothing Or dataIdx <= 0 Then
        mDataIndex = 0
        mIsSelected = False
        mIsChecked = False
        mIsHovered = False
        SetVisible False
        Exit Sub
    End If

    mDataIndex = dataIdx
    mIsSelected = (isActiveRow Or li.Selected)
    mIsChecked = li.Checked
    SetVisible True

    If mShowChk And Not mChkGlyph Is Nothing Then
        If mIsChecked Then
            mChkGlyph.Caption = ChrW(&H2611) ' ☑
            mChkGlyph.ForeColor = CLR_PRIMARY
        Else
            mChkGlyph.Caption = ChrW(&H2610) ' ☐
            mChkGlyph.ForeColor = ShibaUI_MutedColor()
        End If
    End If

    Dim i As Long, cell As MSForms.Label
    For i = 1 To mCells.Count
        Set cell = mCells(i)
        If i = 1 Then
            cell.Caption = li.Text
        Else
            cell.Caption = li.SubItems(i - 1)
        End If
    Next i

    ApplyVisual
    On Error GoTo 0
End Sub

Public Sub SetHover(ByVal isHov As Boolean)
    If mIsHovered <> isHov Then
        mIsHovered = isHov
        ApplyVisual
    End If
End Sub

Private Sub SetVisible(ByVal vis As Boolean)
    On Error Resume Next
    If Not mRowBg Is Nothing Then mRowBg.Visible = vis
    If Not mRowDiv Is Nothing Then mRowDiv.Visible = vis
    If Not mChkGlyph Is Nothing Then mChkGlyph.Visible = vis
    If Not mHit Is Nothing Then mHit.Visible = vis
    If Not mChkHit Is Nothing Then mChkHit.Visible = vis
    Dim cell As Object
    For Each cell In mCells
        cell.Visible = vis
    Next cell
    On Error GoTo 0
End Sub

Private Sub ApplyVisual()
    On Error Resume Next
    If mDataIndex <= 0 Or mRowBg Is Nothing Then Exit Sub
    Dim bg As Long, fg As Long
    If mIsSelected Then
        bg = ShibaUI_SecHoverColor()       ' 柔和暖橙选中底（亮/暗自适应）
        fg = ShibaUI_AccentTextColor()
    ElseIf mIsHovered Then
        bg = ShibaUI_RowHoverColor()
        fg = ShibaUI_FgColor()
    ElseIf (mDataIndex Mod 2) = 0 Then
        bg = ShibaUI_ZebraColor()          ' 极微弱隔行斑马纹（亮/暗自适应）
        fg = ShibaUI_FgColor()
    Else
        bg = ShibaUI_CardColor()
        fg = ShibaUI_FgColor()
    End If

    mRowBg.BackColor = bg
    Dim i As Long, cell As MSForms.Label
    For i = 1 To mCells.Count
        Set cell = mCells(i)
        If i = 1 And Not mIsSelected Then
            cell.ForeColor = ShibaUI_MutedColor()
        Else
            cell.ForeColor = fg
        End If
        cell.Font.Bold = (mIsSelected And i <= 2)
    Next i
    On Error GoTo 0
End Sub

Private Sub mChkHit_Click()
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowCheckboxClicked mDataIndex
    End If
End Sub

Private Sub mHit_Click()
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowClicked mDataIndex
    End If
End Sub

Private Sub mHit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowDblClicked mDataIndex
    End If
End Sub

Private Sub mHit_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowMouseUp mDataIndex, Button, Shift, X, Y
    End If
End Sub

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowHovered mSlotIndex
    End If
End Sub

Private Sub mChkHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDataIndex > 0 And Not mOwner Is Nothing Then
        mOwner.OnRowHovered mSlotIndex
    End If
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mHit = Nothing
    Set mChkHit = Nothing
    Set mRowBg = Nothing
    Set mRowDiv = Nothing
    Set mChkGlyph = Nothing
    Set mCells = Nothing
    Set mOwner = Nothing
    On Error GoTo 0
End Sub
