VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaTabs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 现代扁平选项卡渲染器（替代原生 3D 立体 MultiPage 页签与 TabStrip）
' 1. MultiPage：隐藏原生 Win95 3D 灰色页签 (Style=fmTabStyleNone)，顶部自绘现代
'    网页风下划线 Tab 栏（小柴橙 2px 指示条），并与 mp.Value 双向实时同步！
' 2. TabStrip：隐藏原生 3D TabStrip，原位自绘现代分段胶囊选项卡，点击直接驱动 ts.Value！
' =============================================================================

Private WithEvents mMultiPage As MSForms.MultiPage
Private WithEvents mTabStrip As MSForms.TabStrip
Private mHost As cls_ShibaFormHost
Private mItems As Collection
Private mBarBg As MSForms.Label
Private mBottomLine As MSForms.Label
Private mIsMultiPage As Boolean
Private mSyncing As Boolean

Private Const MP_TAB_BAR_H As Single = 26!

Public Sub AttachMultiPage(ByVal mp As MSForms.MultiPage, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mMultiPage = mp
    Set mHost = host
    Set mItems = New Collection
    mIsMultiPage = True

    Dim pageCnt As Long
    pageCnt = mp.Pages.Count
    If pageCnt <= 0 Then Exit Sub

    Dim ctrls As Object
    Set ctrls = mp.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    Dim origL As Single, origT As Single, origW As Single, origH As Single
    origL = mp.Left
    origT = mp.Top
    origW = mp.Width
    origH = mp.Height

    ' 1. 关闭原生丑陋的 3D 凸起灰色标签栏，仅保留纯平内容区并下移留出扁平 Tab 栏位置
    mp.Style = fmTabStyleNone
    mp.BackColor = ShibaUI_BgColor()
    mp.ForeColor = ShibaUI_FgColor()
    If origH > MP_TAB_BAR_H + 30 Then
        mp.Top = origT + MP_TAB_BAR_H
        mp.Height = origH - MP_TAB_BAR_H
    End If

    Dim baseKey As String
    baseKey = mp.Name

    ' 2. 顶部扁平选项卡底栏 + 1px 底部分割线
    Set mBarBg = ctrls.Add("Forms.Label.1", "__sbmp_bar_" & baseKey, True)
    With mBarBg
        .Caption = ""
        .Left = origL
        .Top = origT
        .Width = origW
        .Height = MP_TAB_BAR_H
        .Visible = mp.Visible
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_BgColor()
    End With

    Set mBottomLine = ctrls.Add("Forms.Label.1", "__sbmp_ln_" & baseKey, True)
    With mBottomLine
        .Caption = ""
        .Left = origL
        .Top = origT + MP_TAB_BAR_H - 0.75!
        .Width = origW
        .Height = 0.75!
        .Visible = mp.Visible
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_BorderColor()
    End With

    ' 3. 逐页生成扁平下划线标签项（按文案长度自适应宽度）
    Dim curX As Single
    curX = origL + 2!
    Dim i As Long, cap As String, tabW As Single
    For i = 0 To pageCnt - 1
        cap = Trim$(mp.Pages(i).Caption)
        If Len(cap) = 0 Then cap = "Page " & CStr(i + 1)
        tabW = EstimateTabWidth(cap, 82!, 190!)
        If curX + tabW > origL + origW - 2 Then
            tabW = (origL + origW - 2) - curX
            If tabW < 42 Then tabW = 42
        End If
        CreateTabButton ctrls, baseKey, i, False, curX, origT + 1!, tabW, MP_TAB_BAR_H - 2!, cap, mp.Visible
        curX = curX + tabW + 4!
    Next i

    SyncActiveState mp.Value
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Public Sub AttachTabStrip(ByVal ts As MSForms.TabStrip, ByVal host As cls_ShibaFormHost)
    On Error GoTo failHandler
    Set mTabStrip = ts
    Set mHost = host
    Set mItems = New Collection
    mIsMultiPage = False

    Dim tabCnt As Long
    tabCnt = ts.Tabs.Count
    If tabCnt <= 0 Then Exit Sub

    Dim ctrls As Object
    Set ctrls = ts.Parent.Controls
    If ctrls Is Nothing Then Exit Sub

    Dim l As Single, t As Single, w As Single, h As Single
    l = ts.Left
    t = ts.Top
    w = ts.Width
    h = ts.Height
    If h < 22 Then h = 24
    If h > 34 Then h = 30

    Dim baseKey As String
    baseKey = ts.Name
    Dim vis As Boolean
    vis = ts.Visible

    ' 1. 分段胶囊柔和轨道背景
    Set mBarBg = ctrls.Add("Forms.Label.1", "__sbts_bg_" & baseKey, True)
    With mBarBg
        .Caption = ""
        .Left = l
        .Top = t
        .Width = w
        .Height = h
        .Visible = vis
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = ShibaUI_BorderColor()
        .BackColor = ShibaUI_BarColor()
    End With

    ' 2. 等宽分段扁平胶囊项
    Dim innerPad As Single, segW As Single, i As Long, cap As String
    innerPad = 2.5!
    segW = (w - innerPad * 2 - (tabCnt - 1) * 2!) / CSng(tabCnt)
    If segW < 36 Then segW = 36

    For i = 0 To tabCnt - 1
        cap = Trim$(ts.Tabs(i).Caption)
        If Len(cap) = 0 Then cap = "Tab " & CStr(i + 1)
        CreateTabButton ctrls, baseKey, i, True, l + innerPad + i * (segW + 2!), t + innerPad, segW, h - innerPad * 2, cap, vis
    Next i

    ' 隐藏原生 3D TabStrip（保留对象承载 Value / SelectedItem / _Change 事件）
    ts.Visible = False
    SyncActiveState ts.Value
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Private Sub CreateTabButton( _
    ByVal ctrls As Object, _
    ByVal baseKey As String, _
    ByVal idx As Long, _
    ByVal isPill As Boolean, _
    ByVal l As Single, _
    ByVal t As Single, _
    ByVal w As Single, _
    ByVal h As Single, _
    ByVal cap As String, _
    ByVal vis As Boolean)

    Dim suf As String
    suf = baseKey & "_" & CStr(idx)

    Dim bg As MSForms.Label
    Set bg = ctrls.Add("Forms.Label.1", "__sbtb_bg_" & suf, True)
    With bg
        .Caption = ""
        .Left = l: .Top = t: .Width = w: .Height = h
        .Visible = vis
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
    End With

    Dim txt As MSForms.Label
    Set txt = ctrls.Add("Forms.Label.1", "__sbtb_tx_" & suf, True)
    Dim txtH As Single
    txtH = 14!
    If txtH > h Then txtH = h
    With txt
        .Caption = cap
        .Left = l + 2: .Top = t + (h - txtH) / 2!: .Width = IIf(w > 4, w - 4, w): .Height = txtH
        .Visible = vis
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .Font.Name = ShibaUI_FontName()
        .Font.Size = 9
    End With

    Dim ind As MSForms.Label
    Set ind = ctrls.Add("Forms.Label.1", "__sbtb_in_" & suf, True)
    With ind
        .Caption = ""
        If isPill Then
            .Left = l + 8: .Top = t + h - 2!: .Width = IIf(w > 16, w - 16, w): .Height = 2!
        Else
            .Left = l + 4: .Top = t + h - 1.5!: .Width = IIf(w > 8, w - 8, w): .Height = 2!
        End If
        .Visible = False
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = CLR_PRIMARY
    End With

    Dim hit As MSForms.Label
    Set hit = ctrls.Add("Forms.Label.1", "__sbtb_ht_" & suf, True)
    With hit
        .Caption = ""
        .Left = l: .Top = t: .Width = w: .Height = h
        .Visible = vis
        .BackStyle = fmBackStyleTransparent
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
    End With

    Dim item As cls_ShibaTabItem
    Set item = New cls_ShibaTabItem
    item.InitItem Me, mHost, idx, isPill, bg, txt, ind, hit
    mItems.Add item
End Sub

Private Function EstimateTabWidth(ByVal cap As String, ByVal minW As Single, ByVal maxW As Single) As Single
    Dim i As Long, units As Double, code As Long
    For i = 1 To Len(cap)
        code = AscW(Mid$(cap, i, 1))
        If code < 0 Or code > 127 Then
            units = units + 1.05
        Else
            units = units + 0.58
        End If
    Next i
    Dim w As Single
    w = CSng(units * 9.5 + 24!)
    If w < minW Then w = minW
    If w > maxW Then w = maxW
    EstimateTabWidth = w
End Function

Public Sub OnTabItemClicked(ByVal idx As Long)
    On Error Resume Next
    If mSyncing Then Exit Sub
    mSyncing = True
    If mIsMultiPage Then
        If Not mMultiPage Is Nothing Then
            If idx >= 0 And idx < mMultiPage.Pages.Count Then
                mMultiPage.Value = idx
            End If
        End If
    Else
        If Not mTabStrip Is Nothing Then
            If idx >= 0 And idx < mTabStrip.Tabs.Count Then
                mTabStrip.Value = idx
            End If
        End If
    End If
    SyncActiveState idx
    mSyncing = False
    On Error GoTo 0
End Sub

Private Sub SyncActiveState(ByVal activeIdx As Long)
    On Error Resume Next
    If mItems Is Nothing Then Exit Sub
    Dim i As Long
    For i = 1 To mItems.Count
        mItems(i).SetActive ((i - 1) = activeIdx)
    Next i
    On Error GoTo 0
End Sub

Private Sub mMultiPage_Change()
    On Error Resume Next
    If Not mMultiPage Is Nothing Then
        SyncActiveState mMultiPage.Value
    End If
    On Error GoTo 0
End Sub

Private Sub mTabStrip_Change()
    On Error Resume Next
    If Not mTabStrip Is Nothing Then
        SyncActiveState mTabStrip.Value
    End If
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mItems = Nothing
    Set mBarBg = Nothing
    Set mBottomLine = Nothing
    Set mMultiPage = Nothing
    Set mTabStrip = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
