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
    Dim tabScale As Single
    tabScale = TabScaleFor(mp, origL, origW)
    For i = 0 To pageCnt - 1
        cap = Trim$(mp.Pages(i).Caption)
        If Len(cap) = 0 Then cap = "Page " & CStr(i + 1)
        If tabScale < 1! Then tabW = EstimateTabWidth(cap, 40!, 190!) * tabScale Else tabW = EstimateTabWidth(cap, 82!, 190!)
        CreateTabButton ctrls, baseKey, i, False, curX, origT + 1!, tabW, MP_TAB_BAR_H - 2!, cap, mp.Visible
        curX = curX + tabW + 4!
    Next i

    ' 4. 页面底色不跟随 MultiPage.BackColor，且原生控件会画浅色立体边：垫底板 + 四边遮线
    PaintPageSurface mp, ctrls, baseKey

    SyncActiveState mp.Value
    Exit Sub

failHandler:
    On Error GoTo 0
End Sub

Private Sub PaintPageSurface(ByVal mp As MSForms.MultiPage, ByVal ctrls As Object, ByVal baseKey As String)
    On Error Resume Next
    Dim i As Long, lb As MSForms.Label
    For i = 0 To mp.Pages.Count - 1
        Set lb = Nothing
        Set lb = mp.Pages(i).Controls.Add("Forms.Label.1", "__sbmp_pg" & CStr(i) & "_" & baseKey, True)
        If Not lb Is Nothing Then
            lb.Caption = ""
            lb.Left = -4: lb.Top = -4
            lb.Width = mp.Width + 8: lb.Height = mp.Height + 8
            FlatFill lb, ShibaUI_CardColor()
            lb.ZOrder 1 ' fmZOrderBack
            If Not mHost Is Nothing Then mHost.HookReset lb
        End If
    Next i
    Dim l As Single, t As Single, w As Single, h As Single
    Const E As Single = 2.25!
    l = mp.Left: t = mp.Top: w = mp.Width: h = mp.Height
    AddEdge ctrls, "__sbmp_e1_" & baseKey, l, t, w, E, mp.Visible
    AddEdge ctrls, "__sbmp_e2_" & baseKey, l, t + h - E, w, E, mp.Visible
    AddEdge ctrls, "__sbmp_e3_" & baseKey, l, t, E, h, mp.Visible
    AddEdge ctrls, "__sbmp_e4_" & baseKey, l + w - E, t, E, h, mp.Visible
    On Error GoTo 0
End Sub

Private Sub AddEdge(ByVal ctrls As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean)
    On Error Resume Next
    ' MultiPage 有独立窗口，Label 盖不住它的边，必须用同样有窗口的 Frame
    Dim lb As MSForms.Frame
    Set lb = ctrls.Add("Forms.Frame.1", nm, True)
    lb.Caption = ""
    lb.SpecialEffect = fmSpecialEffectFlat
    lb.BorderStyle = fmBorderStyleNone
    lb.BackColor = ShibaUI_CardColor()
    lb.Left = l: lb.Top = t: lb.Width = w: lb.Height = h
    lb.Visible = vis
    lb.ZOrder 0
    On Error GoTo 0
End Sub

Private Sub FlatFill(ByVal lb As MSForms.Label, ByVal clr As Long)
    lb.BackStyle = fmBackStyleOpaque
    lb.SpecialEffect = fmSpecialEffectFlat
    lb.BorderStyle = fmBorderStyleNone
    lb.BackColor = clr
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
        .BorderStyle = fmBorderStyleNone
        .BackColor = ShibaUI_BarColor()
    End With
    ShibaDraw_Plate mBarBg, ShibaUI_BarColor(), ShibaUI_BorderColor(), ShibaUI_SurfaceBehind(ts), 5!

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
        ' 标签被压窄时同步缩小字号
        Dim textW As Single
        textW = EstimateTabWidth(cap, 1!, 9999!) - 24!
        If textW > w - 4! And w > 8! Then .Font.Size = IIf(9! * (w - 4!) / textW < 6.5!, 6.5!, 9! * (w - 4!) / textW)
        .WordWrap = False
    End With

    Dim ind As MSForms.Label
    Set ind = ctrls.Add("Forms.Label.1", "__sbtb_in_" & suf, True)
    With ind
        .Caption = ""
        If isPill Then
            .Left = l + 8: .Top = t + h - 2!: .Width = IIf(w > 16, w - 16, w): .Height = 2!
        Else
            .Left = l + 4: .Top = t + h - 2.25!: .Width = IIf(w > 8, w - 8, w): .Height = 2.25!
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

' 可见宽度放不下全部标签时的压缩比例（MultiPage 可能比窗体还宽，以窗体内宽为准），1 表示不用压缩
Private Function TabScaleFor(ByVal mp As MSForms.MultiPage, ByVal l As Single, ByVal w As Single) As Single
    Dim i As Long, cap As String, full As Single, tight As Single, inner As Single, avail As Single, n As Long
    TabScaleFor = 1!
    avail = l + w
    On Error Resume Next
    inner = mp.Parent.InsideWidth
    On Error GoTo 0
    If inner > 40! And inner < avail Then avail = inner
    avail = avail - l - 4!
    For i = 0 To mp.Pages.Count - 1
        If mp.Pages(i).Visible Then
            cap = Trim$(mp.Pages(i).Caption)
            If Len(cap) = 0 Then cap = "Page " & CStr(i + 1)
            full = full + EstimateTabWidth(cap, 82!, 190!)
            tight = tight + EstimateTabWidth(cap, 40!, 190!)
            n = n + 1
        End If
    Next i
    If n = 0 Or full + 4! * n <= avail Then Exit Function
    TabScaleFor = (avail - 4! * n) / tight
    If TabScaleFor > 0.999! Then TabScaleFor = 0.999!
End Function
