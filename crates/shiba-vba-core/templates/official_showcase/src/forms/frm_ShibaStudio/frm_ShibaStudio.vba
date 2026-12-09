Option Explicit

' =============================================================================
' frm_ShibaStudio — ShibaVBA Studio 官方网页风跨平台全控件参考案例窗体
' 覆盖全部 19 类控件（5 类 Shiba 零 ActiveX 自绘 + 14 类标准 MSForms 原生控件）
' 编译时 ShibaIDE 会自动织入 ShibaUI_Attach 与全部自绘控件的 WithEvents 绑定。
' =============================================================================

Private mAccentHex As String
Private mNextRowSeq As Long

' ---- 1. 窗体初始化：填充下拉框、列表框、ShibaListView、微调器与滚动条 ----
Private Sub UserForm_Initialize()
    On Error Resume Next

    mAccentHex = "#E39123"
    mNextRowSeq = 7

    ' 主题配色下拉框 (ComboBox)
    With Me.cboTheme
        .Clear
        .AddItem "小柴暖橙 (Shiba Orange)"
        .AddItem "科技海蓝 (Ocean Blue)"
        .AddItem "翡翠极简 (Emerald SaaS)"
        .AddItem "极夜紫罗兰 (Indigo Studio)"
        .ListIndex = 0
    End With

    ' 网页卡片版式预设 (ListBox)
    With Me.lstPresets
        .Clear
        .AddItem "SaaS 数据看板卡片"
        .AddItem "产品发布 Hero Banner"
        .AddItem "双栏特性对比卡片"
        .AddItem "KPI 指标汇总条"
        .AddItem "深色代码演示窗口"
        .ListIndex = 0
    End With

    ' 原生微调器 (SpinButton) 与滚动条 (ScrollBar)
    With Me.spnFontSize
        .Min = 8
        .Max = 48
        .SmallChange = 2
        .Value = 16
    End With
    Me.txtFontSize.Text = "16"

    With Me.scrCanvasZoom
        .Min = 50
        .Max = 200
        .SmallChange = 5
        .LargeChange = 25
        .Value = 100
    End With
    Me.lblZoomVal.Caption = "100%"

    ' 初始化跨平台自绘多列表 (ShibaListView)
    InitLayersListView

    ' 同步初始指标标签
    Me.lblOpacityVal.Caption = CStr(sdrOpacity.Value) & "%"
    Me.lblRadiusVal.Caption = CStr(sdrCornerRadius.Value) & " px"
    UpdateStatus "就绪 · 已加载 19 类全量控件与 9 大跨平台 VBA 代码库"
    On Error GoTo 0
End Sub

Private Sub InitLayersListView()
    On Error Resume Next
    lvLayers.Checkboxes = True
    lvLayers.ColumnHeaders.Clear
    lvLayers.ListItems.Clear

    lvLayers.ColumnHeaders.Add , , "序号", 44
    lvLayers.ColumnHeaders.Add , , "代码库模块", 158
    lvLayers.ColumnHeaders.Add , , "分类", 94
    lvLayers.ColumnHeaders.Add , , "跨平台状态", 136

    AddLibraryRow "01", "mod_LibPptShape", "PPT 图形排版", "Win & Mac 就绪", True
    AddLibraryRow "02", "mod_LibPptText", "PPT 字体文本", "Win & Mac 就绪", True
    AddLibraryRow "03", "mod_LibColor", "色彩 / HSL", "Win & Mac 就绪", True
    AddLibraryRow "04", "mod_LibString", "字符串处理", "Win & Mac 就绪", True
    AddLibraryRow "05", "mod_LibArray", "数组 / 排序", "Win & Mac 就绪", True
    AddLibraryRow "06", "mod_LibJson / Http", "JSON & 网络", "Win & Mac 就绪", False
    UpdateLvCountBadge
    On Error GoTo 0
End Sub

Private Sub AddLibraryRow(ByVal seqText As String, ByVal modName As String, ByVal category As String, ByVal statusText As String, ByVal isChecked As Boolean)
    Dim li As cls_ShibaListItem
    Set li = lvLayers.ListItems.Add(, , seqText)
    li.SubItems(1) = modName
    li.SubItems(2) = category
    li.SubItems(3) = statusText
    li.Checked = isChecked
End Sub

Private Sub UpdateLvCountBadge()
    Me.lblBadgeLvCount.Caption = "共 " & CStr(lvLayers.ListItems.Count) & " 项"
End Sub

Private Sub UpdateStatus(ByVal msg As String)
    Me.lblStatusMsg.Caption = msg
End Sub

Private Sub AppendConsole(ByVal lineText As String)
    If Len(Me.txtLibConsole.Text) > 0 Then
        Me.txtLibConsole.Text = Me.txtLibConsole.Text & vbCrLf & lineText
    Else
        Me.txtLibConsole.Text = lineText
    End If
End Sub

' ---- 2. 左侧网页导航栏切换 MultiPage ----
Private Sub btnNavOverview_Click()
    Me.mpMain.Value = 0
    UpdateStatus "已切换到：仪表盘 & 视觉调优"
End Sub

Private Sub btnNavData_Click()
    Me.mpMain.Value = 1
    UpdateStatus "已切换到：数据表格 & 表单录入"
End Sub

Private Sub btnNavPlayground_Click()
    Me.mpMain.Value = 2
    UpdateStatus "已切换到：全控件沙箱 & 常用 VBA 代码库"
End Sub

Private Sub btnQuickCreateCard_Click()
    Dim titleText As String
    Dim bodyText As String
    titleText = Trim$(Me.txtCardTitle.Text)
    bodyText = Trim$(Me.txtCardBody.Text)
    If Len(titleText) = 0 Then titleText = "ShibaVBA 网页风展示卡片"

    Dim created As Long
    created = PptShape_CreateWebCard( _
        titleText, _
        bodyText, _
        Color_FromHex(mAccentHex), _
        CLng(sdrCornerRadius.Value), _
        swAutoShadow.Value)

    If created > 0 Then
        pbBuildTask.Value = 100
        UpdateStatus "已在当前幻灯片生成网页风展示卡片（含 " & CStr(created) & " 个元素）"
    Else
        UpdateStatus "请先打开一个演示文稿并选中幻灯片后再生成卡片"
    End If
End Sub

' ---- 3. Shiba 自绘控件实时联动事件 ----
Private Sub sdrOpacity_Scroll()
    Me.lblOpacityVal.Caption = CStr(sdrOpacity.Value) & "%"
    pbBuildTask.Value = sdrOpacity.Value
    If swLivePreview.Value Then
        PptShape_SetSelectionOpacity sdrOpacity.Value
    End If
    UpdateStatus "不透明度已调节为 " & CStr(sdrOpacity.Value) & "%"
End Sub

Private Sub sdrOpacity_Change()
    sdrOpacity_Scroll
End Sub

Private Sub sdrCornerRadius_Scroll()
    Me.lblRadiusVal.Caption = CStr(sdrCornerRadius.Value) & " px"
    If swLivePreview.Value Then
        PptShape_SetSelectionCornerRadius sdrCornerRadius.Value
    End If
    UpdateStatus "圆角半径已调节为 " & CStr(sdrCornerRadius.Value) & " px"
End Sub

Private Sub sdrCornerRadius_Change()
    sdrCornerRadius_Scroll
End Sub

Private Sub swLivePreview_Change()
    If swLivePreview.Value Then
        UpdateStatus "已开启：拖动滑块实时驱动 PowerPoint 选中图形"
    Else
        UpdateStatus "已关闭实时联动（点击底部应用按钮批量提交）"
    End If
End Sub

Private Sub swAutoShadow_Change()
    UpdateStatus "柔和阴影开关：" & IIf(swAutoShadow.Value, "已开启", "已关闭")
End Sub

' ---- 4. 主题下拉框与色块实时更新 ----
Private Sub cboTheme_Change()
    Select Case Me.cboTheme.ListIndex
        Case 0
            ApplyPalette "#E39123", "#1E1E24", "#10B981", "#007ACC"
        Case 1
            ApplyPalette "#007ACC", "#0F172A", "#38BDF8", "#6366F1"
        Case 2
            ApplyPalette "#10B981", "#18181B", "#34D399", "#F59E0B"
        Case 3
            ApplyPalette "#7C3AED", "#1E1B4B", "#EC4899", "#06B6D4"
    End Select
    UpdateStatus "已切换色板主题：" & Me.cboTheme.Text
End Sub

Private Sub ApplyPalette(ByVal c1 As String, ByVal c2 As String, ByVal c3 As String, ByVal c4 As String)
    mAccentHex = c1
    UpdateSwatch Me.lblSwatch1, c1
    UpdateSwatch Me.lblSwatch2, c2
    UpdateSwatch Me.lblSwatch3, c3
    UpdateSwatch Me.lblSwatch4, c4
    Me.lblAccentScore.ForeColor = Color_FromHex(c1)
    Me.lblAccentStat1.ForeColor = Color_FromHex(c1)
End Sub

Private Sub UpdateSwatch(ByVal lbl As MSForms.Label, ByVal hexCode As String)
    Dim rgbVal As Long
    rgbVal = Color_FromHex(hexCode)
    lbl.BackColor = rgbVal
    lbl.ForeColor = Color_ContrastText(rgbVal)
    lbl.Caption = hexCode
End Sub

' ---- 5. ShibaListView 增删改查交互 ----
Private Sub lvLayers_Click()
    Dim sel As cls_ShibaListItem
    Set sel = lvLayers.SelectedItem
    If Not sel Is Nothing Then
        Me.lblLvSelectedInfo.Caption = "当前选中：" & sel.SubItems(1)
        UpdateStatus "已选中列表项 #" & sel.Text & " — " & sel.SubItems(1)
    End If
End Sub

Private Sub btnAddLayer_Click()
    Dim seqStr As String
    seqStr = Str_PadLeft(CStr(mNextRowSeq), 2, "0")
    mNextRowSeq = mNextRowSeq + 1
    AddLibraryRow seqStr, "mod_CustomRule_" & seqStr, "用户自定义", "已新增", True
    UpdateLvCountBadge
    UpdateStatus "已向 ShibaListView 新增记录 #" & seqStr
End Sub

Private Sub btnToggleCheck_Click()
    Dim sel As cls_ShibaListItem
    Set sel = lvLayers.SelectedItem
    If sel Is Nothing Then
        UpdateStatus "请先在列表中点击选中一行"
        Exit Sub
    End If
    sel.Checked = Not sel.Checked
    UpdateStatus "已切换 " & sel.SubItems(1) & " 勾选状态为 " & CStr(sel.Checked)
End Sub

Private Sub btnDeleteLayer_Click()
    Dim sel As cls_ShibaListItem
    Set sel = lvLayers.SelectedItem
    If sel Is Nothing Then
        UpdateStatus "请先在列表中选中要删除的行"
        Exit Sub
    End If
    Dim delName As String
    delName = sel.SubItems(1)
    lvLayers.ListItems.Remove sel.Index
    UpdateLvCountBadge
    Me.lblLvSelectedInfo.Caption = "已删除：" & delName
    UpdateStatus "已从 ShibaListView 删除：" & delName
End Sub

' ---- 6. 原生 MSForms 控件交互 (TabStrip / SpinButton / ScrollBar / ToggleButton / ListBox) ----
Private Sub lstPresets_Click()
    If Me.lstPresets.ListIndex >= 0 Then
        Me.txtCardTitle.Text = Me.lstPresets.Text
        UpdateStatus "已载入版式预设：" & Me.lstPresets.Text
    End If
End Sub

Private Sub tglCompactMode_Click()
    If Me.tglCompactMode.Value Then
        Me.tglCompactMode.Caption = "✓ 紧凑模式已开启"
        UpdateStatus "ToggleButton：已启用紧凑预览模式"
    Else
        Me.tglCompactMode.Caption = "紧凑预览模式"
        UpdateStatus "ToggleButton：已恢复标准间距模式"
    End If
End Sub

Private Sub spnFontSize_Change()
    Me.txtFontSize.Text = CStr(Me.spnFontSize.Value)
    UpdateStatus "SpinButton：标题字号已调整为 " & Me.txtFontSize.Text & " pt"
End Sub

Private Sub scrCanvasZoom_Change()
    Me.lblZoomVal.Caption = CStr(Me.scrCanvasZoom.Value) & "%"
    UpdateStatus "ScrollBar：预览缩放比例 = " & Me.lblZoomVal.Caption
End Sub

Private Sub scrCanvasZoom_Scroll()
    scrCanvasZoom_Change
End Sub

Private Sub tsFilter_Change()
    Dim idx As Long
    idx = Me.tsFilter.SelectedItem.Index
    Select Case idx
        Case 0
            UpdateStatus "TabStrip：查看全部 9 大跨平台代码库"
        Case 1
            UpdateStatus "TabStrip：PPT 排版库 (mod_LibPptShape / mod_LibPptText)"
        Case 2
            UpdateStatus "TabStrip：基础算法库 (mod_LibColor / mod_LibString / mod_LibArray)"
        Case 3
            UpdateStatus "TabStrip：IO 与网络库 (mod_LibJson / mod_LibHttp / mod_LibFileIO)"
    End Select
End Sub

' ---- 7. 常用 VBA 代码库一键演练按钮 ----
Private Sub cmdRunSelfTest_Click()
    Me.mpMain.Value = 2
    Me.txtLibConsole.Text = "[SelfTest] 正在运行 9 大常用代码库全量校验..."
    Dim res As String
    res = QuickDemo_RunAllSelfTests()
    AppendConsole res
    UpdateStatus "代码库全量自检完成！"
End Sub

Private Sub btnDemoLibColor_Click()
    Dim baseClr As Long, lightClr As Long, darkClr As Long
    Dim h As Double, s As Double, l As Double
    baseClr = Color_FromHex(mAccentHex)
    lightClr = Color_Lighten(baseClr, 0.25)
    darkClr = Color_Darken(baseClr, 0.25)
    Color_RgbToHsl baseClr, h, s, l
    AppendConsole "[Color] Base=" & Color_ToHex(baseClr) & " | Lighten=" & Color_ToHex(lightClr) & _
                  " | Darken=" & Color_ToHex(darkClr) & " | HSL=(" & Format$(h, "0") & "," & Format$(s * 100, "0") & "%," & Format$(l * 100, "0") & "%)"
    UpdateStatus "Color / HSL 代码库调用成功"
End Sub

Private Sub btnDemoLibJson_Click()
    Dim arr As Variant
    arr = Array("mod_LibJson", "mod_LibColor", "mod_LibArray", "mod_LibColor")
    Dim uniq As Variant
    uniq = Arr_UniqueStrings(arr)
    Arr_QuickSortStrings uniq
    Dim joined As String
    joined = Str_Template("去重排序({0}项): {1} | 提取数字={2} | Slug={3}", _
                          Arr_Length(uniq), Join(uniq, ", "), Str_ExtractNumbers("Shiba v2027.1"), Str_Slugify("Shiba VBA Studio!"))
    AppendConsole "[String/Array] " & joined
    UpdateStatus "String / Array 代码库调用成功"
End Sub

Private Sub btnDemoLibFile_Click()
    Dim t As cls_ShibaTimer
    Set t = New cls_ShibaTimer
    t.StartTimer

    Dim payload As String
    payload = Json_BuildObject( _
        Array("project", "platform", "controls", "zeroActiveX"), _
        Array("ShibaVBA Studio", "Win & Mac", 19, True))

    Dim parsedName As String
    parsedName = Json_GetString(payload, "project")
    Dim elapsedMs As Double
    elapsedMs = t.ElapsedMs()

    AppendConsole "[JSON/Timer] JSON=" & payload & " | project=" & parsedName & " | 耗时=" & Format$(elapsedMs, "0.00") & "ms"
    UpdateStatus "JSON / Timer 代码库调用成功"
End Sub

Private Sub btnClearConsole_Click()
    Me.txtLibConsole.Text = ""
    UpdateStatus "演练终端已清空"
End Sub

' ---- 8. 底部操作栏（应用 / 重置 / 关闭） ----
Private Sub btnApplyAll_Click()
    On Error Resume Next
    Dim countShapes As Long
    countShapes = PptShape_SelectionCount()

    If countShapes > 0 Then
        PptShape_SetSelectionOpacity sdrOpacity.Value
        PptShape_SetSelectionCornerRadius sdrCornerRadius.Value

        If Me.optAlignLeft.Value Then
            PptShape_AlignSelection "left"
        ElseIf Me.optAlignCenter.Value Then
            PptShape_AlignSelection "center"
        ElseIf Me.optAlignGrid.Value Then
            PptShape_DistributeSelection "horizontal"
        End If

        If Me.chkSyncFont.Value Then
            PptText_UnifySelectionFont CLng(Val(Me.txtFontSize.Text))
        End If

        If Me.chkExportLog.Value Then
            FileIO_AppendLog "ShibaShowcase.log", "Applied style to " & CStr(countShapes) & " shapes, opacity=" & CStr(sdrOpacity.Value)
        End If

        pbBuildTask.Value = 100
        UpdateStatus "已成功应用样式到选中的 " & CStr(countShapes) & " 个 PowerPoint 图形！"
    Else
        btnQuickCreateCard_Click
    End If
    On Error GoTo 0
End Sub

Private Sub btnResetAll_Click()
    sdrOpacity.Value = 85
    sdrCornerRadius.Value = 12
    pbBuildTask.Value = 85
    swLivePreview.Value = True
    swAutoShadow.Value = True
    Me.cboTheme.ListIndex = 0
    Me.optAlignLeft.Value = True
    Me.chkSyncFont.Value = True
    Me.chkKeepRatio.Value = True
    Me.chkExportLog.Value = False
    Me.spnFontSize.Value = 16
    Me.scrCanvasZoom.Value = 100
    Me.tglCompactMode.Value = False
    Me.lblOpacityVal.Caption = "85%"
    Me.lblRadiusVal.Caption = "12 px"
    UpdateStatus "已将全部控件参数重置为官方默认值"
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ---- 9. 自动化体检接口（供实机 Office COM 验证使用） ----
Public Function ShibaShowcase_SelfCheck() As String
    ShibaShowcase_SelfCheck = "FORM_OK|Slider=" & CStr(sdrOpacity.Value) & _
        "|Radius=" & CStr(sdrCornerRadius.Value) & _
        "|Progress=" & CStr(pbBuildTask.Value) & _
        "|Switch=" & CStr(swLivePreview.Value) & _
        "|LvRows=" & CStr(lvLayers.ListItems.Count) & _
        "|Themes=" & CStr(Me.cboTheme.ListCount) & _
        "|Presets=" & CStr(Me.lstPresets.ListCount) & _
        "|Pages=" & CStr(Me.mpMain.Pages.Count) & _
        "|Tabs=" & CStr(Me.tsFilter.Tabs.Count)
End Function
