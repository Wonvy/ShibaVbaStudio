Option Explicit

' =============================================================================
' mod_LibPptShape — PowerPoint 图形批量排版与现代网页风卡片绘制库 (Win & Mac)
' 常用功能：获取选中图形、对齐、等距分布、统一尺寸、不透明度/圆角批量调节、一键生成网页卡片
' =============================================================================

' 获取当前活动幻灯片（无活动演示文稿时返回 Nothing）
Public Function PptShape_ActiveSlide() As Slide
    On Error Resume Next
    If Application.Presentations.Count = 0 Then Exit Function
    Set PptShape_ActiveSlide = Application.ActiveWindow.View.Slide
    If PptShape_ActiveSlide Is Nothing Then
        If Application.ActivePresentation.Slides.Count > 0 Then
            Set PptShape_ActiveSlide = Application.ActivePresentation.Slides(1)
        End If
    End If
    If PptShape_ActiveSlide Is Nothing Then
        If Application.Presentations(1).Slides.Count > 0 Then
            Set PptShape_ActiveSlide = Application.Presentations(1).Slides(1)
        End If
    End If
    On Error GoTo 0
End Function

' 返回当前选中的图形数量
Public Function PptShape_SelectionCount() As Long
    On Error Resume Next
    If Application.Presentations.Count = 0 Then Exit Function
    If Application.ActiveWindow.Selection.Type = ppSelectionShapes Then
        PptShape_SelectionCount = Application.ActiveWindow.Selection.ShapeRange.Count
    End If
    On Error GoTo 0
End Function

' 批量设置选中图形的填充不透明度（0 ~ 100，100 表示完全不透明）
Public Function PptShape_SetSelectionOpacity(ByVal opacityPercent As Long) As Long
    On Error Resume Next
    If PptShape_SelectionCount() = 0 Then Exit Function
    If opacityPercent < 0 Then opacityPercent = 0
    If opacityPercent > 100 Then opacityPercent = 100

    Dim trans As Single
    trans = CSng(1# - (opacityPercent / 100#))
    Dim shp As Shape
    For Each shp In Application.ActiveWindow.Selection.ShapeRange
        If shp.Fill.Visible = msoTrue Then
            shp.Fill.Transparency = trans
            PptShape_SetSelectionOpacity = PptShape_SetSelectionOpacity + 1
        End If
    Next shp
    On Error GoTo 0
End Function

' 批量调节选中圆角矩形的圆角半径（px 映射到 Adjustments(1)）
Public Function PptShape_SetSelectionCornerRadius(ByVal radiusPx As Long) As Long
    On Error Resume Next
    If PptShape_SelectionCount() = 0 Then Exit Function
    If radiusPx < 0 Then radiusPx = 0

    Dim shp As Shape, minSide As Single, ratio As Single
    For Each shp In Application.ActiveWindow.Selection.ShapeRange
        If shp.Adjustments.Count >= 1 Then
            minSide = IIf(shp.Width < shp.Height, shp.Width, shp.Height)
            If minSide > 1# Then
                ratio = CSng(radiusPx) / minSide
                If ratio > 0.5! Then ratio = 0.5!
                shp.Adjustments(1) = ratio
                PptShape_SetSelectionCornerRadius = PptShape_SetSelectionCornerRadius + 1
            End If
        End If
    Next shp
    On Error GoTo 0
End Function

' 对齐选中图形（mode: "left" / "center" / "right" / "top" / "middle" / "bottom"）
Public Sub PptShape_AlignSelection(ByVal mode As String)
    On Error Resume Next
    If PptShape_SelectionCount() < 2 Then Exit Sub
    Dim sr As ShapeRange
    Set sr = Application.ActiveWindow.Selection.ShapeRange
    Select Case LCase$(Trim$(mode))
        Case "left":   sr.Align msoAlignLefts, msoFalse
        Case "center": sr.Align msoAlignCenters, msoFalse
        Case "right":  sr.Align msoAlignRights, msoFalse
        Case "top":    sr.Align msoAlignTops, msoFalse
        Case "middle": sr.Align msoAlignMiddles, msoFalse
        Case "bottom": sr.Align msoAlignBottoms, msoFalse
    End Select
    On Error GoTo 0
End Sub

' 等距分布选中图形（axis: "horizontal" / "vertical"）
Public Sub PptShape_DistributeSelection(ByVal axis As String)
    On Error Resume Next
    If PptShape_SelectionCount() < 3 Then Exit Sub
    Dim sr As ShapeRange
    Set sr = Application.ActiveWindow.Selection.ShapeRange
    If LCase$(Trim$(axis)) = "vertical" Then
        sr.Distribute msoDistributeVertically, msoFalse
    Else
        sr.Distribute msoDistributeHorizontally, msoFalse
    End If
    On Error GoTo 0
End Sub

' 将所有选中图形统一为第一个选中图形的尺寸（或仅宽 / 仅高）
Public Sub PptShape_MatchFirstSize(Optional ByVal matchWidth As Boolean = True, Optional ByVal matchHeight As Boolean = True)
    On Error Resume Next
    If PptShape_SelectionCount() < 2 Then Exit Sub
    Dim sr As ShapeRange
    Set sr = Application.ActiveWindow.Selection.ShapeRange
    Dim baseW As Single, baseH As Single
    baseW = sr(1).Width
    baseH = sr(1).Height
    Dim i As Long
    For i = 2 To sr.Count
        If matchWidth Then sr(i).Width = baseW
        If matchHeight Then sr(i).Height = baseH
    Next i
    On Error GoTo 0
End Sub

' 在当前幻灯片绘制一张现代 SaaS 网页风信息卡片，返回生成元素数
Public Function PptShape_CreateWebCard( _
    ByVal titleText As String, _
    ByVal bodyText As String, _
    ByVal accentColor As Long, _
    Optional ByVal cornerRadiusPx As Long = 12, _
    Optional ByVal enableShadow As Boolean = True) As Long

    On Error GoTo failHandler
    Dim sld As Slide
    Set sld = PptShape_ActiveSlide()
    If sld Is Nothing Then Exit Function

    Dim uiFont As String
    uiFont = PptText_PlatformFontName()

    Dim cardLeft As Single, cardTop As Single, cardW As Single, cardH As Single
    cardLeft = 96!: cardTop = 96!: cardW = 360!: cardH = 196!

    ' 1. 纯白圆角卡片底板
    Dim cardBg As Shape
    Set cardBg = sld.Shapes.AddShape(msoShapeRoundedRectangle, cardLeft, cardTop, cardW, cardH)
    With cardBg
        .Name = "ShibaWebCard_Bg"
        If .Adjustments.Count >= 1 Then
            Dim adj As Single
            adj = CSng(cornerRadiusPx) / cardH
            If adj > 0.25! Then adj = 0.25!
            .Adjustments(1) = adj
        End If
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(224, 224, 230)
        .Line.Weight = 1!
        If enableShadow Then
            .Shadow.Visible = msoTrue
            .Shadow.Type = msoShadow21
            .Shadow.Blur = 14!
            .Shadow.OffsetY = 4!
            .Shadow.Transparency = 0.84!
        Else
            .Shadow.Visible = msoFalse
        End If
    End With

    ' 2. 顶部品牌强调彩条
    Dim accentBar As Shape
    Set accentBar = sld.Shapes.AddShape(msoShapeRectangle, cardLeft + 18!, cardTop + 18!, 44!, 5!)
    With accentBar
        .Name = "ShibaWebCard_Accent"
        .Fill.Solid
        .Fill.ForeColor.RGB = accentColor
        .Line.Visible = msoFalse
    End With

    ' 3. 右上角状态胶囊徽章
    Dim badge As Shape
    Set badge = sld.Shapes.AddShape(msoShapeRoundedRectangle, cardLeft + cardW - 106!, cardTop + 14!, 88!, 20!)
    With badge
        .Name = "ShibaWebCard_Badge"
        If .Adjustments.Count >= 1 Then .Adjustments(1) = 0.45!
        .Fill.Solid
        .Fill.ForeColor.RGB = Color_Lighten(accentColor, 0.85)
        .Line.Visible = msoFalse
        .TextFrame.TextRange.Text = "Win & Mac"
        .TextFrame.TextRange.ParagraphFormat.Alignment = ppAlignCenter
        .TextFrame.TextRange.Font.Name = uiFont
        .TextFrame.TextRange.Font.Size = 9
        .TextFrame.TextRange.Font.Bold = msoTrue
        .TextFrame.TextRange.Font.Color.RGB = Color_Darken(accentColor, 0.2)
    End With

    ' 4. 卡片标题与正文文本框
    Dim txtBox As Shape
    Set txtBox = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, cardLeft + 18!, cardTop + 40!, cardW - 36!, cardH - 54!)
    With txtBox
        .Name = "ShibaWebCard_Text"
        .TextFrame.WordWrap = msoTrue
        .TextFrame.MarginLeft = 0
        .TextFrame.MarginRight = 0
        .TextFrame.MarginTop = 0
        .TextFrame.TextRange.Text = titleText & vbCr & bodyText

        With .TextFrame.TextRange.Paragraphs(1).Font
            .Name = uiFont
            .NameFarEast = uiFont
            .Size = 16
            .Bold = msoTrue
            .Color.RGB = RGB(39, 39, 42)
        End With
        .TextFrame.TextRange.Paragraphs(1).ParagraphFormat.SpaceAfter = 8

        If .TextFrame.TextRange.Paragraphs.Count >= 2 Then
            With .TextFrame.TextRange.Paragraphs(2).Font
                .Name = uiFont
                .NameFarEast = uiFont
                .Size = 11
                .Bold = msoFalse
                .Color.RGB = RGB(113, 113, 122)
            End With
            .TextFrame.TextRange.Paragraphs(2).ParagraphFormat.LineRuleWithin = msoTrue
            .TextFrame.TextRange.Paragraphs(2).ParagraphFormat.SpaceWithin = 1.35!
        End If
    End With

    PptShape_CreateWebCard = 4
    Exit Function

failHandler:
    PptShape_CreateWebCard = 0
End Function
