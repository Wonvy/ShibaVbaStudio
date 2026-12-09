Option Explicit

' =============================================================================
' mod_LibPptText — PowerPoint 文本与跨平台字体处理库 (Windows & macOS)
' 常用功能：双端中文字体自动映射、批量统一字体字号、行距设置、全稿关键词替换、清理空段
' =============================================================================

' 返回当前操作系统推荐的无衬线中文字体（Mac 用 PingFang SC，Win 用 Microsoft YaHei UI）
Public Function PptText_PlatformFontName() As String
    #If Mac Then
        PptText_PlatformFontName = "PingFang SC"
    #Else
        PptText_PlatformFontName = "Microsoft YaHei UI"
    #End If
End Function

' 将选中图形的字体与字号统一（fontSize <= 0 时保持原字号）
Public Function PptText_UnifySelectionFont(Optional ByVal fontSize As Single = 0!, Optional ByVal fontName As String = "") As Long
    On Error Resume Next
    If PptShape_SelectionCount() = 0 Then Exit Function
    Dim targetFont As String
    targetFont = Trim$(fontName)
    If Len(targetFont) = 0 Then targetFont = PptText_PlatformFontName()

    Dim shp As Shape
    For Each shp In Application.ActiveWindow.Selection.ShapeRange
        If shp.HasTextFrame Then
            If shp.TextFrame.HasText Then
                With shp.TextFrame.TextRange.Font
                    .Name = targetFont
                    .NameFarEast = targetFont
                    If fontSize > 0! Then .Size = fontSize
                End With
                PptText_UnifySelectionFont = PptText_UnifySelectionFont + 1
            End If
        End If
    Next shp
    On Error GoTo 0
End Function

' 批量设置选中图形的段落倍行距（如 1.3 表示 1.3 倍行距）
Public Sub PptText_SetSelectionLineSpacing(ByVal lineMultiple As Single, Optional ByVal spaceAfterPt As Single = 6!)
    On Error Resume Next
    If PptShape_SelectionCount() = 0 Then Exit Sub
    Dim shp As Shape
    For Each shp In Application.ActiveWindow.Selection.ShapeRange
        If shp.HasTextFrame Then
            If shp.TextFrame.HasText Then
                With shp.TextFrame.TextRange.ParagraphFormat
                    .LineRuleWithin = msoTrue
                    .SpaceWithin = lineMultiple
                    .SpaceAfter = spaceAfterPt
                End With
            End If
        End If
    Next shp
    On Error GoTo 0
End Sub

' 在当前演示文稿所有幻灯片中批量查找并替换文本，返回替换次数
Public Function PptText_ReplaceAllInPresentation(ByVal findText As String, ByVal replaceWith As String) As Long
    On Error Resume Next
    If Len(findText) = 0 Then Exit Function
    If Application.Presentations.Count = 0 Then Exit Function

    Dim sld As Slide, shp As Shape, tr As TextRange, found As TextRange
    Dim hits As Long
    For Each sld In Application.ActivePresentation.Slides
        For Each shp In sld.Shapes
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    Set tr = shp.TextFrame.TextRange
                    Set found = tr.Replace(FindWhat:=findText, Replacewhat:=replaceWith, WholeWords:=msoFalse)
                    Do While Not found Is Nothing
                        hits = hits + 1
                        Set found = tr.Replace(FindWhat:=findText, Replacewhat:=replaceWith, After:=found.Start + Len(replaceWith) - 1, WholeWords:=msoFalse)
                    Loop
                End If
            End If
        Next shp
    Next sld
    PptText_ReplaceAllInPresentation = hits
    On Error GoTo 0
End Function

' 清理选中文本框中多余的空白段落
Public Function PptText_TrimEmptyParagraphs() As Long
    On Error Resume Next
    If PptShape_SelectionCount() = 0 Then Exit Function
    Dim shp As Shape, i As Long, pText As String
    For Each shp In Application.ActiveWindow.Selection.ShapeRange
        If shp.HasTextFrame Then
            If shp.TextFrame.HasText Then
                For i = shp.TextFrame.TextRange.Paragraphs.Count To 1 Step -1
                    pText = Str_TrimAll(shp.TextFrame.TextRange.Paragraphs(i).Text)
                    If Len(pText) = 0 Then
                        shp.TextFrame.TextRange.Paragraphs(i).Delete
                        PptText_TrimEmptyParagraphs = PptText_TrimEmptyParagraphs + 1
                    End If
                Next i
            End If
        End If
    Next shp
    On Error GoTo 0
End Function
