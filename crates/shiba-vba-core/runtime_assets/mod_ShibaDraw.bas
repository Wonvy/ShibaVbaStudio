Attribute VB_Name = "mod_ShibaDraw"
Option Explicit

' =============================================================================
' 圆角抗锯齿绘制层：用系统自带的 GDI+ 画成位图，再作为 Label / Frame 的 Picture 显示。
' 只在 Windows 上可用；Mac 或 GDI+ 不可用时 ShibaDraw_Begin 返回 False，由各控件退回纯平直角样式。
' 坐标与尺寸一律用磅（与 MSForms 相同），按屏幕 DPI 换算成像素；相同内容只画一次。
' 用法：If ShibaDraw_Begin(key, w, h, surface) Then <画图元> : Set lbl.Picture = ShibaDraw_End()
' =============================================================================

#If Mac Then
#ElseIf VBA7 Then
    Private Type GdipStartupInput
        GdiplusVersion As Long
        DebugEventCallback As LongPtr
        SuppressBackgroundThread As Long
        SuppressExternalCodecs As Long
    End Type
    Private Type PicDesc
        cbSize As Long
        picType As Long
        hBmp As LongPtr
        hPal As LongPtr
    End Type
    Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (token As LongPtr, inp As GdipStartupInput, ByVal outp As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal w As Long, ByVal h As Long, ByVal stride As Long, ByVal fmt As Long, ByVal scan0 As LongPtr, bmp As LongPtr) As Long
    Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal img As LongPtr, g As LongPtr) As Long
    Private Declare PtrSafe Function GdipSetSmoothingMode Lib "gdiplus" (ByVal g As LongPtr, ByVal m As Long) As Long
    Private Declare PtrSafe Function GdipSetPixelOffsetMode Lib "gdiplus" (ByVal g As LongPtr, ByVal m As Long) As Long
    Private Declare PtrSafe Function GdipGraphicsClear Lib "gdiplus" (ByVal g As LongPtr, ByVal argb As Long) As Long
    Private Declare PtrSafe Function GdipCreateSolidFill Lib "gdiplus" (ByVal argb As Long, br As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeleteBrush Lib "gdiplus" (ByVal br As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreatePen1 Lib "gdiplus" (ByVal argb As Long, ByVal w As Single, ByVal unit As Long, pen As LongPtr) As Long
    Private Declare PtrSafe Function GdipSetPenLineJoin Lib "gdiplus" (ByVal pen As LongPtr, ByVal j As Long) As Long
    Private Declare PtrSafe Function GdipSetPenStartCap Lib "gdiplus" (ByVal pen As LongPtr, ByVal c As Long) As Long
    Private Declare PtrSafe Function GdipSetPenEndCap Lib "gdiplus" (ByVal pen As LongPtr, ByVal c As Long) As Long
    Private Declare PtrSafe Function GdipDeletePen Lib "gdiplus" (ByVal pen As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreatePath Lib "gdiplus" (ByVal mode As Long, path As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeletePath Lib "gdiplus" (ByVal path As LongPtr) As Long
    Private Declare PtrSafe Function GdipAddPathArc Lib "gdiplus" (ByVal path As LongPtr, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal a0 As Single, ByVal a1 As Single) As Long
    Private Declare PtrSafe Function GdipAddPathLine Lib "gdiplus" (ByVal path As LongPtr, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Long
    Private Declare PtrSafe Function GdipClosePathFigure Lib "gdiplus" (ByVal path As LongPtr) As Long
    Private Declare PtrSafe Function GdipFillPath Lib "gdiplus" (ByVal g As LongPtr, ByVal br As LongPtr, ByVal path As LongPtr) As Long
    Private Declare PtrSafe Function GdipDrawPath Lib "gdiplus" (ByVal g As LongPtr, ByVal pen As LongPtr, ByVal path As LongPtr) As Long
    Private Declare PtrSafe Function GdipDeleteGraphics Lib "gdiplus" (ByVal g As LongPtr) As Long
    Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal img As LongPtr) As Long
    Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bmp As LongPtr, hbm As LongPtr, ByVal argb As Long) As Long
    Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (pd As PicDesc, iid As Any, ByVal own As Long, pic As Any) As Long
    Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal h As LongPtr) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal h As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal h As LongPtr, ByVal dc As LongPtr) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal dc As LongPtr, ByVal i As Long) As Long

    Private mToken As LongPtr
    Private mBmp As LongPtr
    Private mGfx As LongPtr
#End If

Private mTried As Boolean
Private mReady As Boolean
Private mScale As Single          ' 每磅多少像素
Private mCache As Collection
Private mCached As Object         ' 命中缓存时直接返回的图片
Private mKey As String

Private Const CACHE_MAX As Long = 600

' 是否可以画圆角图。首次调用时初始化
Public Function ShibaDraw_Ready() As Boolean
    #If Mac Then
        ShibaDraw_Ready = False
    #ElseIf VBA7 Then
        If Not mTried Then
            mTried = True
            On Error GoTo bad
            Dim si As GdipStartupInput, dc As LongPtr
            si.GdiplusVersion = 1
            mReady = (GdiplusStartup(mToken, si, 0) = 0)
            dc = GetDC(0)
            mScale = GetDeviceCaps(dc, 88) / 72!
            ReleaseDC 0, dc
            If mScale <= 0 Then mScale = 96! / 72!
            Set mCache = New Collection
        End If
        ShibaDraw_Ready = mReady
        Exit Function
bad:
        mReady = False
    #End If
End Function

' 1 个屏幕像素等于多少磅
Public Function ShibaDraw_Px() As Single
    If ShibaDraw_Ready() Then ShibaDraw_Px = 1! / mScale Else ShibaDraw_Px = 0.75!
End Function

' 把磅值对齐到整像素，画出来的图才不会错位半个像素
Public Function ShibaDraw_Snap(ByVal pt As Single) As Single
    If ShibaDraw_Ready() Then ShibaDraw_Snap = CLng(pt * mScale) / mScale Else ShibaDraw_Snap = pt
End Function

' 开始一张 w x h 磅、底色为 surface 的图。返回 False：不能画，走纯平样式。
' key 相同且尺寸、底色相同的图已经画过时，后面的图元调用会被跳过
Public Function ShibaDraw_Begin(ByVal key As String, ByVal w As Single, ByVal h As Single, ByVal surface As Long) As Boolean
    #If Mac Then
        Exit Function
    #ElseIf VBA7 Then
        Dim pw As Long, ph As Long
        If Not ShibaDraw_Ready() Then Exit Function
        pw = CLng(w * mScale): ph = CLng(h * mScale)
        If pw < 1 Or ph < 1 Or pw > 4000 Or ph > 4000 Then Exit Function
        mKey = ""
        Set mCached = Nothing
        If Len(key) > 0 Then
            mKey = key & "|" & pw & "x" & ph & "|" & surface
            On Error Resume Next
            Set mCached = mCache(mKey)
            On Error GoTo 0
            If Not mCached Is Nothing Then ShibaDraw_Begin = True: Exit Function
        End If
        If GdipCreateBitmapFromScan0(pw, ph, 0, &H26200A, 0, mBmp) <> 0 Then Exit Function
        If GdipGetImageGraphicsContext(mBmp, mGfx) <> 0 Then GdipDisposeImage mBmp: mBmp = 0: Exit Function
        GdipSetSmoothingMode mGfx, 4
        GdipSetPixelOffsetMode mGfx, 4
        GdipGraphicsClear mGfx, Argb(surface)
        ShibaDraw_Begin = True
    #End If
End Function

' 结束绘制并返回图片
Public Function ShibaDraw_End() As Object
    #If Mac Then
        Exit Function
    #ElseIf VBA7 Then
        If Not mCached Is Nothing Then
            Set ShibaDraw_End = mCached
            Set mCached = Nothing
            Exit Function
        End If
        If mBmp = 0 Then Exit Function
        Dim hbm As LongPtr, pd As PicDesc, iid(0 To 3) As Long, pic As IUnknown
        GdipDeleteGraphics mGfx: mGfx = 0
        GdipCreateHBITMAPFromBitmap mBmp, hbm, &HFF000000
        GdipDisposeImage mBmp: mBmp = 0
        If hbm = 0 Then Exit Function
        pd.cbSize = LenB(pd): pd.picType = 1: pd.hBmp = hbm
        iid(0) = &H20400: iid(1) = 0: iid(2) = &HC0&: iid(3) = &H46000000   ' IID_IDispatch
        If OleCreatePictureIndirect(pd, iid(0), 1, pic) <> 0 Then DeleteObject hbm: Exit Function
        Set ShibaDraw_End = pic
        If Len(mKey) > 0 Then
            If mCache.Count >= CACHE_MAX Then Set mCache = New Collection
            On Error Resume Next
            mCache.Add pic, mKey
            On Error GoTo 0
        End If
    #End If
End Function

' 圆角矩形。fill / border 传 -1 表示不填充 / 不描边；bw 是 100% 缩放下的描边像素数；r 超过短边一半时画成胶囊
Public Sub ShibaDraw_Box(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal r As Single, ByVal fill As Long, Optional ByVal border As Long = -1, Optional ByVal bw As Single = 1!)
    #If Mac Then
    #ElseIf VBA7 Then
        If mGfx = 0 Or Not mCached Is Nothing Then Exit Sub
        Dim px As Single, py As Single, pw As Single, ph As Single, d As Single, path As LongPtr, b As LongPtr, i As Single
        px = CLng(x * mScale): py = CLng(y * mScale)
        pw = CLng((x + w) * mScale) - px: ph = CLng((y + h) * mScale) - py
        d = r * 2! * mScale
        If border >= 0 Then
            bw = CLng(bw * mScale * 0.75!) ' 描边随系统缩放变粗：100% 时 1 像素，200% 时 2 像素
            If bw < 1 Then bw = 1
            i = bw / 2!
        End If
        px = px + i: py = py + i: pw = pw - i * 2: ph = ph - i * 2
        If pw <= 0 Or ph <= 0 Then Exit Sub
        d = d - i * 2
        If d > pw Then d = pw
        If d > ph Then d = ph
        GdipCreatePath 0, path
        If d < 0.5 Then
            GdipAddPathLine path, px, py, px + pw, py
            GdipAddPathLine path, px + pw, py + ph, px, py + ph
        Else
            GdipAddPathArc path, px, py, d, d, 180, 90
            GdipAddPathArc path, px + pw - d, py, d, d, 270, 90
            GdipAddPathArc path, px + pw - d, py + ph - d, d, d, 0, 90
            GdipAddPathArc path, px, py + ph - d, d, d, 90, 90
        End If
        GdipClosePathFigure path
        If fill >= 0 Then
            GdipCreateSolidFill Argb(fill), b
            GdipFillPath mGfx, b, path
            GdipDeleteBrush b
        End If
        If border >= 0 Then
            GdipCreatePen1 Argb(border), bw, 2, b
            GdipDrawPath mGfx, b, path
            GdipDeletePen b
        End If
        GdipDeletePath path
    #End If
End Sub

' 折线（圆头圆角），pts = x1,y1,x2,y2,...；wPt 是线宽（磅）
Public Sub ShibaDraw_Line(ByVal clr As Long, ByVal wPt As Single, ParamArray pts() As Variant)
    #If Mac Then
    #ElseIf VBA7 Then
        If mGfx = 0 Or Not mCached Is Nothing Then Exit Sub
        Dim path As LongPtr, pen As LongPtr, i As Long
        GdipCreatePath 0, path
        For i = 0 To UBound(pts) - 3 Step 2
            GdipAddPathLine path, pts(i) * mScale, pts(i + 1) * mScale, pts(i + 2) * mScale, pts(i + 3) * mScale
        Next i
        GdipCreatePen1 Argb(clr), wPt * mScale, 2, pen
        GdipSetPenLineJoin pen, 2
        GdipSetPenStartCap pen, 2
        GdipSetPenEndCap pen, 2
        GdipDrawPath mGfx, pen, path
        GdipDeletePen pen
        GdipDeletePath path
    #End If
End Sub

' 细线箭头，中心 (cx, cy)，s 为半宽；dir：0 上 1 右 2 下 3 左
Public Sub ShibaDraw_Chevron(ByVal cx As Single, ByVal cy As Single, ByVal s As Single, ByVal dir As Long, ByVal clr As Long, Optional ByVal wPt As Single = 1.1!)
    Dim k As Single
    k = s * 0.5!
    Select Case dir
        Case 0: ShibaDraw_Line clr, wPt, cx - s, cy + k, cx, cy - k, cx + s, cy + k
        Case 1: ShibaDraw_Line clr, wPt, cx - k, cy - s, cx + k, cy, cx - k, cy + s
        Case 2: ShibaDraw_Line clr, wPt, cx - s, cy - k, cx, cy + k, cx + s, cy - k
        Case Else: ShibaDraw_Line clr, wPt, cx + k, cy - s, cx - k, cy, cx + k, cy + s
    End Select
End Sub

' 给 Label 画一张圆角底图；不能画时退回直角底色 + 细边框
Public Sub ShibaDraw_Plate(ByVal lbl As Object, ByVal fill As Long, ByVal border As Long, ByVal surface As Long, Optional ByVal radius As Single = 4!, Optional ByVal bw As Single = 1!)
    On Error Resume Next
    If ShibaDraw_Begin("P" & fill & "," & border & "," & radius & "," & bw, lbl.Width, lbl.Height, surface) Then
        ShibaDraw_Box 0, 0, lbl.Width, lbl.Height, radius, fill, border, bw
        ShibaDraw_Show lbl, surface
    Else
        lbl.BackStyle = 1
        lbl.BackColor = IIf(fill >= 0, fill, surface)
        lbl.BorderStyle = IIf(border >= 0, 1, 0)
        If border >= 0 Then lbl.BorderColor = border
    End If
    On Error GoTo 0
End Sub

' 结束当前图并放进 Label
Public Sub ShibaDraw_Show(ByVal lbl As Object, ByVal surface As Long)
    On Error Resume Next
    lbl.BorderStyle = 0
    lbl.BackStyle = 1
    If lbl.BackColor <> surface Then lbl.BackColor = surface
    lbl.PicturePosition = 12
    Set lbl.Picture = ShibaDraw_End()
    On Error GoTo 0
End Sub

' 新建一个空白透明的 Label 层
Public Function ShibaDraw_Layer(ByVal ctrls As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal vis As Boolean) As MSForms.Label
    On Error Resume Next
    Dim lb As MSForms.Label
    Set lb = ctrls.Add("Forms.Label.1", nm, vis)
    If lb Is Nothing Then Exit Function
    lb.Caption = ""
    lb.SpecialEffect = fmSpecialEffectFlat
    lb.BorderStyle = fmBorderStyleNone
    lb.BackStyle = fmBackStyleTransparent
    lb.Font.Name = ShibaUI_FontName()
    lb.Move l, t, w, h
    lb.Visible = vis
    lb.ZOrder 0
    Set ShibaDraw_Layer = lb
    On Error GoTo 0
End Function

' 去掉底图，恢复成透明层
Public Sub ShibaDraw_Clear(ByVal lbl As Object)
    On Error Resume Next
    Set lbl.Picture = Nothing
    lbl.BorderStyle = 0
    lbl.BackStyle = 0
    On Error GoTo 0
End Sub

' 给 Frame 画圆角卡片底图。headH > 0 时顶部这么高的一段用 headFill 填充（表头）
Public Function ShibaDraw_Card(ByVal fra As Object, ByVal fill As Long, ByVal border As Long, ByVal surface As Long, Optional ByVal radius As Single = 5!, Optional ByVal headH As Single = 0!, Optional ByVal headFill As Long = 0) As Boolean
    On Error Resume Next
    Dim w As Single, h As Single, p As Single
    w = fra.InsideWidth: h = fra.InsideHeight
    If w <= 0 Then w = fra.Width
    If h <= 0 Then h = fra.Height
    If Not ShibaDraw_Begin("C" & fill & "," & border & "," & radius & "," & headH & "," & headFill & Len(fra.Caption), w, h, surface) Then Exit Function
    p = ShibaDraw_Px()
    If Len(fra.Caption) > 0 Then h = Int(h / p) * p - p ' 有标题时客户区底部会少显示一像素
    ShibaDraw_Box 0, 0, w, h, radius, fill, border
    If headH > 0 Then
        p = 0.75!
        ShibaDraw_Box p, p, w - p * 2, headH - p, radius - p, headFill
        ShibaDraw_Box p, headH / 2!, w - p * 2, headH / 2!, 0, headFill
    End If
    fra.BorderStyle = 0
    fra.PictureAlignment = 0
    fra.PictureSizeMode = 0
    Set fra.Picture = ShibaDraw_End()
    ShibaDraw_Card = True
    On Error GoTo 0
End Function

' 勾选框 / 单选点，画满整个 Label。不能画圆角时退回字符
Public Sub ShibaDraw_Mark(ByVal lbl As Object, ByVal isRadio As Boolean, ByVal isOn As Boolean, ByVal ena As Boolean, ByVal hot As Boolean, ByVal surface As Long)
    On Error Resume Next
    Dim w As Single, f As Long, b As Long, r As Single
    w = lbl.Width
    If Not ena Then
        f = ShibaDraw_Mix(surface, ShibaUI_FgColor(), IIf(isOn, 0.28!, 0.05!))
        b = ShibaDraw_Mix(surface, ShibaUI_FgColor(), 0.2!)
    ElseIf isOn Then
        f = IIf(hot, CLR_PRIMARY_HOVER, CLR_PRIMARY)
        b = f
    Else
        f = IIf(hot, ShibaUI_SecHoverColor(), ShibaUI_CardColor())
        b = IIf(hot, CLR_PRIMARY, ShibaDraw_Mix(ShibaUI_CardColor(), ShibaUI_FgColor(), 0.42!))
    End If
    r = IIf(isRadio, 99!, 2.6!)
    If ShibaDraw_Begin("M" & isRadio & isOn & f & "," & b, w, lbl.Height, surface) Then
        ShibaDraw_Box 0, 0, w, lbl.Height, r, f, b
        If isOn And isRadio Then
            ShibaDraw_Dot w / 2!, lbl.Height / 2!, w * 0.19!, CLR_WHITE
        ElseIf isOn Then
            ShibaDraw_Line CLR_WHITE, w * 0.135!, w * 0.26!, w * 0.52!, w * 0.44!, w * 0.69!, w * 0.75!, w * 0.33!
        End If
        ShibaDraw_Show lbl, surface
    Else
        lbl.BackStyle = 0
        lbl.TextAlign = 2
        lbl.Font.Size = w * 0.95!
        If isRadio Then lbl.Caption = ChrW(IIf(isOn, &H25C9, &H25CB)) Else lbl.Caption = ChrW(IIf(isOn, &H2611, &H2610))
        lbl.ForeColor = IIf(isOn, f, b)
    End If
    On Error GoTo 0
End Sub

' 实心圆，圆心 (cx, cy)，半径 r；不做像素对齐，所以总是居中
Public Sub ShibaDraw_Dot(ByVal cx As Single, ByVal cy As Single, ByVal r As Single, ByVal clr As Long)
    #If Mac Then
    #ElseIf VBA7 Then
        If mGfx = 0 Or Not mCached Is Nothing Then Exit Sub
        Dim path As LongPtr, b As LongPtr
        GdipCreatePath 0, path
        GdipAddPathArc path, (cx - r) * mScale, (cy - r) * mScale, r * 2 * mScale, r * 2 * mScale, 0, 360
        GdipCreateSolidFill Argb(clr), b
        GdipFillPath mGfx, b, path
        GdipDeleteBrush b
        GdipDeletePath path
    #End If
End Sub

' 两种颜色按 t（0..1）混合
Public Function ShibaDraw_Mix(ByVal a As Long, ByVal b As Long, ByVal t As Single) As Long
    ShibaDraw_Mix = RGB((a And 255) * (1 - t) + (b And 255) * t, ((a \ 256) And 255) * (1 - t) + ((b \ 256) And 255) * t, ((a \ 65536) And 255) * (1 - t) + ((b \ 65536) And 255) * t)
End Function

Private Function Argb(ByVal clr As Long) As Long
    Dim r As Long, g As Long, b As Long
    If clr < 0 Then clr = &HF0F0F0
    r = clr And 255: g = (clr \ 256) And 255: b = (clr \ 65536) And 255
    Argb = &HFF000000 Or (r * 65536) Or (g * 256) Or b
End Function
