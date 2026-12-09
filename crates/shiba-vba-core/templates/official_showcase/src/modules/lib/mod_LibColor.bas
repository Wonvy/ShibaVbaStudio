Option Explicit

' =============================================================================
' mod_LibColor — 跨平台色彩与 HSL 工具库 (Windows & macOS 纯 VBA)
' 常用功能：Hex <-> RGB Long、颜色混合、提亮/变暗、WCAG 对比度文字色、RGB <-> HSL
' =============================================================================

' 将 "#E39123" 或 "E39123" 转为 VBA RGB Long（支持 3 位简写如 "#F90"）
Public Function Color_FromHex(ByVal hexCode As String) As Long
    Dim s As String
    s = UCase$(Trim$(hexCode))
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) = 3 Then
        s = Mid$(s, 1, 1) & Mid$(s, 1, 1) & Mid$(s, 2, 1) & Mid$(s, 2, 1) & Mid$(s, 3, 1) & Mid$(s, 3, 1)
    End If
    If Len(s) <> 6 Then
        Color_FromHex = RGB(39, 39, 42)
        Exit Function
    End If
    Dim r As Long, g As Long, b As Long
    r = Val("&H" & Mid$(s, 1, 2))
    g = Val("&H" & Mid$(s, 3, 2))
    b = Val("&H" & Mid$(s, 5, 2))
    Color_FromHex = RGB(r, g, b)
End Function

' 将 VBA RGB Long 转为标准 "#RRGGBB" 大写字符串
Public Function Color_ToHex(ByVal rgbColor As Long) As String
    Dim r As Long, g As Long, b As Long
    r = rgbColor And &HFF&
    g = (rgbColor \ &H100&) And &HFF&
    b = (rgbColor \ &H10000) And &HFF&
    Color_ToHex = "#" & Right$("0" & Hex$(r), 2) & Right$("0" & Hex$(g), 2) & Right$("0" & Hex$(b), 2)
End Function

' 按比例 t (0.0 ~ 1.0) 在两个颜色之间线性插值混合
Public Function Color_Blend(ByVal colorA As Long, ByVal colorB As Long, ByVal ratio As Double) As Long
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#
    Dim r1 As Long, g1 As Long, b1 As Long
    Dim r2 As Long, g2 As Long, b2 As Long
    r1 = colorA And &HFF&: g1 = (colorA \ &H100&) And &HFF&: b1 = (colorA \ &H10000) And &HFF&
    r2 = colorB And &HFF&: g2 = (colorB \ &H100&) And &HFF&: b2 = (colorB \ &H10000) And &HFF&
    Color_Blend = RGB( _
        CLng(r1 + (r2 - r1) * ratio), _
        CLng(g1 + (g2 - g1) * ratio), _
        CLng(b1 + (b2 - b1) * ratio))
End Function

' 提亮颜色（amount 取值 0.0 ~ 1.0，如 0.2 表示向白色混合 20%）
Public Function Color_Lighten(ByVal rgbColor As Long, ByVal amount As Double) As Long
    Color_Lighten = Color_Blend(rgbColor, RGB(255, 255, 255), amount)
End Function

' 变暗颜色（amount 取值 0.0 ~ 1.0，如 0.2 表示向黑色混合 20%）
Public Function Color_Darken(ByVal rgbColor As Long, ByVal amount As Double) As Long
    Color_Darken = Color_Blend(rgbColor, RGB(0, 0, 0), amount)
End Function

' 根据背景亮度自动返回高对比度前景色（纯白或柔和深炭）
Public Function Color_ContrastText(ByVal bgColor As Long) As Long
    Dim r As Long, g As Long, b As Long
    r = bgColor And &HFF&
    g = (bgColor \ &H100&) And &HFF&
    b = (bgColor \ &H10000) And &HFF&
    Dim luma As Double
    luma = 0.299 * r + 0.587 * g + 0.114 * b
    If luma < 150# Then
        Color_ContrastText = RGB(255, 255, 255)
    Else
        Color_ContrastText = RGB(39, 39, 42)
    End If
End Function

' RGB Long 转换为 HSL（H: 0~360, S: 0~1, L: 0~1）
Public Sub Color_RgbToHsl(ByVal rgbColor As Long, ByRef outH As Double, ByRef outS As Double, ByRef outL As Double)
    Dim r As Double, g As Double, b As Double
    r = (rgbColor And &HFF&) / 255#
    g = ((rgbColor \ &H100&) And &HFF&) / 255#
    b = ((rgbColor \ &H10000) And &HFF&) / 255#

    Dim maxC As Double, minC As Double, delta As Double
    maxC = r
    If g > maxC Then maxC = g
    If b > maxC Then maxC = b
    minC = r
    If g < minC Then minC = g
    If b < minC Then minC = b

    outL = (maxC + minC) / 2#
    delta = maxC - minC

    If delta < 0.00001 Then
        outH = 0#
        outS = 0#
    Else
        If outL < 0.5 Then
            outS = delta / (maxC + minC)
        Else
            outS = delta / (2# - maxC - minC)
        End If

        If maxC = r Then
            outH = ((g - b) / delta)
            If g < b Then outH = outH + 6#
        ElseIf maxC = g Then
            outH = ((b - r) / delta) + 2#
        Else
            outH = ((r - g) / delta) + 4#
        End If
        outH = outH * 60#
    End If
End Sub

' HSL 转换回 RGB Long（H: 0~360, S: 0~1, L: 0~1）
Public Function Color_HslToRgb(ByVal h As Double, ByVal s As Double, ByVal l As Double) As Long
    Dim c As Double, x As Double, m As Double
    Dim r1 As Double, g1 As Double, b1 As Double
    Do While h < 0#: h = h + 360#: Loop
    Do While h >= 360#: h = h - 360#: Loop

    c = (1# - Abs(2# * l - 1#)) * s
    x = c * (1# - Abs(((h / 60#) - Int(h / 120#) * 2#) - 1#))
    m = l - c / 2#

    If h < 60# Then
        r1 = c: g1 = x: b1 = 0#
    ElseIf h < 120# Then
        r1 = x: g1 = c: b1 = 0#
    ElseIf h < 180# Then
        r1 = 0#: g1 = c: b1 = x
    ElseIf h < 240# Then
        r1 = 0#: g1 = x: b1 = c
    ElseIf h < 300# Then
        r1 = x: g1 = 0#: b1 = c
    Else
        r1 = c: g1 = 0#: b1 = x
    End If

    Color_HslToRgb = RGB(CLng((r1 + m) * 255#), CLng((g1 + m) * 255#), CLng((b1 + m) * 255#))
End Function
