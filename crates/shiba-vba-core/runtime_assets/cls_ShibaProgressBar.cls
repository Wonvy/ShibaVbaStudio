VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaProgressBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 自绘扁平进度条（替代 Windows ActiveX MSComctlLib.ProgressBar）
' 兼容 Windows & macOS Office，支持平滑进度更新与可选百分比文案
' =============================================================================

Public Event Change()

Private mHost As MSForms.Frame
Private mTrack As MSForms.Label
Private mFill As MSForms.Label
Private mText As MSForms.Label

Private mName As String
Private mMin As Long
Private mMax As Long
Private mValue As Long
Private mShowText As Boolean
Private mReady As Boolean

Private Sub Class_Initialize()
    mMin = 0
    mMax = 100
    mValue = 0
    mShowText = True
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mText = Nothing
    Set mFill = Nothing
    Set mTrack = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub

Public Sub Attach(ByVal hostFrame As MSForms.Frame, _
                  Optional ByVal minVal As Long = 0, _
                  Optional ByVal maxVal As Long = 100, _
                  Optional ByVal initVal As Long = 0, _
                  Optional ByVal showText As Boolean = True, _
                  Optional ByVal logicalName As String = "")
    On Error Resume Next
    Set mHost = hostFrame
    If Len(logicalName) > 0 Then
        mName = logicalName
    Else
        mName = hostFrame.Name
    End If

    If maxVal < minVal Then maxVal = minVal
    mMin = minVal
    mMax = maxVal
    mValue = ClampVal(initVal)
    mShowText = showText

    Dim bgClr As Long
    bgClr = ShibaUI_SurfaceBehind(hostFrame)

    With mHost
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = bgClr
        .ScrollBars = fmScrollBarsNone
    End With

    Dim i As Long
    For i = mHost.Controls.Count - 1 To 0 Step -1
        mHost.Controls.Remove i
    Next i

    Set mTrack = mHost.Controls.Add("Forms.Label.1", "shpb_trk", True)
    With mTrack
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = ShibaUI_BorderColor()
        .BackStyle = fmBackStyleOpaque
        .BackColor = ShibaUI_TrackColor()
    End With

    Set mFill = mHost.Controls.Add("Forms.Label.1", "shpb_fil", True)
    With mFill
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = CLR_PRIMARY
    End With

    Set mText = mHost.Controls.Add("Forms.Label.1", "shpb_txt", True)
    With mText
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ForeColor = ShibaUI_FgColor()
        ShibaUI_ApplyFont mText
    End With

    mReady = True
    Redraw
    On Error GoTo 0
End Sub

Public Property Get Name() As String
    Name = mName
End Property

Public Property Get Min() As Long
    Min = mMin
End Property
Public Property Let Min(ByVal v As Long)
    mMin = v
    If mMax < mMin Then mMax = mMin
    mValue = ClampVal(mValue)
    Redraw
End Property

Public Property Get Max() As Long
    Max = mMax
End Property
Public Property Let Max(ByVal v As Long)
    mMax = v
    If mMin > mMax Then mMin = mMax
    mValue = ClampVal(mValue)
    Redraw
End Property

Public Property Get Value() As Long
    Value = mValue
End Property
Public Property Let Value(ByVal v As Long)
    Dim nv As Long
    nv = ClampVal(v)
    If nv <> mValue Then
        mValue = nv
        Redraw
        RaiseEvent Change
    Else
        Redraw
    End If
End Property

Public Property Get ShowText() As Boolean
    ShowText = mShowText
End Property
Public Property Let ShowText(ByVal v As Boolean)
    mShowText = v
    Redraw
End Property

Public Property Get Visible() As Boolean
    If Not mHost Is Nothing Then Visible = mHost.Visible
End Property
Public Property Let Visible(ByVal v As Boolean)
    If Not mHost Is Nothing Then mHost.Visible = v
End Property

Private Function ClampVal(ByVal v As Long) As Long
    If v < mMin Then v = mMin
    If v > mMax Then v = mMax
    ClampVal = v
End Function

Public Sub Redraw()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub
    Dim w As Single, h As Single
    w = mHost.Width
    h = mHost.Height
    If w < 8 Then w = 8
    If h < 6 Then h = 6

    mTrack.Move 0, 0, w, h
    Dim tc As Long
    tc = ShibaDraw_Mix(mHost.BackColor, ShibaUI_FgColor(), 0.13!)

    Dim ratio As Double
    If mMax > mMin Then
        ratio = CDbl(mValue - mMin) / CDbl(mMax - mMin)
    Else
        ratio = 0
    End If
    If ratio < 0 Then ratio = 0
    If ratio > 1 Then ratio = 1

    Dim fw As Single
    fw = CSng((w - 2) * ratio)
    If ShibaDraw_Ready() And fw > 0 And fw < h Then fw = h ' 圆头至少要一个圆那么宽
    If fw < 0 Then fw = 0
    mFill.Visible = (fw > 0.5)
    If mFill.Visible Then
        If ShibaDraw_Ready() Then
            mFill.Visible = False
        Else
            mFill.Move 1, 1, fw, IIf(h > 2, h - 2, h)
        End If
    End If

    If ShibaDraw_Begin("", w, h, mHost.BackColor) Then
        ShibaDraw_Box 0, 0, w, h, 99, tc
        If fw > 0.5 Then ShibaDraw_Box 0, 0, fw + IIf(ratio >= 1, 2, 0), h, 99, CLR_PRIMARY
        ShibaDraw_Show mTrack, mHost.BackColor
    End If

    mText.Visible = mShowText And (h >= 12)
    If mText.Visible Then
        Dim pct As Long
        pct = CLng(ratio * 100)
        mText.Caption = CStr(pct) & "%"
        mText.Move 0, IIf(h > 13, (h - 12) / 2, 0), w, 12
        If pct >= 55 Then
            mText.ForeColor = CLR_WHITE
        Else
            mText.ForeColor = ShibaUI_FgColor()
        End If
    End If
    On Error GoTo 0
End Sub
