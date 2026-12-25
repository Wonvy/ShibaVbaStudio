VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaSwitch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 纯 MSForms 自绘现代开关控件（Switch / Toggle）
' 兼容 Windows & macOS Office，零 ActiveX 依赖
' =============================================================================

Public Event Change()
Public Event Click()

Private WithEvents mHost As MSForms.Frame
Private WithEvents mTrack As MSForms.Label
Private WithEvents mKnob As MSForms.Label
Private WithEvents mLabel As MSForms.Label

Private mName As String
Private mValue As Boolean
Private mEnabled As Boolean
Private mCaption As String
Private mReady As Boolean
Private mHot As Boolean

Private Sub Class_Initialize()
    mValue = False
    mEnabled = True
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mLabel = Nothing
    Set mKnob = Nothing
    Set mTrack = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub

Public Sub Attach(ByVal hostFrame As MSForms.Frame, _
                  Optional ByVal initVal As Boolean = False, _
                  Optional ByVal captionText As String = "", _
                  Optional ByVal logicalName As String = "")
    On Error Resume Next
    Set mHost = hostFrame
    mName = IIf(Len(logicalName) > 0, logicalName, hostFrame.Name)
    mValue = initVal
    mCaption = captionText
    mEnabled = hostFrame.Enabled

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

    Set mTrack = mHost.Controls.Add("Forms.Label.1", "shsw_trk", True)
    With mTrack
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BackStyle = fmBackStyleOpaque
    End With

    Set mKnob = mHost.Controls.Add("Forms.Label.1", "shsw_knb", True)
    With mKnob
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleOpaque
        .BackColor = CLR_WHITE
    End With

    Set mLabel = mHost.Controls.Add("Forms.Label.1", "shsw_lbl", True)
    With mLabel
        .Caption = mCaption
        .WordWrap = False
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .ForeColor = ShibaUI_FgColor()
        ShibaUI_ApplyFont mLabel
    End With

    mReady = True
    Redraw
    On Error GoTo 0
End Sub

Public Property Get Name() As String: Name = mName: End Property
Public Property Get Value() As Boolean: Value = mValue: End Property
Public Property Let Value(ByVal v As Boolean)
    If mValue <> v Then
        mValue = v
        Redraw
        RaiseEvent Change
    Else
        Redraw
    End If
End Property

Public Property Get Caption() As String: Caption = mCaption: End Property
Public Property Let Caption(ByVal v As String)
    mCaption = v
    If Not mLabel Is Nothing Then mLabel.Caption = v
End Property

Public Property Get Enabled() As Boolean: Enabled = mEnabled: End Property
Public Property Let Enabled(ByVal v As Boolean)
    mEnabled = v
    If Not mHost Is Nothing Then mHost.Enabled = v
    Redraw
End Property

Private Sub ToggleValue()
    If Not mEnabled Then Exit Sub
    mValue = Not mValue
    Redraw
    RaiseEvent Change
    RaiseEvent Click
End Sub

Private Sub mTrack_Click(): ToggleValue: End Sub
Private Sub mKnob_Click(): ToggleValue: End Sub
Private Sub mLabel_Click(): ToggleValue: End Sub
Private Sub mHost_Click(): ToggleValue: End Sub
Private Sub SetHot(ByVal v As Boolean)
    If mHot = v Or Not mEnabled Then Exit Sub
    mHot = v
    Redraw
End Sub
Private Sub mTrack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): SetHot True: End Sub
Private Sub mLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): SetHot True: End Sub
Private Sub mHost_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): SetHot False: End Sub
' 快速连点的第二下只有 DblClick
Private Sub mTrack_DblClick(ByVal Cancel As MSForms.ReturnBoolean): ToggleValue: End Sub
Private Sub mKnob_DblClick(ByVal Cancel As MSForms.ReturnBoolean): ToggleValue: End Sub
Private Sub mLabel_DblClick(ByVal Cancel As MSForms.ReturnBoolean): ToggleValue: End Sub
Private Sub mHost_DblClick(ByVal Cancel As MSForms.ReturnBoolean): ToggleValue: End Sub

Public Sub Redraw()
    On Error Resume Next
    If Not mReady Or mHost Is Nothing Then Exit Sub
    Dim w As Single, h As Single
    w = mHost.Width
    h = mHost.Height
    Dim swW As Single, swH As Single, topY As Single
    swH = IIf(h < 14, h, 14)
    swW = swH * 1.9
    If swW > w Then swW = w
    topY = (h - swH) / 2

    If ShibaDraw_Ready() Then
        ' 圆角胶囊 + 圆形滑钮，一张图画完
        Dim c As Long, k As Single, bg As Long
        bg = mHost.BackColor
        If mValue Then c = IIf(mHot, CLR_PRIMARY_HOVER, CLR_PRIMARY) Else c = ShibaDraw_Mix(bg, ShibaUI_FgColor(), IIf(mHot, 0.36!, 0.26!))
        If Not mEnabled Then c = ShibaDraw_Mix(bg, ShibaUI_FgColor(), IIf(mValue, 0.22!, 0.12!))
        mTrack.Move 0, ShibaDraw_Snap(topY), swW, swH
        k = swH / 2!
        If ShibaDraw_Begin("W" & c & mValue, swW, swH, bg) Then
            ShibaDraw_Box 0, 0, swW, swH, 99, c
            ShibaDraw_Dot IIf(mValue, swW - k, k), k, k - 2!, CLR_WHITE
            ShibaDraw_Show mTrack, bg
        End If
        mKnob.Visible = False
        GoTo drawText
    End If
    mTrack.Move 0, topY, swW, swH
    If mValue Then
        mTrack.BackColor = IIf(mEnabled, CLR_PRIMARY, ShibaUI_TrackColor())
        mTrack.BorderColor = IIf(mEnabled, CLR_PRIMARY, ShibaUI_BorderColor())
    Else
        mTrack.BackColor = ShibaUI_TrackColor()
        mTrack.BorderColor = ShibaUI_BorderColor()
    End If

    Dim knobSize As Single
    knobSize = swH - 4
    If knobSize < 4 Then knobSize = 4
    Dim knobX As Single
    knobX = IIf(mValue, swW - knobSize - 2, 2)
    mKnob.Move knobX, topY + 2, knobSize, knobSize

drawText:
    mLabel.ForeColor = IIf(mEnabled, ShibaUI_FgColor(), ShibaUI_MutedColor())
    If Len(mCaption) > 0 And w > swW + 6 Then
        mLabel.Visible = True
        mLabel.Move swW + 6, IIf(h > 13, (h - 12) / 2, 0), w - swW - 6, 13
    Else
        mLabel.Visible = False
    End If
    On Error GoTo 0
End Sub
