VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaReset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 容器与静态控件悬停复位器（鼠标离开按钮进入 Frame / Label / Image / MultiPage 时立刻复位）
' =============================================================================

Private WithEvents mFra As MSForms.Frame
Private WithEvents mLbl As MSForms.Label
Private WithEvents mImg As MSForms.Image
Private WithEvents mMp As MSForms.MultiPage
Private mHost As cls_ShibaFormHost

Public Function AttachControl(ByVal ctrl As Object, ByVal host As cls_ShibaFormHost) As Boolean
    On Error Resume Next
    Set mHost = host
    Select Case TypeName(ctrl)
        Case "Frame"
            Set mFra = ctrl
            AttachControl = True
        Case "Label"
            Set mLbl = ctrl
            AttachControl = True
        Case "Image"
            Set mImg = ctrl
            AttachControl = True
        Case "MultiPage"
            Set mMp = ctrl
            AttachControl = True
    End Select
    On Error GoTo 0
End Function

Private Sub TriggerReset()
    On Error Resume Next
    If Not mHost Is Nothing Then mHost.ResetHover
    On Error GoTo 0
End Sub

Private Sub mFra_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    TriggerReset
End Sub

Private Sub mLbl_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    TriggerReset
End Sub

Private Sub mImg_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    TriggerReset
End Sub

Private Sub mMp_MouseMove(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    TriggerReset
End Sub
