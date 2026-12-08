VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' TextBox / ComboBox 悬停橙色边框高亮处理器
' =============================================================================

Private WithEvents mTxt As MSForms.TextBox
Private WithEvents mCbo As MSForms.ComboBox
Private mHost As cls_ShibaFormHost
Private mIsCombo As Boolean
Private mIsHovered As Boolean

Public Sub AttachTextBox(ByVal txt As MSForms.TextBox, ByVal host As cls_ShibaFormHost)
    Set mTxt = txt
    Set mHost = host
    mIsCombo = False
    ApplyNormal
End Sub

Public Sub AttachComboBox(ByVal cbo As MSForms.ComboBox, ByVal host As cls_ShibaFormHost)
    Set mCbo = cbo
    Set mHost = host
    mIsCombo = True
    ApplyNormal
End Sub

Public Sub ApplyNormal()
    On Error Resume Next
    mIsHovered = False
    If mIsCombo Then
        If Not mCbo Is Nothing Then mCbo.BorderColor = ShibaUI_InputBorderColor()
    Else
        If Not mTxt Is Nothing Then mTxt.BorderColor = ShibaUI_InputBorderColor()
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyHover()
    On Error Resume Next
    If mIsHovered Then Exit Sub
    mIsHovered = True
    If Not mHost Is Nothing Then mHost.SetActiveHover Me
    If mIsCombo Then
        If Not mCbo Is Nothing Then mCbo.BorderColor = CLR_PRIMARY
    Else
        If Not mTxt Is Nothing Then mTxt.BorderColor = CLR_PRIMARY
    End If
    On Error GoTo 0
End Sub

Private Sub mTxt_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub

Private Sub mCbo_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ApplyHover
End Sub
