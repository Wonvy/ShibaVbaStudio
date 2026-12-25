VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaTabItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' 单个扁平选项卡项（服务于 cls_ShibaTabs，支持下划线页签与分段胶囊页签两种现代风格）
' =============================================================================

Private WithEvents mHit As MSForms.Label
Private mBg As MSForms.Label
Private mTxt As MSForms.Label
Private mIndicator As MSForms.Label
Private mOwner As Object          ' cls_ShibaTabs
Private mHost As cls_ShibaFormHost
Private mIndex As Long
Private mIsPill As Boolean
Private mActive As Boolean
Private mHovered As Boolean

Public Sub InitItem( _
    ByVal owner As Object, _
    ByVal host As cls_ShibaFormHost, _
    ByVal idx As Long, _
    ByVal isPill As Boolean, _
    ByVal bgLbl As MSForms.Label, _
    ByVal txtLbl As MSForms.Label, _
    ByVal indLbl As MSForms.Label, _
    ByVal hitLbl As MSForms.Label)

    Set mOwner = owner
    Set mHost = host
    mIndex = idx
    mIsPill = isPill
    Set mBg = bgLbl
    Set mTxt = txtLbl
    Set mIndicator = indLbl
    Set mHit = hitLbl
    ApplyState
End Sub

Public Sub SetActive(ByVal isActive As Boolean)
    mActive = isActive
    ApplyState
End Sub

Public Sub ApplyNormal()
    mHovered = False
    ApplyState
End Sub

Private Sub ApplyState()
    On Error Resume Next
    Dim bar As Long
    bar = IIf(mIsPill, ShibaUI_BarColor(), ShibaUI_BgColor())
    If mIsPill And mActive Then
        ShibaDraw_Plate mBg, ShibaUI_CardColor(), ShibaUI_BorderColor(), bar, 3.5!
    ElseIf mHovered And Not mActive Then
        ShibaDraw_Plate mBg, ShibaDraw_Mix(bar, ShibaUI_FgColor(), 0.06!), -1, bar, 4!
    Else
        ShibaDraw_Clear mBg
    End If
    If mActive Then
        mTxt.ForeColor = ShibaUI_AccentTextColor()
    ElseIf mHovered Then
        mTxt.ForeColor = ShibaUI_FgColor()
    Else
        mTxt.ForeColor = ShibaUI_MutedColor()
    End If
    If mTxt.Font.Bold <> mActive Then mTxt.Font.Bold = mActive
    If Not mIndicator Is Nothing Then
        mIndicator.Visible = mActive And Not mIsPill
        If mActive And Not mIsPill Then ShibaDraw_Plate mIndicator, CLR_PRIMARY, -1, bar, 99!
    End If
    On Error GoTo 0
End Sub

Private Sub mHit_Click()
    On Error Resume Next
    If Not mOwner Is Nothing Then
        mOwner.OnTabItemClicked mIndex
    End If
    On Error GoTo 0
End Sub

Private Sub mHit_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Not mHovered Then
        mHovered = True
        If Not mHost Is Nothing Then mHost.SetActiveHover Me
        ApplyState
    End If
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Set mHit = Nothing
    Set mBg = Nothing
    Set mTxt = Nothing
    Set mIndicator = Nothing
    Set mOwner = Nothing
    Set mHost = Nothing
    On Error GoTo 0
End Sub
