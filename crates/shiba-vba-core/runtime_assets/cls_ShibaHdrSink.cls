VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaHdrSink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 表头点击转发（供 cls_ShibaListView 触发 ColumnClick 事件）
Private WithEvents mLbl As MSForms.Label
Private mOwner As Object
Private mIdx As Long

Public Sub Init(ByVal owner As Object, ByVal lbl As MSForms.Label, ByVal idx As Long)
    Set mOwner = owner
    Set mLbl = lbl
    mIdx = idx
End Sub

Private Sub mLbl_Click()
    On Error Resume Next
    If Not mOwner Is Nothing Then mOwner.OnHeaderClicked mIdx
End Sub

Private Sub Class_Terminate()
    Set mLbl = Nothing
    Set mOwner = Nothing
End Sub
