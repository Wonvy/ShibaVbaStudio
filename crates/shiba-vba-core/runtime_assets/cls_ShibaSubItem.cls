VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaSubItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mText As String
Public Index As Long
Public Key As String
Public ForeColor As Long
Public Bold As Boolean
Public TooltipText As String
Public Tag As String

Private mParentItem As Object ' cls_ShibaListItem

Public Sub InitParent(ByVal parentItem As Object, ByVal subIdx As Long)
    Set mParentItem = parentItem
    Index = subIdx
End Sub

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Text = mText
End Property

Public Property Let Text(ByVal v As String)
    mText = v
    If Not mParentItem Is Nothing Then mParentItem.NotifyChanged
End Property
