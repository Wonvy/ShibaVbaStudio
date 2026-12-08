VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaListItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mText As String
Private mSelected As Boolean
Private mChecked As Boolean
Private mSubItems As cls_ShibaSubItems
Private mOwner As Object ' cls_ShibaListView

Public Index As Long
Public Key As String
Public ForeColor As Long
Public Bold As Boolean
Public TooltipText As String
Public Tag As String

Private Sub Class_Initialize()
    Set mSubItems = New cls_ShibaSubItems
    mSubItems.InitParent Me
End Sub

Private Sub Class_Terminate()
    Set mSubItems = Nothing
    Set mOwner = Nothing
End Sub

Public Sub InitOwner(ByVal owner As Object, ByVal rowIdx As Long)
    Set mOwner = owner
    Index = rowIdx
End Sub

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Text = mText
End Property

Public Property Let Text(ByVal v As String)
    mText = v
    NotifyChanged
End Property

Public Property Get ListSubItems() As cls_ShibaSubItems
    Set ListSubItems = mSubItems
End Property

Public Property Get SubItems(ByVal colIdx As Long) As String
    If colIdx < 1 Then Exit Property
    If colIdx <= mSubItems.Count Then
        SubItems = mSubItems.Item(colIdx).Text
    Else
        SubItems = ""
    End If
End Property

Public Property Let SubItems(ByVal colIdx As Long, ByVal v As String)
    If colIdx < 1 Then Exit Property
    mSubItems.EnsureCount colIdx
    mSubItems.Item(colIdx).Text = v
End Property

Public Property Get Selected() As Boolean
    Selected = mSelected
End Property

Public Property Let Selected(ByVal v As Boolean)
    mSelected = v
    If Not mOwner Is Nothing Then mOwner.SetRowSelected Index, v
End Property

Public Sub SyncSelectedInternal(ByVal v As Boolean)
    mSelected = v
End Sub

Public Property Get Checked() As Boolean
    Checked = mChecked
End Property

Public Property Let Checked(ByVal v As Boolean)
    mChecked = v
    If Not mOwner Is Nothing Then mOwner.SetRowChecked Index, v
End Property

Public Sub SyncCheckedInternal(ByVal v As Boolean)
    mChecked = v
End Sub

Public Sub NotifyChanged()
    If Not mOwner Is Nothing Then mOwner.SyncRow Index
End Sub
