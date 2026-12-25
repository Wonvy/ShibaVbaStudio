VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaColHeaders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mItems As Collection
Private mOwner As Object ' cls_ShibaListView
Private mDesign As Boolean ' 当前列来自设计器

Private Sub Class_Initialize()
    Set mItems = New Collection
End Sub

Private Sub Class_Terminate()
    Set mItems = Nothing
    Set mOwner = Nothing
End Sub

Public Sub InitOwner(ByVal owner As Object)
    Set mOwner = owner
End Sub

Public Sub AddDesign(ByVal Text As String, ByVal Width As Single)
    mDesign = False
    Add , , Text, Width
    mDesign = True
End Sub

Public Function Add(Optional ByVal Index As Variant, _
                    Optional ByVal Key As Variant, _
                    Optional ByVal Text As Variant = "", _
                    Optional ByVal Width As Variant = 80, _
                    Optional ByVal Alignment As Variant = 0, _
                    Optional ByVal Icon As Variant) As cls_ShibaColHeader
    Dim ch As cls_ShibaColHeader
    If mDesign Then Set mItems = New Collection: mDesign = False ' 代码定义的列替换设计器的列
    Set ch = New cls_ShibaColHeader
    ch.Text = CStr(Text)
    If IsNumeric(Width) Then ch.Width = CSng(Width) Else ch.Width = 80
    If IsNumeric(Alignment) Then ch.Alignment = CLng(Alignment)
    If Not IsMissing(Key) Then ch.Key = CStr(Key)

    If Len(ch.Key) > 0 Then
        mItems.Add ch, ch.Key
    Else
        mItems.Add ch
    End If
    ch.Index = mItems.Count
    ch.Position = ch.Index

    If Not mOwner Is Nothing Then mOwner.OnHeadersChanged
    Set Add = ch
End Function

Public Sub Clear()
    Set mItems = New Collection
    If Not mOwner Is Nothing Then mOwner.OnHeadersChanged
End Sub

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Property Get Item(ByVal Index As Variant) As cls_ShibaColHeader
Attribute Item.VB_UserMemId = 0
    Set Item = mItems(Index)
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Property
