VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaSubItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mItems As Collection
Private mParentItem As Object ' cls_ShibaListItem

Private Sub Class_Initialize()
    Set mItems = New Collection
End Sub

Private Sub Class_Terminate()
    Set mItems = Nothing
    Set mParentItem = Nothing
End Sub

Public Sub InitParent(ByVal parentItem As Object)
    Set mParentItem = parentItem
End Sub

Public Function Add(Optional ByVal Index As Variant, _
                    Optional ByVal Key As Variant, _
                    Optional ByVal Text As Variant = "", _
                    Optional ByVal ReportIcon As Variant, _
                    Optional ByVal TooltipText As Variant = "") As cls_ShibaSubItem
    Dim si As cls_ShibaSubItem
    Set si = New cls_ShibaSubItem
    si.InitParent mParentItem, mItems.Count + 1
    If Not IsMissing(Key) Then si.Key = CStr(Key)
    If Not IsMissing(TooltipText) Then si.TooltipText = CStr(TooltipText)
    If Len(si.Key) > 0 Then
        mItems.Add si, si.Key
    Else
        mItems.Add si
    End If
    si.Text = CStr(Text)
    Set Add = si
End Function

Public Sub EnsureCount(ByVal n As Long)
    Do While mItems.Count < n
        Add , , ""
    Loop
End Sub

Public Sub Clear()
    Set mItems = New Collection
    If Not mParentItem Is Nothing Then mParentItem.NotifyChanged
End Sub

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Property Get Item(ByVal Index As Variant) As cls_ShibaSubItem
Attribute Item.VB_UserMemId = 0
    If IsNumeric(Index) Then
        Dim idx As Long
        idx = CLng(Index)
        If idx > mItems.Count And idx <= 20 Then
            EnsureCount idx
        End If
    End If
    Set Item = mItems(Index)
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Property
