VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cls_ShibaListItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mItems As Collection
Private mOwner As Object ' cls_ShibaListView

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

Public Function Add(Optional ByVal Index As Variant, _
                    Optional ByVal Key As Variant, _
                    Optional ByVal Text As Variant = "", _
                    Optional ByVal Icon As Variant, _
                    Optional ByVal SmallIcon As Variant) As cls_ShibaListItem
    Dim li As cls_ShibaListItem
    Set li = New cls_ShibaListItem
    If Not IsMissing(Key) Then li.Key = CStr(Key)

    If Len(li.Key) > 0 Then
        mItems.Add li, li.Key
    Else
        mItems.Add li
    End If
    li.InitOwner mOwner, mItems.Count
    If Not mOwner Is Nothing Then mOwner.OnItemAdded li
    li.Text = CStr(Text)

    Set Add = li
End Function

Public Sub Remove(ByVal Index As Variant)
    mItems.Remove Index
    Reindex
    If Not mOwner Is Nothing Then mOwner.Refresh
End Sub

Public Sub Clear()
    Set mItems = New Collection
    If Not mOwner Is Nothing Then mOwner.OnItemsCleared
End Sub

Public Property Get Count() As Long
    Count = mItems.Count
End Property

Public Property Get Item(ByVal Index As Variant) As cls_ShibaListItem
Attribute Item.VB_UserMemId = 0
    Set Item = mItems(Index)
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Property

' 按列排序（0 = 主文本，n = 第 n 个子项），稳定排序，保留 Key
Public Sub SortBy(ByVal colKey As Long, ByVal descending As Boolean)
    Dim n As Long, i As Long, j As Long
    n = mItems.Count
    If n < 2 Then Exit Sub
    Dim arr() As cls_ShibaListItem, keys() As String
    ReDim arr(1 To n)
    ReDim keys(1 To n)
    For i = 1 To n
        Set arr(i) = mItems(i)
        If colKey <= 0 Then keys(i) = arr(i).Text Else keys(i) = arr(i).SubItems(colKey)
    Next i
    Dim tmpItem As cls_ShibaListItem, tmpKey As String, c As Long
    For i = 2 To n
        Set tmpItem = arr(i)
        tmpKey = keys(i)
        j = i - 1
        Do While j >= 1
            c = StrComp(keys(j), tmpKey, vbTextCompare)
            If descending Then c = -c
            If c <= 0 Then Exit Do
            Set arr(j + 1) = arr(j)
            keys(j + 1) = keys(j)
            j = j - 1
        Loop
        Set arr(j + 1) = tmpItem
        keys(j + 1) = tmpKey
    Next i
    Set mItems = New Collection
    For i = 1 To n
        If Len(arr(i).Key) > 0 Then
            mItems.Add arr(i), arr(i).Key
        Else
            mItems.Add arr(i)
        End If
    Next i
    Reindex
End Sub

Private Sub Reindex()
    Dim i As Long
    For i = 1 To mItems.Count
        mItems(i).Index = i
    Next i
End Sub
