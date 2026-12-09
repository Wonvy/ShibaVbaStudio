Option Explicit

' =============================================================================
' mod_LibArray — 跨平台数组与集合算法库（零 Scripting.Dictionary，100% 兼容 Mac）
' 常用功能：判空、长度、包含检查、去重、快速排序（字符串 & 数值）、Collection 互转
' =============================================================================

Public Function Arr_IsInitialized(ByVal arr As Variant) As Boolean
    On Error GoTo notInit
    If Not IsArray(arr) Then Exit Function
    Dim ub As Long, lb As Long
    lb = LBound(arr)
    ub = UBound(arr)
    Arr_IsInitialized = (ub >= lb)
    Exit Function
notInit:
    Arr_IsInitialized = False
End Function

Public Function Arr_Length(ByVal arr As Variant) As Long
    If Not Arr_IsInitialized(arr) Then Exit Function
    Arr_Length = UBound(arr) - LBound(arr) + 1
End Function

Public Function Arr_Contains(ByVal arr As Variant, ByVal target As Variant, Optional ByVal ignoreCase As Boolean = True) As Boolean
    If Not Arr_IsInitialized(arr) Then Exit Function
    Dim i As Long
    For i = LBound(arr) To UBound(arr)
        If VarType(arr(i)) = vbString And VarType(target) = vbString Then
            If StrComp(CStr(arr(i)), CStr(target), IIf(ignoreCase, vbTextCompare, vbBinaryCompare)) = 0 Then
                Arr_Contains = True
                Exit Function
            End If
        ElseIf arr(i) = target Then
            Arr_Contains = True
            Exit Function
        End If
    Next i
End Function

' 使用内置 VBA.Collection 实现跨平台 O(n) 字符串数组去重（替代 Windows Scripting.Dictionary）
Public Function Arr_UniqueStrings(ByVal arr As Variant, Optional ByVal ignoreCase As Boolean = True) As Variant
    If Not Arr_IsInitialized(arr) Then
        Arr_UniqueStrings = Array()
        Exit Function
    End If

    Dim seen As Collection
    Set seen = New Collection
    Dim ordered As Collection
    Set ordered = New Collection

    Dim i As Long, itemVal As String, key As String
    For i = LBound(arr) To UBound(arr)
        itemVal = CStr(arr(i))
        key = IIf(ignoreCase, LCase$(itemVal), itemVal) & Chr$(0)
        On Error Resume Next
        seen.Add True, key
        If Err.Number = 0 Then
            ordered.Add itemVal
        Else
            Err.Clear
        End If
        On Error GoTo 0
    Next i

    Dim res() As String
    If ordered.Count = 0 Then
        Arr_UniqueStrings = Array()
        Exit Function
    End If
    ReDim res(0 To ordered.Count - 1)
    For i = 1 To ordered.Count
        res(i - 1) = CStr(ordered(i))
    Next i
    Arr_UniqueStrings = res
End Function

' 原地字符串快速排序（升序 / 降序）
Public Sub Arr_QuickSortStrings(ByRef arr As Variant, Optional ByVal ascending As Boolean = True)
    If Not Arr_IsInitialized(arr) Then Exit Sub
    QuickSortStrRange arr, LBound(arr), UBound(arr), ascending
End Sub

Private Sub QuickSortStrRange(ByRef arr As Variant, ByVal first As Long, ByVal last As Long, ByVal ascending As Boolean)
    Dim low As Long, high As Long
    Dim pivot As String, tmp As Variant
    low = first
    high = last
    pivot = CStr(arr((first + last) \ 2))

    Do While low <= high
        If ascending Then
            Do While StrComp(CStr(arr(low)), pivot, vbTextCompare) < 0: low = low + 1: Loop
            Do While StrComp(CStr(arr(high)), pivot, vbTextCompare) > 0: high = high - 1: Loop
        Else
            Do While StrComp(CStr(arr(low)), pivot, vbTextCompare) > 0: low = low + 1: Loop
            Do While StrComp(CStr(arr(high)), pivot, vbTextCompare) < 0: high = high - 1: Loop
        End If
        If low <= high Then
            tmp = arr(low)
            arr(low) = arr(high)
            arr(high) = tmp
            low = low + 1
            high = high - 1
        End If
    Loop

    If first < high Then QuickSortStrRange arr, first, high, ascending
    If low < last Then QuickSortStrRange arr, low, last, ascending
End Sub

' 原地数值快速排序
Public Sub Arr_QuickSortNumbers(ByRef arr As Variant, Optional ByVal ascending As Boolean = True)
    If Not Arr_IsInitialized(arr) Then Exit Sub
    QuickSortNumRange arr, LBound(arr), UBound(arr), ascending
End Sub

Private Sub QuickSortNumRange(ByRef arr As Variant, ByVal first As Long, ByVal last As Long, ByVal ascending As Boolean)
    Dim low As Long, high As Long
    Dim pivot As Double, tmp As Variant
    low = first
    high = last
    pivot = CDbl(arr((first + last) \ 2))

    Do While low <= high
        If ascending Then
            Do While CDbl(arr(low)) < pivot: low = low + 1: Loop
            Do While CDbl(arr(high)) > pivot: high = high - 1: Loop
        Else
            Do While CDbl(arr(low)) > pivot: low = low + 1: Loop
            Do While CDbl(arr(high)) < pivot: high = high - 1: Loop
        End If
        If low <= high Then
            tmp = arr(low)
            arr(low) = arr(high)
            arr(high) = tmp
            low = low + 1
            high = high - 1
        End If
    Loop

    If first < high Then QuickSortNumRange arr, first, high, ascending
    If low < last Then QuickSortNumRange arr, low, last, ascending
End Sub

' 安全检查 Collection 是否存在指定键
Public Function Col_HasKey(ByVal col As Collection, ByVal key As String) As Boolean
    On Error GoTo missing
    Dim v As Variant
    If IsObject(col(key)) Then
        Col_HasKey = True
    Else
        v = col(key)
        Col_HasKey = True
    End If
    Exit Function
missing:
    Err.Clear
    Col_HasKey = False
End Function
