Attribute VB_Name = "Dprint"
Option Explicit

Sub showDic(ByRef dic As Object, ByRef shName As String, _
            ByRef rows As Long, ByRef cols As Long)
    
    
    Dim myKey As Variant
    
    With Sheets(shName)
        For Each myKey In dic
            .Cells(rows, cols) = myKey
            .Cells(rows, cols + 1) = dic(myKey)
            rows = rows + 1
        Next
    End With
End Sub

Sub printDic(ByRef dic As Object)
    Dim myKey As Variant
    For Each myKey In dic
        Debug.Print myKey & ": " & dic(myKey)
    Next myKey
End Sub
Sub printDicDic(ByRef dic As Object)
    Dim outKey As Variant
    Dim inKey As Variant
    
    For Each outKey In dic
        For Each inKey In dic.Item(outKey)
            Debug.Print outKey & ":" & inKey & ":" & dic.Item(outKey).Item(inKey)
        Next
    Next

End Sub
Sub printDicVec(ByRef dic As Object)
    Dim outKey As Variant
    Dim i As Integer
    
    For Each outKey In dic
        Debug.Print outKey & ": ";
        For i = 0 To UBound(dic(outKey))
            Debug.Print dic(outKey)(i) & ", ";
        Next i
        Debug.Print
    Next outKey
End Sub


Sub printIntVec(ByRef vec() As Integer)
'integerÇÃàÍéüå≥îzóÒÇàÛç¸Ç∑ÇÈ

    Dim i As Integer
    For i = LBound(vec) To UBound(vec)
        Debug.Print vec(i) & ", ";
    Next i
    Debug.Print
    
End Sub

Sub printArrMtx(ByRef arr As Variant)
'ìÒéüå≥îzóÒÇàÛç¸Ç∑ÇÈ

    Dim i As Integer
    Dim j As Integer
    For i = LBound(arr, 1) To UBound(arr, 1)
        For j = LBound(arr, 2) To UBound(arr, 2)
            Debug.Print arr(i, j) & ", ";
        Next j
        Debug.Print
    Next i
End Sub

'Sub PrintArrStruct(ByRef table() As ps)
'    If (Not table) = -1 Then
'        Debug.Print "îzóÒÇ™ãÛÇ≈Ç∑"
'        Exit Sub
'    End If
'
'    Dim i As Integer
'    For i = 0 To UBound(table)
'        Debug.Print (table(i).parent & "," & table(i).child & "," & table(i).weight _
'                     & "," & table(i).newerPrice & "," & table(i).maxPrice)
'    Next i
'End Sub
