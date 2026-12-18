Attribute VB_Name = "Validation"
Option Explicit

Function validationTestNo()
    Dim testNo As Integer
    testNo = Sheets("作業用").range("b1").value

    Dim lastRow As Integer
    lastRow = Sheets("実験データ").Cells(rows.Count, 1).End(xlUp).Row
    Dim testNos As Variant
    testNos = Sheets("実験データ").range("b2:b" & lastRow).value

    Dim errorMessage As String
    errorMessage = ""

    Dim i As Integer
    For i = 1 To UBound(testNos, 1)
        Dim array_testNo() As String
        array_testNo = split(testNos(i, 1), "_")
        Dim testNoPart As Integer
        testNoPart = CInt(array_testNo(1))

        If testNoPart = testNo Then
            errorMessage = "入力した実験番号は既に存在します。"
        End If
    Next i
    validationTestNo = errorMessage

End Function

Function validationSingleLineMixTable(ByRef mixTable As Variant) As String
    Dim errorMessage As String
    Dim i As Integer
    Dim j As Integer
    Dim colName As String

    errorMessage = ""
    If UBound(mixTable, 1) >= 2 And _
       UBound(mixTable, 2) < LBound(mixTable, 2) + 3 Then
        errorMessage = "配合コードがあるのに、原料が入力されていません。"
    End If

    Dim isError As Boolean
    isError = False
    For i = LBound(mixTable, 1) To UBound(mixTable, 1)
        If isError Then Exit For
        For j = LBound(mixTable, 2) To UBound(mixTable, 2)
            If mixTable(i, j) = "" Then
                colName = split(Cells(1, j).Address, "$")(1)
                errorMessage = "「実験データ」シートにデータの抜けがあります (" _
                               & colName & CStr(i) & ")"
                isError = True
                Exit For
            End If
        Next j
    Next i

    validationSingleLineMixTable = errorMessage
End Function
