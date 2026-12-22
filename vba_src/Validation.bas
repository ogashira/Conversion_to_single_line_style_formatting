Attribute VB_Name = "Validation"
Option Explicit

Function validationTestNo()
    'テストNoの重複チェック
    Dim testNo As Integer
    testNo = Sheets("作業用").range("b1").value

    Dim lastRow As Integer
    lastRow = Sheets("実験データ").Cells(rows.Count, 1).End(xlUp).Row

    if lastRow < 2 Then
        validationTestNo = ""
        exit function
    End If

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
       UBound(mixTable, 2) < LBound(mixTable, 2) + MIX_START_PLUS Then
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

Function validationBaseMixTable(ByRef baseMixTable As Variant) As String
    Dim i As Integer
    Dim colName As String

    validationBaseMixTable = ""
    '配合が数値でない場合はエラー
    For i = LBound(baseMixTable, 1) + 1 To UBound(baseMixTable, 1) -1
        if IsNumeric(baseMixTable(i, 2)) = False Then
            validationBaseMixTable = "「作業用」シートのbase配合表の配合量に数値以外が入力されています。" 
            exit Function
        End If
    Next i

    '途中にスペースがある場合はエラー
    Dim isLastRow As Boolean
    isLastRow = False
    For i = Ubound(baseMixTable,1) -1  to Lbound(baseMixTable,1) +1 Step -1
        If baseMixTable(i, 1) <> "" Then
            isLastRow = True
        End If
        If isLastRow And (baseMixTable(i, 1) = "" or _
                         baseMixTable(i, 1) = " " or _
                         baseMixTable(i, 1) = "　") Then
             validationBaseMixTable = "「作業用」シートのbase配合表の原料名に空白行があります。"
             exit Function
        End If
    Next i

End Function


Function validationAddMixTable(ByRef addMixTable As Variant) As String
    Dim i As Integer
    Dim j As Integer
    Dim colName As String

    validationAddMixTable = ""
    '配合が数値でない場合はエラー
    For i = LBound(addMixTable, 1) + 1 To UBound(addMixTable, 1) -1
        for j = LBound(addMixTable, 2) + 1 To UBound(addMixTable, 2)
            if IsNumeric(addMixTable(i, j)) = False Then
                validationAddMixTable = "「作業用」シートの右配合表の配合量に数値以外が入力されています。" 
                exit Function
            End If  
        Next j
    Next i

End Function
