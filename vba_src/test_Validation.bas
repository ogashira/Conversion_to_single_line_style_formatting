Attribute VB_Name = "test_Validation"
Option Explicit

Function test_validationTestNo()
    'テストNoの重複チェック
    Dim testNo As Integer
    testNo = Sheets("test_作業用").range(TEST_NO).value

    Dim lastRow As Integer
    Dim testNos As Variant
    With Sheets("test_実験データ")
        lastRow = .Cells(.Rows.Count, TEST_NO_COL).End(xlUp).Row

        if lastRow < 2 Then
            test_validationTestNo = ""
            exit function
        End If

        testNos = .range(.cells(1,TEST_NO_COL), .cells(lastRow, TEST_NO_COL)).value
    End With

    Dim errorMessage As String
    errorMessage = ""

    Dim i As Integer
    For i = 2 To UBound(testNos, 1)
        Dim array_testNo() As String
        array_testNo = split(testNos(i, 1), "_")
        Dim testNoPart As Integer
        testNoPart = CInt(array_testNo(1))

        If testNoPart = testNo Then
            errorMessage = "入力した実験番号は既に存在します。"
        End If
    Next i
    test_validationTestNo = errorMessage

End Function

Function test_validationSingleLineMixTable(ByRef mixTable As Variant) As String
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

    test_validationSingleLineMixTable = errorMessage
End Function

Function test_validationBaseMixTable(ByRef baseMixTable As Variant) As String
    Dim i As Integer
    Dim colName As String

    test_validationBaseMixTable = ""
    '配合が数値でない場合はエラー
    For i = LBound(baseMixTable, 1) + 1 To UBound(baseMixTable, 1) -1
        if IsNumeric(baseMixTable(i, 2)) = False Then
            test_validationBaseMixTable = "「作業用」シートのbase配合表の配合量に数値以外が入力されています。" 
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
             test_validationBaseMixTable = "「作業用」シートのbase配合表の原料名に空白行があります。"
             exit Function
        End If
    Next i

End Function


Function test_validationAddMixTable(ByRef addMixTable As Variant, _
                                    ByRef baseMixTable) As String
    Dim i As Integer
    Dim j As Integer
    Dim colName As String

    test_validationAddMixTable = ""
    '配合が数値でない場合はエラー
    For i = LBound(addMixTable, 1) + 1 To UBound(addMixTable, 1) -1
        for j = LBound(addMixTable, 2) + 1 To UBound(addMixTable, 2)
            if IsNumeric(addMixTable(i, j)) = False Then
                test_validationAddMixTable = "「作業用」シートの右配合表の配合量に数値以外が入力されています。" 
                exit Function
            End If  
        Next j
    Next i

    'addMixTableのbase配合に数値があるのに、baseMixTableの配合量が0の場合はエラー
    Dim isExistNonZeroQty As Boolean
    isExistNonZeroQty = False
    For j = LBound(addMixTable, 2) + 1 To UBound(addMixTable, 2)
        If IsNumeric(addMixTable(2, j)) Then
            If addMixTable(2, j) > 0 Then
                isExistNonZeroQty = True
                Exit For
            End If
        End If
    Next j
    If isExistNonZeroQty Then
        Dim baseTotalQty As Double
        baseTotalQty = baseMixTable(UBound(baseMixTable, 1), 2)
        If baseTotalQty <= 0 Then
            test_validationAddMixTable = "「作業用」シートの右配合表にbase配合が入力されていますが、" & _
                                    "左配合表のbase配合量が0です。"
            exit Function
        End If
    End If

End Function
