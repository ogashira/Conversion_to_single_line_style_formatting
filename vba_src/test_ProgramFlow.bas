Attribute VB_Name = "test_ProgramFlow"
Option Explicit

Sub test_programFlow()
    '実験Noのバリデーション
    Dim errorMessage As String
    errorMessage = test_Validation.test_validationTestNo()
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    ' NewMixQtyTableのインスタンスを生成する
    Dim baseMixTable As Variant
    Dim addMixTable As Variant

    Dim i As Integer
    Dim materialsQty As Object
    Dim newMixTable As test_NewMixTable

    With Sheets("test_作業用")
        baseMixTable = .range(BASE_MIX_TABLE).value
        addMixTable = .range(ADD_MIX_TABLE).value
    End With

    'baseMixTableのバリデーション
    errorMessage = test_Validation.test_validationBaseMixTable(baseMixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If
    'addMixTableのバリデーション
    errorMessage = test_Validation.test_validationAddMixTable(addMixTable, _
                                                               baseMixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    Set newMixTable = test_InstanceFactory.CreateNewMixTableInstance _
                                             (baseMixTable, addMixTable)

    ' SingleLineMixTableのインスタンスを生成する
    ' "サンプル作成条件コード"(MIX_STOP_STR)の列を取得する
    Dim singleLineMixTable As test_SingleLineMixTable
    Dim mixTable As Variant
    Dim mixStopCol As Integer
    With Sheets("test_実験データ")
        Dim cols As Variant
        Dim lastCol As Integer
        lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
        cols = .range(.Cells(1, 1), .Cells(1, lastCol)).value
        For i = 1 To UBound(cols, 2)
            If cols(1, i) = MIX_STOP_STR Then
                mixStopCol = i
                Exit For
            End If
        Next i

        mixTable = .range("A1").CurrentRegion.Resize _
                      (, mixStopCol - 1).value
    End With

    'mixTableのバリデーション
    errorMessage = test_Validation.test_validationSingleLineMixTable(mixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    Set singleLineMixTable = test_InstanceFactory.CreateSingleLineMixTableInstance _
                        (mixTable, mixStopCol, newMixTable)

    '初期状態のlastRowを取得しておく。後にここから下に縦罫線を引くために使用する
    Dim firstLastRow As Integer
    firstLastRow = Sheets("test_実験データ").Cells(Rows.Count, 2).End(xlUp).Row

    'missingMaterialsを作って、resultMaterialsCol_を完成させ、
    'missingMaterialsの要素数だけ、実験データの列を追加する
    call singleLineMixTable.addNewMaterials()
    
    '追加する配合のパーセントの配列をMixQtyCodeクラスに作る
    call singleLineMixTable.createNewMaterialsPercent()

    '作業用シートに、newMixTableのスタンダードミックスを表示する
    call singleLineMixTable.showStanderdMix()

    'materialsPercentとnewMaterialPercentで同じ配合がある場合は配合コード
    'materialsPercentと同じにする
    call singleLineMixTable.arrayComparison()

    'newMaterialsPercentの中だけで、重複する配合がある場合は、配合コードを同じにする
    call singleLineMixTable.arrayComparisonInNewMaterialsPercent()

    '実験データシートに、パーセント配合を表示する
    call singleLineMixTable.showMixPercent()

    '配合コードの列の右側に、サンプル作成条件コードの列の左右に、
    '最終列の左側に、縦罫線を引く
    call singleLineMixTable.drawBorders(firstLastRow)


    Dim newTableCol() As String
    newTableCol = newMixTable.getNewMaterialsCol()
    if HasElements.HasElements(newTableCol) then
        For i = LBound(newTableCol) To UBound(newTableCol)
            Debug.Print newTableCol(i)
        Next i
    End If 


    Dim instances() As MixQtyCode
    instances = newMixTable.getMixQtyCodes()
    if HasElements.HasElements(instances) then
        For i = LBound(instances) To UBound(instances)
            Debug.Print instances(i).getMaterialsPercent()("V-5510")
        Next i
    End If

    Debug.Print "--------------------"

    Dim tableCol() As String
    tableCol = singleLineMixTable.getMaterialsCol()
    if HasElements.HasElements(tableCol) then
        For i = LBound(tableCol) To UBound(tableCol)
            Debug.Print tableCol(i)
        Next i
    End If

    Dim j As Integer
    Dim mixPercentCodes() As MixPercentCode
    Dim materialsPercent() As Double
    mixPercentCodes = singleLineMixTable.getMixPercentCodes()
    if HasElements.HasElements(mixPercentCodes) then
        For i = LBound(mixPercentCodes) To UBound(mixPercentCodes)
            materialsPercent = mixPercentCodes(i).getMaterialsPercent()
            If HasElements.HasElements(materialsPercent) then
                For j = LBound(materialsPercent) To UBound(materialsPercent)
                    Debug.Print materialsPercent(j)
                Next j
            End If
        Next i
    End If
    
End Sub
