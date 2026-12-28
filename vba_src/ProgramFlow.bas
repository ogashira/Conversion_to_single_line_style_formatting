Attribute VB_Name = "ProgramFlow"
Option Explicit
 
Sub programFlow()
    '実験Noのバリデーション
    Dim errorMessage As String
    errorMessage = Validation.validationTestNo()
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    ' NewMixQtyTableのインスタンスを生成する
    Dim baseMixTable As Variant
    Dim addMixTable As Variant

    Dim i As Integer
    Dim materialsQty As Object
    Dim newMixTable As newMixTable

    With Sheets("作業用")
        baseMixTable = .range(BASE_MIX_TABLE).value
        addMixTable = .range(ADD_MIX_TABLE).value
    End With

    'baseMixTableのバリデーション
    errorMessage = Validation.validationBaseMixTable(baseMixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If
    'addMixTableのバリデーション
    errorMessage = Validation.validationAddMixTable(addMixTable, _
                                                     baseMixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    Set newMixTable = InstanceFactory.CreateNewMixTableInstance _
                                             (baseMixTable, addMixTable)

    ' SingleLineMixTableのインスタンスを生成する
    ' "サンプル作成条件コード"(MIX_STOP_STR)の列を取得する
    Dim singleLineMixTable As SingleLineMixTable
    Dim mixTable As Variant
    Dim mixStopCol As Integer
    With Sheets("実験データ")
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
    errorMessage = Validation.validationSingleLineMixTable(mixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & vbCrLf & "処理を中止します。"
        Exit Sub
    End If

    Set singleLineMixTable = InstanceFactory.CreateSingleLineMixTableInstance _
                         (mixTable, mixStopCol, newMixTable)

    '初期状態のlastRowを取得しておく。後にここから下に縦罫線を引くために使用する
    Dim firstLastRow As Integer
    firstLastRow = Sheets("実験データ").Cells(Rows.Count, 2).End(xlUp).Row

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

    Sheets("実験データ").Activate
    Sheets("実験データ").range("A" & firstLastRow + 1).Select
    msgBox "配合を追加しました。"
    
End Sub
