Attribute VB_Name = "ProgramFlow"
Option Explicit
 
'base配合の先頭行
'Public Const STT_BASE_ROW As Integer = 3
'base配合の最終行
'Public Const LAST_BASE_ROW As Integer = 27
'standard配合の先頭行
'Public Const STT_STANDARD_ROW As Integer = 32
'standard配合の最終行
'Public Const LAST_STANDARD_ROW As Integer = 56
'standerd配合の配合名の行
'Public Const MIX_QTY_CODE_ROW As Integer = 31

'base配合の原料名の列
'Public Const BASE_MATERIAL_COL As Integer = 1
'最終列
'Public Const LAST_COL As Integer = 21
'standard配合の原料名の列
'Public Const ADD_MATERIAL_COL As Integer = 5
'standard配合の配合名の先頭列
'Public Const STT_MIX_QTY_CODE_COL As Integer = 6

Sub init_sheet()
'sheets("基本配合")の初期化
    With Sheets("作業用")
        .Activate
        .unprotect Password:="sowhat"
        .range(Cells(MIX_QTY_CODE_ROW, _
            STT_MIX_QTY_CODE_COL), _
            Cells(MIX_QTY_CODE_ROW, LAST_COL)).ClearContents
        .range(Cells(STT_STANDARD_ROW, _
            ADD_MATERIAL_COL), _
            Cells(LAST_STANDARD_ROW, ADD_MATERIAL_COL)).ClearContents
        .range(Cells(STT_STANDARD_ROW, _
            ADD_MATERIAL_COL), _
            Cells(LAST_STANDARD_ROW, _
            ADD_MATERIAL_COL)).ClearContents
    End With
End Sub


Sub programFlow()
    '実験Noのバリデーション
    Dim errorMessage As String
    errorMessage = Validation.validationTestNo()
    If errorMessage <> "" Then
        MsgBox errorMessage & "処理を中止します。"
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

    Set newMixTable = InstanceFactory.CreateNewMixTableInstance _
                                             (baseMixTable, addMixTable)

    ' SingleLineMixTableのインスタンスを生成する
    ' "サンプル作成条件コード"の列を取得する
    Dim singleLineMixTable As SingleLineMixTable
    Dim mixTable As Variant
    Dim sampleCreationConditionCodeCol As Integer
    With Sheets("実験データ")
        Dim cols As Variant
        Dim lastCol As Integer
        lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
        cols = .range(.Cells(1, 1), .Cells(1, lastCol)).value
        For i = 1 To UBound(cols, 2)
            If cols(1, i) = "サンプル作成条件コード" Then
                sampleCreationConditionCodeCol = i
                Exit For
            End If
        Next i

        mixTable = .range("A1").CurrentRegion.Resize _
                      (, sampleCreationConditionCodeCol - 1).value
    End With

    'mixTableのバリデーション
    errorMessage = Validation.validationSingleLineMixTable(mixTable)
    If errorMessage <> "" Then
        MsgBox errorMessage & "処理を中止します。"
        Exit Sub
    End If

    Set singleLineMixTable = InstanceFactory.CreateSingleLineMixTableInstance _
                                   (mixTable, sampleCreationConditionCodeCol)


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
    Dim materialsPercent() As Single
    mixPercentCodes = singleLineMixTable.getMixPercentCodes()
    if HasElements.HasElements(mixPercentCodes) then
        Debug.Print "mixPercentCodes" Ubound(mixPercentCodes) - LBound(mixPercentCodes) + 1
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


