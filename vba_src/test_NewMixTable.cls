VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "test_NewMixTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mixQtyCodes_() As MixQtyCode '存在しない場合は未初期化配列
Private newMaterialsCol_() As String '存在しない場合は未初期化配列

Public Sub setMixQtyCodes(ByRef mixQtyCodes() As MixQtyCode)
    mixQtyCodes_ = mixQtyCodes
End Sub

Public Sub setNewMaterialsCol(ByRef newMaterialsCol() As String)
    newMaterialsCol_ = newMaterialsCol
End Sub


Public Function getNewMaterialsCol() As String()
    getNewMaterialsCol = newMaterialsCol_
End Function


Public Function getMixQtyCodes() As MixQtyCode()
    getMixQtyCodes = mixQtyCodes_
End Function


Public Function getMixQtyCodesCnt() As Integer
    'resultArrのReDimのために必要なmixQtyCodes_の要素数を返す
    if Not HasElements.hasElements(mixQtyCodes_) Then
        getMixQtyCodesCnt = 0
        Exit Function
    End If
    getMixQtyCodesCnt = UBound(mixQtyCodes_) - LBound(mixQtyCodes_) + 1
End Function


Public Sub showStanderdMix()
    dim lastRow As Integer
    dim lastCol As Integer
    with Sheets("test_作業用")
        lastRow = .Cells(.Rows.Count, ADD_MATERIAL_COL).End(xlUp).Row
        if lastRow < STD_MIX_ROW Then
            lastRow = STD_MIX_ROW
        End If
        lastCol = .Cells(STD_MIX_ROW, .Columns.Count).End(xlToLeft).Column
        .range(.Cells(STD_MIX_ROW, ADD_MATERIAL_COL), _
                               .Cells(lastRow, lastCol)).ClearContents
    End With

    dim i As Integer
    Dim mixMtx() As Variant '0から始まる2次元配列

    if Not HasElements.hasElements(newMaterialsCol_) Then
        Exit Sub
    End If

    if Not HasElements.hasElements(mixQtyCodes_) Then
        Exit Sub
    End If

    '原料名列と配合コード行を含む2次元配列を作成する だから +1
    Redim mixMtx(UBound(newMaterialsCol_)+1, UBound(mixQtyCodes_)+1)
    mixMtx(0, 0) = "原料名"
    for i = 1 To UBound(mixMtx,1)
        mixMtx(i, 0) = newMaterialsCol_(i - 1)
    Next i
    dim fillCol As Integer
    fillCol = 1
    for i = 0 To UBound(mixQtyCodes_)
        call mixQtyCodes_(i).fillInToMixMtx(mixMtx, fillCol)
        fillCol = fillCol + 1
    Next i

    Sheets("test_作業用").range(STD_MIX_TABLE_CELL).Resize(UBound(mixMtx, 1) + 1, UBound(mixMtx, 2) + 1).value = mixMtx

End Sub

Public Sub createNewMaterialsPercent(ByRef resultMaterialsCol() As String)
    'mixQtyCodes_の各インスタンスに対して、resultMaterialsColの順番に従って
    'materialsPercent_の値をnewMaterialsPercent_に格納する
    'keyが存在しない場合は0を格納する
    if Not HasElements.hasElements(mixQtyCodes_) Then
        Exit Sub
    End If

    Dim i As Integer
    For i = LBound(mixQtyCodes_) To UBound(mixQtyCodes_)
        call mixQtyCodes_(i).createNewMaterialsPercent(resultMaterialsCol)
    Next i
End Sub

Public Sub fillInToResultArr(ByRef resultArr() As Variant, _
                                          ByRef resultArrRow As Integer)
    if Not HasElements.hasElements(mixQtyCodes_) Then
        Exit Sub
    End If

    Dim i As Integer
    For i = LBound(mixQtyCodes_) To UBound(mixQtyCodes_)
        call mixQtyCodes_(i).fillInToResultArr(resultArr, resultArrRow)
        resultArrRow = resultArrRow + 1
    Next i
End Sub


Public Sub arrayComparison(ByRef mixPercentCodes() As MixPercentCode)
    '配合の配列同士(materialsPercentとnewMaterialsPercent)を比較して、
    '一致する配列があったらnewMaterialsPercentのcodeName_を
    'materialsPercentのcodeName_と同じにする。
    if Not HasElements.hasElements(mixQtyCodes_) Then
        Exit Sub
    End If

    Dim i As Integer
    For i = LBound(mixQtyCodes_) To UBound(mixQtyCodes_)
        call mixQtyCodes_(i).arrayComparison(mixPercentCodes)
    Next i
End Sub

Public Sub arrayComparisonInNewMaterialsPercent()
    '配合の配列(newMaterialsPercent)の中で重複する配合があるか
    'を調べて、重複する配合があった場合はcodeName_を同じにする

    if Not HasElements.hasElements(mixQtyCodes_) Then
        Exit Sub
    End If

    Dim i As Integer
    Dim j As Integer
    For i = UBound(mixQtyCodes_) To LBound(mixQtyCodes_) + 1 Step -1
        For j = i - 1 To LBound(mixQtyCodes_) Step -1
            call mixQtyCodes_(i).arrayComparisonInNewMaterialsPercent(mixQtyCodes_(j)) 
        Next j
    Next i

End Sub
