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

Private mixQtyCodes_() As MixQtyCode
Private newMaterialsCol_() As String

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

    Sheets("test_作業用").range("e31").Resize(UBound(mixMtx, 1) + 1, UBound(mixMtx, 2) + 1).value = mixMtx

End Sub

