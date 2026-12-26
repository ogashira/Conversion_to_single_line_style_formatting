VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MixPercentCode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private materialsPercent_() As Double '存在しない場合は未初期化配列
'[ 5.22, 25.24, ....]
Private codeName_ As String
Private testNo_ As String
Private testDate_ As String

Public Sub setMaterialsPercent(ByRef materialsPercent() As Double)
    materialsPercent_ = materialsPercent
End Sub

Public Sub setCodeName(ByVal codeName As String)
    codeName_ = codeName
End Sub

Public Sub setTestNo(ByVal testNo As String)
    testNo_ = testNo
End Sub

Public Sub setTestDate(ByVal testDate As String)
    testDate_ = testDate
End Sub

Public Function getMaterialsPercent() As Double()
    getMaterialsPercent = materialsPercent_
End Function

Public Sub addNewMaterialsPercent(ByRef missingMaterials () As String)
    Dim oldSize As Integer
    Dim newSize As Integer
    Dim i As Integer
    if Not HasElements.hasElements(missingMaterials) Then
        Exit Sub
    End If
    if Not HasElements.hasElements(materialsPercent_) Then
        Exit Sub
    End If
    if HasElements.hasElements(materialsPercent_) Then
        oldSize = UBound(materialsPercent_) - LBound(materialsPercent_) + 1
    End If
    'materialsPercent_の末尾にmissingMaterialsの要素数だけ0を追加する
    newSize = UBound(missingMaterials) - LBound(missingMaterials) + 1
    Redim Preserve materialsPercent_(0 To oldSize + newSize - 1)
    For i = 0 To newSize - 1
        materialsPercent_(oldSize + i) = 0
    Next i
End Sub


Public Sub fillInToResultArr(ByRef resultArr() As Variant, _
                                          ByRef resultArrRow As Integer)
    if Not HasElements.hasElements(materialsPercent_) Then
        Exit Sub
    End If

    Dim i As Integer
    resultArr(resultArrRow, 0) = testDate_
    resultArr(resultArrRow, 1) = testNo_
    resultArr(resultArrRow, 2) = codeName_
    For i = 0 To UBound(materialsPercent_)
        resultArr(resultArrRow, i + BEFORE_MIX_COLS) = materialsPercent_(i)
    Next i
    resultArrRow = resultArrRow + 1

End Sub


Public Function arrayComparison(ByRef newMaterialsPercent() As Double) _
                                                                As String
    '配合の配列同士(materialsPercentとnewMaterialsPercent)を比較して、
    '配列が一致したら、 codeName_を返す。配列が一致しなければ空文字を返す。
    arrayComparison = ""

    Dim i As Integer
    For i = LBound(materialsPercent_) To UBound(materialsPercent_)
         If WorksheetFunction.Round(CDec(materialsPercent_(i)), 7) <> _
            WorksheetFunction.Round(CDec(newMaterialsPercent(i)), 7) Then
            Exit Function
         End If
    Next i
    arrayComparison = codeName_

End Function
