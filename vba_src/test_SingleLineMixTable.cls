VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "test_SingleLineMixTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mixPercentCodes_() As MixPercentCode
Private materialsCol_() As String
Private mixStopCol_ As Integer
Private newMixTable_ As test_NewMixTable
Private resultMaterialsCol_() As String


Public Sub setMixPercentCodes(ByRef mixPercentCodes() As MixPercentCode)
    mixPercentCodes_ = mixPercentCodes
End Sub

Public Sub setMaterialsCol(ByRef materialsCol() As String)
    materialsCol_ = materialsCol
End Sub

Public Sub setNewMixTable(ByRef newMixTable As test_NewMixTable)
    Set newMixTable_ = newMixTable
End Sub

Public Sub setMixStopCol(ByVal mixStopCol As Integer)
    mixStopCol_ = mixStopCol
End Sub

Public Function getMixPercentCodes() As MixPercentCode()
    getMixPercentCodes = mixPercentCodes_
End Function

Public Function getMaterialsCol() As String()
    getMaterialsCol = materialsCol_
End Function


Public Sub addNewMaterials()
    Dim missingMaterials() As String
    Dim addCols As Integer
    missingMaterials = getMissingMaterials_()
    addCols = UBound(missingMaterials) - LBound(missingMaterials) + 1
    'TODO: 後で消す
    Debug.Print "missingMaterials: " & Join(missingMaterials, ", ")

    '列をmissingMaterialsの数だけ追加する
    with Sheets("test_実験データ")
        .Range(.Cells(1, mixStopCol_),.Cells(1, mixStopCol_ + addCols -1)). _
                                                        EntireColumn.Insert
    End With

    'resultMaterialsCol_を更新する
    Redim resultMaterialsCol_(0 To UBound(materialsCol_) + addCols)
    dim cnt As Integer
    dim i As Integer
    cnt = 0
    for i = LBound(materialsCol_) To UBound(materialsCol_)
        resultMaterialsCol_(cnt) = materialsCol_(i)
        cnt = cnt + 1
    Next i
    for i = LBound(missingMaterials) To UBound(missingMaterials)
        resultMaterialsCol_(cnt) = missingMaterials(i)
        cnt = cnt + 1
    Next i

    'TODO: 後で消す
    Debug.Print "resultMaterialsCol_: " & Join(resultMaterialsCol_, ", ")

    'MixPercentCodeの配列(materialsPercent_)を更新する
    For i = LBound(mixPercentCodes_) To UBound(mixPercentCodes_)
        call mixPercentCodes_(i).addNewMaterialsPercent(missingMaterials)
    Next i


End Sub



private Function getMissingMaterials_() As String()
    Dim i As Integer
    Dim j As Integer
    Dim cnt As Integer
    Dim isExist As Boolean
    Dim newMaterials() As String
    newMaterials = newMixTable_.getNewMaterialsCol()
    Dim missingMaterials() As String

    'newMaterialsが空または未初期化の場合は、missingMaterialsも未初期化配列を返す
    if Not HasElements.hasElements(newMaterials) Then
        getMissingMaterials_ = missingMaterials
        Exit Function
    End If  

    'materialsCol_が未初期化の場合は、materialsCol_を初期化する
    if Not HasElements.hasElements(materialsCol_) Then
        Redim materialsCol_(0)
    End If

    'newMaterialsの各要素がmaterialsCol_に存在するかを確認し、
    '存在しない場合はmissingMaterialsに追加する
    cnt = 0
    for i = LBound(newMaterials) To UBound(newMaterials)
        isExist = False
        for j = LBound(materialsCol_) To UBound(materialsCol_)
            If newMaterials(i) = materialsCol_(j) Then
                isExist = True
                Exit For
            End If
        Next j
        If Not isExist Then
            ReDim Preserve missingMaterials(cnt)
            missingMaterials(cnt) = newMaterials(i)
            cnt = cnt + 1
        End If
    Next i
    getMissingMaterials_ = missingMaterials

End Function
