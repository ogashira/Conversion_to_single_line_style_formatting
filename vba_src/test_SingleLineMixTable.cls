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

'最初は実験データのデータのみ途中で作業用のデータが追加される
Private mixPercentCodes_() As MixPercentCode '存在しない場合は未初期化配列
Private materialsCol_() As String '存在しない場合は未初期化配列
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

    missingMaterials = getMissingMaterials_() '未初期化の可能性もある
    if Not HasElements.hasElements(missingMaterials) Then
        resultMaterialsCol_ = materialsCol_
        Exit Sub
    End If

    addCols = UBound(missingMaterials) - LBound(missingMaterials) + 1
    'TODO: 後で消す
    Debug.Print "missingMaterials: " & Join(missingMaterials, ", ")

    '列をmissingMaterialsの数だけ追加する
    with Sheets("test_実験データ")
        .Range(.Cells(1, mixStopCol_),.Cells(1, mixStopCol_ + addCols -1)). _
                                                        EntireColumn.Insert
    End With

    'resultMaterialsCol_を更新する
    if Not HasElements.hasElements(materialsCol_) Then
        'materialsCol_が未初期化の場合は、resultMaterialsCol_はmissingMaterialsになる
        resultMaterialsCol_ = missingMaterials
        Exit Sub
    End If
    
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
    if Not HasElements.hasElements(mixPercentCodes_) Then
        Exit Sub
    End If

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

    'materialsCol_が未初期化の場合は、newMaterialsの全ての要素がmissingMaterialsになる
    if Not HasElements.hasElements(materialsCol_) Then
        getMissingMaterials_ = newMaterials
        Exit Function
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

public Sub showStanderdMix()
    call newMixTable_.showStanderdMix()
End Sub


Public Sub createNewMaterialsPercent()
    'newMixTable_にresultMaterialsCol_を渡して、
    'newMaterialsPercent_を作成する
    call newMixTable_.createNewMaterialsPercent(resultMaterialsCol_)
End Sub

Public Sub showMixPercent()
    '実験データシートにMixPercentCodeとMixQtyCodeの各インスタンスの
    'materialsPercent, newMaterialsPercentを表示する
    '2次元配列用意して(resultArr)、MixPercentCodeとMixQtyCodeにデータを入れてもらう
    Dim i As Integer
    Dim resultArr() As Variant
    Dim mixQtycodesCnt As Integer
    Dim mixPercentCodesCnt As Integer
    Dim resultMaterilsColCnt As Integer
    Dim ubound1 As Integer
    dim ubound2 As Integer
    'mixQtyCodes_の要素数を取得する (追加する配合の行数)
    mixQtycodesCnt = newMixTable_.getMixQtyCodesCnt()
    if Not HasElements.hasElements(mixPercentCodes_) Then
        mixPercentCodesCnt = 0
    Else
        mixPercentCodesCnt = UBound(mixPercentCodes_) - _
                                         LBound(mixPercentCodes_) + 1
    End If
    if Not HasElements.hasElements(resultMaterialsCol_) Then
        resultMaterilsColCnt = 0
    Else
        resultMaterilsColCnt = UBound(resultMaterialsCol_) - _
                                         LBound(resultMaterialsCol_) + 1
    End If
    ubound1 = mixPercentCodesCnt + mixQtycodesCnt '1行目はヘッダー行
    ubound2 = BEFORE_MIX_COLS + resultMaterilsColCnt - 1
    Redim resultArr(0 To ubound1, 0 To ubound2)

    '既存の実験データをresultArrにコピーする
    resultArr(0, 0) = "date"
    resultArr(0, 1) = "test_no"
    resultArr(0, 2) = "配合コード"

    if HasElements.hasElements(resultMaterialsCol_) Then
        For i = LBound(resultMaterialsCol_) To UBound(resultMaterialsCol_)
            resultArr(0, BEFORE_MIX_COLS + i) = resultMaterialsCol_(i)
        Next i
    End If

    Dim resultArrRow As Integer
    resultArrRow = 1 'mixPercentCodesでインクリメントする
    if HasElements.hasElements(mixPercentCodes_) Then
        For i = LBound(mixPercentCodes_) To UBound(mixPercentCodes_)
            call mixPercentCodes_(i).fillInToResultArr(resultArr, resultArrRow)
        Next i
    End If

    '新しい配合コード(作業用)のデータをresultArrにコピーする
    call newMixTable_.fillInToResultArr(resultArr, resultArrRow)

    'resultArrを実験データシートに書き込む
    with Sheets("test_実験データ")
        .Cells(1, 1).Resize(UBound(resultArr, 1) + 1, _
                        UBound(resultArr, 2) + 1) = resultArr
    End With

End Sub

Public Sub drawBorders(ByVal firstLastRow As Integer)
    '実験データシートの配合コードの列の右側に、サンプル作成条件コードの列の左右に、
    
    '現在の最終行を取得する
    with Sheets("test_実験データ")
        Dim lastRow As Integer
        lastRow = .Cells(Rows.Count, 2).End(xlUp).Row

        if lastRow = firstLastRow Then
            '新しい配合コードが追加されていない場合は、縦罫線を引かない
            Exit Sub
        End If

        Dim lastCol As Integer
        Dim cols As Variant
        Dim mixStopCol As Integer
        lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
        cols = .range(.Cells(1, 1), .Cells(1, lastCol)).value
        Dim i As Integer
        For i = 1 To UBound(cols, 2)
            If cols(1, i) = MIX_STOP_STR Then
                mixStopCol = i
                Exit For
            End If
        Next i
        '配合コードの列の右側に
        .range(.Cells(firstLastRow +1, BEFORE_MIX_COLS), _
               .Cells(lastRow, BEFORE_MIX_COLS)). _
               Borders(xlEdgeRight).LineStyle = xlContinuous
        'サンプル作成条件コードの列の左右に
        .range(.Cells(firstLastRow +1, mixStopCol), _
               .Cells(lastRow, mixStopCol)). _
               Borders(xlEdgeRight).LineStyle = xlContinuous
        .range(.Cells(firstLastRow +1, mixStopCol), _
               .Cells(lastRow, mixStopCol)). _
               Borders(xlEdgeLeft).LineStyle = xlContinuous
        '最終列の左側に
        .range(.Cells(firstLastRow +1, lastCol), _
               .Cells(lastRow, lastCol)). _
               Borders(xlEdgeLeft).LineStyle = xlContinuous
        '最終行の下側に
        .range(.Cells(lastRow, 1), _
               .Cells(lastRow, lastCol)). _
               Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With
    
    '小数点以下２桁まで表示する
    call setNumberDigitToSecond(firstLastRow, mixStopCol)

End Sub

Private Sub setNumberDigitToSecond(ByVal firstLastRow As Integer, _
                                      ByVal mixStopCol As Integer)
     with Sheets("test_実験データ")
          Dim lastRow As Integer
          Dim lastCol As Integer
          lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
          lastRow = .Cells(Rows.Count, 2).End(xlUp).Row
          .range(.Cells(firstLastRow +1, BEFORE_MIX_COLS +1), _
                .Cells(lastRow, mixStopCol -1)). _
                NumberFormat = "0.00"
     End With
End Sub


public Sub arrayComparison()
    '配合の配列同士(materialsPercentとnewMaterialsPercent)を比較して、
    '一致する配列があったらnewMaterialsPercentのcodeName_を
    'materialsPercentのcodeName_と同じにする。
    if Not HasElements.hasElements(mixPercentCodes_) Then
        Exit Sub
    End If
    call newMixTable_.arrayComparison(mixPercentCodes_)

End Sub


Public Sub arrayComparisonInNewMaterialsPercent()
    '配合の配列(newMaterialsPercent)の中で重複する配合があるか
    'を調べて、重複する配合があった場合はcodeName_を同じにする
    call newMixTable_.arrayComparisonInNewMaterialsPercent()

End Sub
