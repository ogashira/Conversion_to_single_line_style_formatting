VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MixQtyCode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private testNo_ As String
Private codeName_ As String
Private totalQty_ As Double
Private materialsQty_ As Object
' {"UL200": 0.5, "M-471": 15, ....}
Private materialsPercent_ As Object
'{"UL200": 5, "M-471": 45, ....}
Private newMaterialsPercent_() As Double
'[5.22, 25.24, ....]

Public Sub setMaterialsQty(ByVal materials As Object)
    Set materialsQty_ = materials
    Set materialsPercent_ = CreateObject("Scripting.Dictionary")
    Dim val As Double
    Dim key As Variant
    For Each key In materialsQty_
        val = materialsQty_(key) / totalQty_ * 100
        materialsPercent_.Add key, val
    Next key
End Sub

Public Sub setTestNo(ByVal testNo As String)
    testNo_ = testNo
End Sub

Public Sub setCodeName(ByVal codeName As String)
    codeName_ = codeName
End Sub

Public Sub setTotalQty(ByVal totalQty As Double)
    totalQty_ = totalQty
End Sub

Public Function getMaterialsQty() As Object
    Set getMaterialsQty = materialsQty_
End Function

Public Function getMaterialsPercent() As Object
    Set getMaterialsPercent = materialsPercent_
End Function

Public Sub fillInToMixMtx(ByRef mixMtx() As Variant, _
                          ByVal col As Integer)
    Dim i As Integer
    Dim key As Variant
    mixMtx(0, col) = codeName_
    For i= 1 To UBound(mixMtx, 1)
       mixMtx(i, col) = materialsQty_(mixMtx(i, 0)) 
    Next i
End Sub

Public Sub createNewMaterialsPercent(ByRef resultMaterialsCol() As String)
    'resultMaterialsCol()の順番に従って、materialsPercent_の値を
    'newMaterialsPercent_に格納する keyが存在しない場合は0を格納する
    Dim i As Integer
    Dim key As Variant
    Dim val As Double
    Redim newMaterialsPercent_(0 To UBound(resultMaterialsCol))
    i = 0
    For i = 0 To UBound(resultMaterialsCol)
        key = resultMaterialsCol(i)
        If materialsPercent_.Exists(key) Then
            val = materialsPercent_(key)
        Else
            val = 0
        End If
        newMaterialsPercent_(i) = val
    Next i
End Sub

Public Sub fillInToResultArr(ByRef resultArr() As Variant, _
                                          ByVal resultArrRow As Integer)
    Dim i As Integer
    resultArr(resultArrRow, 0) = ""
    resultArr(resultArrRow, 1) = testNo_
    resultArr(resultArrRow, 2) = codeName_
    For i = 0 To UBound(newMaterialsPercent_)
        resultArr(resultArrRow, i + BEFORE_MIX_COLS) = newMaterialsPercent_(i)
    Next i
End Sub


Public Sub arrayComparison(ByRef mixPercentCodes() As MixPercentCode)
    '配合の配列同士(materialsPercentとnewMaterialsPercent)を比較して、
    '一致する配列があったらnewMaterialsPercentのcodeName_を
    'materialsPercentのcodeName_と同じにする。
    Dim i As Integer
    Dim sameCodeName As String
    For i = UBound(mixPercentCodes) To LBound(mixPercentCodes) Step -1
        sameCodeName = mixPercentCodes(i).arrayComparison( _
                                                   newMaterialsPercent_)
        If sameCodeName <> "" Then
            codeName_ = sameCodeName
            Exit For
        End If
    Next i
End Sub


Public Sub arrayComparisonInNewMaterialsPercent( _
                                   mixQtyCodes As MixQtyCode)
    '引数mixQtyCodesは、一つ前のインっデックスのMixQtyCodeの
    'インスタンスである。
    '配合の配列(newMaterialsPercent)の中で重複する配合があるか
    'を調べて、重複する配合があった場合はcodeName_を同じにする
    if Not HasElements.hasElements(newMaterialsPercent_) Then
        Exit Sub
    End If
    Dim sameCodeName As String
    '一つ前のインデックスのMixQtyCodeのインスタンスのメソッドに
    'このインスタンスのnewMaterialsPercent_を渡して、
    '配列が一致するかどうかを調べてもらう
    sameCodeName = mixQtyCodes.arrayComparisonMyself(newMaterialsPercent_)
    If sameCodeName <> "" Then
        codeName_ = sameCodeName
    End If

End Sub


Public Function arrayComparisonMyself(ByRef newMaterialsPercent() As Double) _
                                                                As String
    '配合の配列同士(newMaterialsPercentとnewMaterialsPercent)を比較して、
    '配列が一致したら、 codeName_を返す。配列が一致しなければ空文字を返す。
    if Not HasElements.hasElements(newMaterialsPercent_) Then
        arrayComparisonMyself = ""
        Exit Function
    End If

    Dim i As Integer
    For i = LBound(newMaterialsPercent_) To UBound(newMaterialsPercent_)
         If WorksheetFunction.Round(CDec(newMaterialsPercent_(i)), 7) <> _
            WorksheetFunction.Round(CDec(newMaterialsPercent(i)), 7) Then
             Exit Function
         End If
    Next i
    arrayComparisonMyself = codeName_
End Function
