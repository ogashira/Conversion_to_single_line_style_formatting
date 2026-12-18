Attribute VB_Name = "InstanceFactory"
Option Explicit

Function CreateNewMixTableInstance(ByRef baseMixTable As Variant, _
                                  ByRef addMixTable As Variant) As newMixTable

    Dim cnt As Integer
    Dim i As Integer
    Dim materialsQty As Object

    cnt = 0
    For i = LBound(addMixTable, 2) + 1 To UBound(addMixTable, 2)

        If addMixTable(UBound(addMixTable, 1), i) <= 0 Then 'totalが0以上で実行
            GoTo ContinueLoop
        End If

        Set materialsQty = CreateObject("Scripting.Dictionary")

        Dim qty As Single
        If IsNumeric(addMixTable(2, i)) Then
            qty = addMixTable(2, i)
        Else
            qty = 0
        End If

        'まずはbase配合の原料名と数量を取得する
        Call createMaterialsQtyForBaseMaterials_(materialsQty, qty, baseMixTable)
        '次に添加配合の原料名と数量を取得する
        Call createMaterialsQtyForAddMaterials_(materialsQty, i, addMixTable)

        'ここからインスタンス生成
        Dim codeName As String
        Dim totalQty As Single
        codeName = range(TEST_NO) & addMixTable(1, i) 'TEST_NO="B2"の値を取得
        totalQty = addMixTable(UBound(addMixTable, 1), i)
            
        If materialsQty.Count = 0 Then
            GoTo ContinueLoop
        End If

        Dim mixQtyCodes() As MixQtyCode
        Dim mixQtyCodeInstance As MixQtyCode
        Set mixQtyCodeInstance = New MixQtyCode
        Call mixQtyCodeInstance.setCodeName(codeName)
        Call mixQtyCodeInstance.setTotalQty(totalQty)
        Call mixQtyCodeInstance.setMaterialsQty(materialsQty)
        ReDim Preserve mixQtyCodes(cnt)
        Set mixQtyCodes(cnt) = mixQtyCodeInstance
        cnt = cnt + 1

ContinueLoop:
    Next i

    Dim materials() As String
    Dim material As Variant
    '外側のForループでtotalが全て0だったら、materialsQtyが初期化されないので、ここで初期化する
    if materialsQty Is Nothing Then
        Set materialsQty = CreateObject("Scripting.Dictionary")
    End If
        
    'materialsQtyが空の場合は、materialsも未初期化配列を返す
    if materialsQty.Count > 0 then
        ReDim materials(materialsQty.Count - 1)
        cnt = 0
        For Each material In materialsQty.Keys()
            materials(cnt) = CStr(material)
            cnt = cnt + 1
        Next material
    End If


    Dim newMixTable As newMixTable
    Set newMixTable = New newMixTable
    Call newMixTable.setMixQtyCodes(mixQtyCodes)
    Call newMixTable.setNewMaterialsCol(materials)
    Set CreateNewMixTableInstance = newMixTable

End Function


Sub createMaterialsQtyForBaseMaterials_(ByRef materialsQty As Object, _
                                       ByVal qty As Single, _
                                       ByVal baseMixTable As Variant)
    'materialsQtyを作る {"UL200": 0.5, "M-471": 15, ....}
    'まずはbase配合の原料名と数量を取得する
    Dim baseTotal As Single
    Dim baseMaterial As String
    Dim baseMaterialQty As Single
    baseTotal = baseMixTable(UBound(baseMixTable, 1), 2)

    Dim i As Integer
    For i = LBound(baseMixTable, 1) + 1 To UBound(baseMixTable, 1) - 1
        If baseMixTable(i, 1) = "" Then
            Exit For
        End If

        baseMaterial = baseMixTable(i, 1)
        baseMaterialQty = baseMixTable(i, 2)
        If materialsQty.Exists(baseMaterial) Then
            materialsQty(baseMaterial) = _
                materialsQty(baseMaterial) + _
                qty / baseTotal * baseMaterialQty
        Else
            materialsQty(baseMaterial) = _
                qty / baseTotal * baseMaterialQty
        End If
    Next i

End Sub


Sub createMaterialsQtyForAddMaterials_(ByRef materialsQty As Object, _
                                    ByVal mixQtyCodeCol As Integer, _
                                    ByVal addMixTable As Variant)
    Dim addMaterial As String
    Dim addMaterialQty As Single

    Dim i As Integer
    For i = LBound(addMixTable, 1) + 2 To UBound(addMixTable, 1) - 1
        If addMixTable(i, 1) = "" Then
            Exit For
        End If
        addMaterial = addMixTable(i, 1)
        addMaterialQty = addMixTable(i, mixQtyCodeCol)
        If materialsQty.Exists(addMaterial) Then
            materialsQty(addMaterial) = _
                materialsQty(addMaterial) + addMaterialQty
        Else
            materialsQty(addMaterial) = addMaterialQty
        End If
    Next i

End Sub



Function CreateSingleLineMixTableInstance(ByRef mixTable As Variant, _
     ByVal sampleCreationConditionCodeCol As Integer, _
     ByVal newMixTable As NewMixTable) As SingleLineMixTable

    Dim cnt As Integer
    Dim i As Integer
    Dim j As Integer
    Dim materialsCol() As String
    Dim testDate As String
    Dim testNo As String
    Dim codeName As String
    Dim mixPercentCode As MixPercentCode
    Dim mixPercentCodes() As MixPercentCode
    Dim singleLineMixTable As SingleLineMixTable


    '行のデータが無い場合は、空のtestDate,testNo,codeNameをセットするが、
    '行データがなくても原料名が存在する場合は、原料名:0 のmaterialsPercent
    'をセットする
    If UBound(mixTable, 1) < 2 Then
        '未初期化の配列を作る
        Dim materialsPercentEmpty() As Single
        If UBound(mixTable, 2) < LBound(mixTable, 2) + 3 Then
        Else
            cnt = 0
            For j = LBound(mixTable, 2) + 3 To UBound(mixTable, 2)
                Redim Preserve materialsCol(cnt)
                materialsCol(cnt) = mixTable(1, j)
                cnt = cnt + 1
            Next j
        End if

        testDate = ""
        testNo = ""
        codeName = ""
        Set mixPercentCode = New MixPercentCode
        Call mixPercentCode.setMaterialsPercent(materialsPercentEmpty)
        Call mixPercentCode.setTestDate(testDate)
        Call mixPercentCode.setTestNo(testNo)
        Call mixPercentCode.setCodeName(codeName)
        ReDim Preserve mixPercentCodes(0)
        Set mixPercentCodes(0) = mixPercentCode
        ' ここでSingleLineMixTableのインスタンスを生成する
        Set singleLineMixTable = New SingleLineMixTable
        call singleLineMixTable.setMixPercentCodes(mixPercentCodes)
        call singleLineMixTable.setMaterialsCol(materialsCol)
        call singleLineMixTable.setSampleCreationConditionCodeCol( _
                                      sampleCreationConditionCodeCol)
        call singleLineMixTable.setNewMixTable(newMixTable)
        Set CreateSingleLineMixTableInstance = SingleLineMixTable
        Exit Function
    End If

    '2行目以降のデータがある場合は、必ず原料名が存在する。validation済
    'materialsColを作る
    cnt=0
    For j = LBound(mixTable, 2) + 3 To UBound(mixTable, 2)
        Redim Preserve materialsCol(cnt)
        materialsCol(cnt) = mixTable(1, j)
        cnt = cnt + 1
    Next j

    'MixPercentCodeのインスタンス配列を作る
    cnt = 0
    For i = LBound(mixTable, 1) + 1 To UBound(mixTable, 1)

        Dim arrCnt As Integer
        Dim materialsPercent() As Single

        arrCnt = 0
        For j = LBound(mixTable, 2) + 3 To UBound(mixTable, 2)
            Redim Preserve materialsPercent(arrCnt) 
            materialsPercent(arrCnt) = mixTable(i, j)
            arrCnt = arrCnt + 1
        Next j

        testDate = mixTable(i, 1)
        testNo = mixTable(i, 2)
        codeName = mixTable(i, 3)
        Set mixPercentCode = New MixPercentCode
        Call mixPercentCode.setMaterialsPercent(materialsPercent)
        Call mixPercentCode.setTestDate(testDate)
        Call mixPercentCode.setTestNo(testNo)
        Call mixPercentCode.setCodeName(codeName)

        ReDim Preserve mixPercentCodes(cnt)
        Set mixPercentCodes(cnt) = mixPercentCode
        cnt = cnt + 1
    Next i
        
    ' ここでSingleLineMixTableのインスタンスを生成する
    Set singleLineMixTable = New SingleLineMixTable
    call singleLineMixTable.setMixPercentCodes(mixPercentCodes)
    call singleLineMixTable.setMaterialsCol(materialsCol)
    call singleLineMixTable.setSampleCreationConditionCodeCol( _
                                 sampleCreationConditionCodeCol)
    call singleLineMixTable.setNewMixTable(newMixTable)
    Set CreateSingleLineMixTableInstance = SingleLineMixTable
    


End Function


