VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SingleLineMixTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mixPercentCodes_() As MixPercentCode
Private materialsCol_() As String
Private sampleCreationConditionCodeCol_ As Integer
Private newMixTable_ As NewMixTable

Public Sub setMixPercentCodes(ByRef mixPercentCodes() As MixPercentCode)
    mixPercentCodes_ = mixPercentCodes
End Sub

Public Sub setMaterialsCol(ByRef materialsCol() As String)
    materialsCol_ = materialsCol
End Sub

Public Sub setNewMixTable(ByRef newMixTable As NewMixTable)
    Set newMixTable_ = newMixTable
End Sub

Public Sub setSampleCreationConditionCodeCol(ByVal sampleCreationConditionCodeCol As Integer)
    sampleCreationConditionCodeCol_ = sampleCreationConditionCodeCol
End Sub

Public Function getMixPercentCodes() As MixPercentCode()
    getMixPercentCodes = mixPercentCodes_
End Function

Public Function getMaterialsCol() As String()
    getMaterialsCol = materialsCol_
End Function

Public Sub addNewMaterials()
    Dim missingMaterials() As String
    missingMaterials = getMissingMaterials()
    Debug.Print "missingMaterials: " & Join(missingMaterials, ", ")
End Sub


private Function getMissingMaterials() As String()
    Dim i As Integer
    Dim j As Integer
    Dim cnt As Integer
    Dim isExist As Boolean
    Dim newMaterials() As String
    newMaterials = newMixTable_.getNewMaterialsCol()
    Dim missingMaterials() As String

    'newMaterials‚ª‹ó‚Ü‚½‚Í–¢‰Šú‰»‚Ìê‡‚ÍAmissingMaterials‚à–¢‰Šú‰»”z—ñ‚ğ•Ô‚·
    if Not HasElements.hasElements(newMaterials) Then
        getMissingMaterials = missingMaterials
        Exit Function
    End If  

    'materialsCol_‚ª‰Šú‰»‚Ìê‡‚ÍAmaterialsCol_‚ğ‰Šú‰»‚·‚é
    if Not HasElements.hasElements(materialsCol_) Then
        Redim materialsCol_(0)
    End If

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
    getMissingMaterials = missingMaterials

End Function
