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

Public Sub setMixPercentCodes(ByRef mixPercentCodes() As MixPercentCode)
    mixPercentCodes_ = mixPercentCodes
End Sub

Public Sub setMaterialsCol(ByRef materialsCol() As String)
    materialsCol_ = materialsCol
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
