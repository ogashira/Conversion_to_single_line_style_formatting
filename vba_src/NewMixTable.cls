VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NewMixTable"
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
