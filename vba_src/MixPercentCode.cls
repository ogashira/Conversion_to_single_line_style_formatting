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

Private materialsPercent_() As Single
'[ 5.22, 25.24, ....]
Private codeName_ As String
Private testNo_ As String
Private testDate_ As String

Public Sub setMaterialsPercent(ByRef materialsPercent() As Single)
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

Public Function getMaterialsPercent() As Single()
    getMaterialsPercent = materialsPercent_
End Function
