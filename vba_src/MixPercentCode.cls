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

Private materialsPercent_() As Double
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
    if HasElements.hasElements(materialsPercent_) Then
        oldSize = UBound(materialsPercent_) - LBound(materialsPercent_) + 1
    End If
    newSize = UBound(missingMaterials) - LBound(missingMaterials) + 1
    Redim Preserve materialsPercent_(0 To oldSize + newSize - 1)
    For i = 0 To newSize - 1
        materialsPercent_(oldSize + i) = 0
    Next i
    'TODO:å„Ç≈è¡Ç∑
    For i = 0 To UBound(materialsPercent_)
        Debug.Print "materialsPercent_(" & i & ") = " & materialsPercent_(i)
    Next i
End Sub
