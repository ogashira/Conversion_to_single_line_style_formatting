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

Private codeName_ As String
Private totalQty_ As Single
Private materialsQty_ As Object
' {"UL200": 0.5, "M-471": 15, ....}
Private materialsPercent_ As Object
'{"UL200": 5, "M-471": 45, ....}

Public Sub setMaterialsQty(ByVal materials As Object)
    Set materialsQty_ = materials
    Set materialsPercent_ = CreateObject("Scripting.Dictionary")
    Dim val As Single
    Dim key As Variant
    For Each key In materialsQty_
        val = materialsQty_(key) / totalQty_ * 100
        materialsPercent_.Add key, val
    Next key
End Sub

Public Sub setCodeName(ByVal codeName As String)
    codeName_ = codeName
End Sub

Public Sub setTotalQty(ByVal totalQty As Single)
    totalQty_ = totalQty
End Sub

Public Function getMaterialsQty() As Object
    Set getMaterialsQty = materialsQty_
End Function

Public Function getMaterialsPercent() As Object
    Set getMaterialsPercent = materialsPercent_
End Function
