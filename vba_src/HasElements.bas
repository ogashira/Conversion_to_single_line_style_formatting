Attribute VB_Name = "HasElements"
Option Explicit

' 配列に1つ以上の要素が存在すれば True を返す関数
Public Function hasElements(ByRef arr As Variant) As Boolean
    On Error GoTo ErrHandler
    
    ' 配列でない場合は False
    If Not IsArray(arr) Then Exit Function
    
    ' UBound を取得してみる（未初期化ならここでエラーになり ErrHandler へ飛ぶ）
    ' 要素が0個の空配列（UBound = -1）の場合も False にする
    If UBound(arr) >= LBound(arr) Then
        HasElements = True
    End If
    
    Exit Function
ErrHandler:
    HasElements = False
End Function

