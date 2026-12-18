Attribute VB_Name = "ConstDefinition"
Option Explicit

'実験No
Public Const TEST_NO As String = "B2"
'base配合表
Public Const BASE_MIX_TABLE As String = "A2:C28"
'add配合表
Public Const ADD_MIX_TABLE As String = "E2:U28"

'base配合の先頭行
Public Const STT_BASE_ROW As Integer = 3
'base配合の最終行
Public Const LAST_BASE_ROW As Integer = 27
'standard配合の先頭行
Public Const STT_STANDARD_ROW As Integer = 32
'standard配合の最終行
Public Const LAST_STANDARD_ROW As Integer = 56
'standerd配合の配合名の行
Public Const MIX_QTY_CODE_ROW As Integer = 31


'base配合の原料名の列
Public Const BASE_MATERIAL_COL As Integer = 1
'最終列
Public Const LAST_COL As Integer = 21
'standard配合の原料名の列
Public Const ADD_MATERIAL_COL As Integer = 5
'standard配合の配合名の先頭列
Public Const STT_MIX_QTY_CODE_COL As Integer = 6

