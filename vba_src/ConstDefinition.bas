Attribute VB_Name = "ConstDefinition"
Option Explicit

'作業用シート>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'実験No
Public Const TEST_NO As String = "B1"
'base配合表
Public Const BASE_MIX_TABLE As String = "A2:C28"
'add配合表
Public Const ADD_MIX_TABLE As String = "E2:U28"
'standerd配合表の出力セル
Public Const STD_MIX_TABLE_CELL As String = "E31"

'base配合の先頭行
Public Const STT_BASE_ROW As Integer = 3
'base配合の最終行
Public Const LAST_BASE_ROW As Integer = 27
'standard配合の先頭行
Public Const STT_STANDARD_ROW As Integer = 32
'standard配合の最終行
Public Const LAST_STANDARD_ROW As Integer = 56
'standerd配合の配合名の行
Public Const STD_MIX_ROW As Integer = 31


'base配合の原料名の列
Public Const BASE_MATERIAL_COL As Integer = 1
'最終列
Public Const LAST_COL As Integer = 21
'standard配合の原料名の列
Public Const ADD_MATERIAL_COL As Integer = 5
'standard配合の配合名の先頭列
Public Const STT_MIX_QTY_CODE_COL As Integer = 6

'実験データシート>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'配合停止条件コードの列名。この手前までが配合データ
Public Const MIX_STOP_STR As String = "サンプル作成条件コード"
'test_noの列番
Public Const TEST_NO_COL As Integer = 2
'配合スタートプラス。LBoundにプラスすることで、配合データの先頭列を取得する
Public Const MIX_START_PLUS As Integer = 3
'配合が始まる前の列数
public Const BEFORE_MIX_COLS As Integer = 3
