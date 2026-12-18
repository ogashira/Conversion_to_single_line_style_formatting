import os
import sys
import win32com.client

# --- 設定項目 ---
EXCEL_FILE = r"D:\projects\vbaForVim\Conversion_to_single_line_style_formatting\04_実験データ_履歴.xlsm"  # 対象のExcelファイル（絶対パス）
SRC_DIR = r"D:\projects\vbaForVim\Conversion_to_single_line_style_formatting\vba_src"          # VBAコードを保存するフォルダ

# VBAコンポーネントの種類定数
VBEXT_CT_STD_MODULE = 1    # 標準モジュール (.bas)
VBEXT_CT_CLASS_MODULE = 2  # クラスモジュール (.cls)
VBEXT_CT_MS_FORM = 3       # ユーザーフォーム (.frm)
VBEXT_CT_DOCUMENT = 100    # Sheet / ThisWorkbook (.cls)


def get_excel_workbook(filepath: str):
    """すでに開いているExcelがあれば取得し、なければバックグラウンドで開く"""
    filepath = os.path.abspath(filepath)
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
    except Exception:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = True

    for wb in excel.Workbooks:
        if os.path.abspath(wb.FullName).lower() == filepath.lower():
            return excel, wb, False

    wb = excel.Workbooks.Open(filepath)
    return excel, wb, True


def export_vba():
    """Excel内のVBAモジュールを外部フォルダに書き出す"""
    os.makedirs(SRC_DIR, exist_ok=True)
    excel, wb, opened_by_script = get_excel_workbook(EXCEL_FILE)

    try:
        for comp in wb.VBProject.VBComponents:
            if comp.Type == VBEXT_CT_STD_MODULE:
                ext = ".bas"
            elif comp.Type == VBEXT_CT_CLASS_MODULE:
                ext = ".cls"
            elif comp.Type == VBEXT_CT_MS_FORM:
                ext = ".frm"
            else:
                # SheetやThisWorkbookはインポート時に上書きできないためスキップ
                continue

            out_path = os.path.join(SRC_DIR, f"{comp.Name}{ext}")
            comp.Export(out_path)
            print(f"Exported: {comp.Name}{ext}")
    finally:
        if opened_by_script:
            wb.Close(SaveChanges=False)


def import_vba():
    """外部フォルダのコードをExcelに反映（既存モジュールは置換）する"""
    excel, wb, opened_by_script = get_excel_workbook(EXCEL_FILE)
    vb_comps = wb.VBProject.VBComponents

    try:
        # 既存の標準・クラス・フォームモジュールを一度削除
        for comp in list(vb_comps):
            if comp.Type in (VBEXT_CT_STD_MODULE, VBEXT_CT_CLASS_MODULE, VBEXT_CT_MS_FORM):
                vb_comps.Remove(comp)

        # フォルダ内のファイルをすべてインポート
        for filename in os.listdir(SRC_DIR):
            if filename.endswith((".bas", ".cls", ".frm")):
                file_path = os.path.join(SRC_DIR, filename)
                vb_comps.Import(file_path)
                print(f"Imported: {filename}")

        wb.Save()
        print("Excelファイルを保存しました。")
    finally:
        if opened_by_script:
            wb.Close(SaveChanges=True)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("使い方: python sync_vba.py [export | import]")
        sys.exit(1)

    command = sys.argv[1].lower()
    if command == "export":
        export_vba()
    elif command == "import":
        import_vba()
    else:
        print("引数には 'export' または 'import' を指定してください。")

