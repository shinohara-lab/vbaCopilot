"""
Excel Sheet Verification Utility

マクロ実行後にExcelファイルの全シート内容をダンプし、
具体的な値を確認するためのツール。
"""
import win32com.client
import csv
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Any

DUMP_FOLDER_NAME = "results"

def dump_sheets_to_folder(excel_path: str) -> Dict[str, List[List[Any]]]:
    """
    Excelファイルの全シートの内容をresultsフォルダにCSVとして保存
    
    保存先: {Excelファイルと同階層}/results/{timestamp}/
    
    Args:
        excel_path: Excelファイルのパス
        
    Returns:
        {sheet_name: [[row1], [row2], ...], ...}
    """
    excel_path_obj = Path(excel_path).resolve()
    if not excel_path_obj.exists():
        raise FileNotFoundError(f"File not found: {excel_path}")
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dump_root = excel_path_obj.parent / DUMP_FOLDER_NAME
    dump_dir = dump_root / timestamp
    dump_dir.mkdir(parents=True, exist_ok=True)
    
    result = {}
    
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    
    try:
        wb = excel.Workbooks.Open(str(excel_path_obj))
        
        for ws in wb.Worksheets:
            sheet_name = ws.Name
            
            used_range = ws.UsedRange
            if used_range.Rows.Count == 0 or used_range.Columns.Count == 0:
                result[sheet_name] = []
                continue
            
            values = used_range.Value
            
            if not isinstance(values, tuple):
                values = ((values,),)
            elif len(values) > 0 and not isinstance(values[0], tuple):
                values = (values,)
            
            rows = [list(row) for row in values]
            result[sheet_name] = rows
            
            csv_path = dump_dir / f"{sheet_name}.csv"
            with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                for row in rows:
                    writer.writerow(row)
        
        wb.Close(SaveChanges=False)
        
    finally:
        excel.Quit()
    
    print(f"\n=== Sheet Dump Results ===")
    print(f"Excel: {excel_path_obj.name}")
    print(f"Results Dir: {dump_dir}")
    print("-" * 40)
    
    for sheet_name, rows in result.items():
        print(f"\n[{sheet_name}] ({len(rows)} rows)")
        for i, row in enumerate(rows[:10]):
            print(f"  {i+1}: {row}")
        if len(rows) > 10:
            print(f"  ... and {len(rows) - 10} more rows")
    
    print("-" * 40)
    print(f"Saved to: {dump_dir}")
    


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1:
        dump_sheets_to_folder(sys.argv[1])
    else:
        print("Usage: python sheet_verifier.py <excel_path>")
