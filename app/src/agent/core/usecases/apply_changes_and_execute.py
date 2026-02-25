import json
import os
from pathlib import Path
from agent.core.ports.excel_port import ExcelPort
from agent.core.util import project_files

def apply_changes_and_execute(
    project_path: str,
    excel_adapter: ExcelPort,
    macro_name: str | None = None,
    dry_run: bool = False
) -> None:
    """
    変更されたVBAをExcelに反映し、マクロを実行する
    """
    # 指定されたパス（フォルダ）をプロジェクトルートとして扱う
    project_root = project_files.resolve_project_root_by_path(project_path)
    
    if not project_root.exists():
        raise FileNotFoundError(f"Project directory not found at {project_root}")
        
    # 設定読み込み
    config_path = project_files.get_project_config_path(project_root)
    if not config_path.exists():
        raise FileNotFoundError(f"Project configuration file not found at {config_path}")
        
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
        
    # Excelパスの解決（相対パス優先）
    excel_path = None
    if "relative_excel_path" in config and config["relative_excel_path"]:
        potential_path = (project_root / config["relative_excel_path"]).resolve()
        if potential_path.exists():
            excel_path = potential_path
            
    if not excel_path:
        # 絶対パスへのフォールバック
        if "original_excel_path" in config:
             potential_path = Path(config["original_excel_path"])
             if potential_path.exists():
                 excel_path = potential_path
                 
    if not excel_path:
        raise FileNotFoundError("Target Excel file not found. Please check vba_project.json")
        
    if dry_run:
        print("[Dry Run] Would apply changes to:", excel_path)
        return

    # VBAファイル読み込み
    vba_dir = project_files.get_vba_dir(project_root)
    modules_to_import = []
    
    vba_extensions = {".bas", ".cls", ".frm", ".doccls"} 

    # 拡張子からTypeIDへのマッピング
    ext_to_type = {
        ".bas": 1,   # StdModule
        ".cls": 2,   # ClassModule
        ".frm": 3,   # Form
        ".doccls": 100 # Document
    }

    if vba_dir.exists():
        # rglobで再帰的に検索
        for file_path in vba_dir.rglob("*"):
            if file_path.is_file() and file_path.suffix.lower() in vba_extensions:
                with open(file_path, "r", encoding="utf-8") as f:
                    code = f.read()
                
                type_id = ext_to_type.get(file_path.suffix.lower(), 1)
                
                modules_to_import.append({
                    "name": file_path.stem,
                    "code": code,
                    "type": type_id 
                })
        
    print(f"Applying {len(modules_to_import)} modules to {excel_path}...")

    try:
        excel_adapter.open_workbook(excel_path)

        excel_adapter.import_vba_modules(modules_to_import)

        if macro_name:
            print(f"Executing: {macro_name}")
            excel_adapter.execute_macro(macro_name)
        else:
            print("No macro specified to run.")
            
    finally:
        excel_adapter.close_workbook(save=True)
