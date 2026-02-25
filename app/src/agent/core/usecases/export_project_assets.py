import json
import os
import shutil
from pathlib import Path
from agent.core.ports.excel_port import ExcelPort
from agent.core.util import project_files

def export_project_assets(
    excel_path: str,
    excel_adapter: ExcelPort,
    overwrite: bool = False
) -> None:
    """
    ExcelファイルからVBAコードと構造を抽出し、プロジェクトを作成する
    
    Args:
        excel_path: 対象のExcelファイルパス
        overwrite: 既存プロジェクトを上書きする場合True
    
    処理内容:
        1. Excelファイルと同名のプロジェクトフォルダを作成
        2. Excelファイルをプロジェクトフォルダ内に移動
        3. VBAコードを抽出し、タイプ別にフォルダ分けして保存
    """
    excel_path_obj = Path(excel_path).resolve()
    if not excel_path_obj.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")
    
    # プロジェクトルートの判定
    if excel_path_obj.parent.name == excel_path_obj.stem:
        # 既にプロジェクト内にある場合
        project_root = excel_path_obj.parent
        target_excel_path = excel_path_obj
        is_already_inside = True
    else:
        # 新規プロジェクト作成
        project_root = project_files.resolve_project_root_from_excel(excel_path_obj)
        target_excel_path = project_root / excel_path_obj.name
        is_already_inside = False
    
    project_name = project_root.name
    
    if project_root.exists():
        if not overwrite and not is_already_inside:
            raise FileExistsError(f"Project directory '{project_root}' already exists. Use --overwrite to replace.")
        elif not overwrite and is_already_inside:
            raise FileExistsError(f"Project '{project_name}' already initialized. Use --overwrite to update.")
    
    print(f"Initializing project at {project_root}...")
    
    # ディレクトリ作成
    project_root.mkdir(parents=True, exist_ok=True)
    
    # 旧構成のVBAファイルをクリーンアップ
    vba_extensions = {".bas", ".cls", ".frm", ".frx", ".doccls"}
    for child in project_root.iterdir():
        if child.is_file() and child.suffix.lower() in vba_extensions:
            try:
                os.remove(child)
            except OSError as e:
                print(f"Warning: Failed to delete legacy file {child}: {e}")

    vba_dir = project_files.get_vba_dir(project_root)
    
    # vbaフォルダのクリーンアップ
    if vba_dir.exists():
        try:
            shutil.rmtree(vba_dir)
        except OSError as e:
            print(f"Warning: Failed to clean vba dir: {e}")
            
    vba_dir.mkdir(parents=True, exist_ok=True)

    # Excelファイルの移動
    if not is_already_inside:
        try:
            if target_excel_path.exists():
                os.remove(target_excel_path)
            shutil.move(str(excel_path_obj), str(target_excel_path))
            print(f"Moved Excel file to: {target_excel_path}")
        except Exception as e:
            raise RuntimeError(f"Failed to move Excel file: {e}")
    else:
        print(f"Excel file is already in project: {target_excel_path}")
    
    # VBAコードの抽出
    try:
        excel_adapter.open_workbook(str(target_excel_path))
        modules = excel_adapter.export_vba_modules()
    finally:
        excel_adapter.close_workbook(save=False)
        
    # タイプ別にフォルダ分けして保存
    type_map = {
        1: "modules",
        2: "classes",
        3: "forms",
        100: "sheets"
    }

    for mod in modules:
        type_id = mod["type"]
        folder_name = type_map.get(type_id, "others")
        
        target_dir = vba_dir / folder_name
        target_dir.mkdir(parents=True, exist_ok=True)
        
        filename = f"{mod['name']}{mod['extension']}"
        file_path = target_dir / filename
        
        with open(file_path, "w", encoding="utf-8") as f:
            f.write(mod["code"])
            
    # プロジェクト設定ファイル作成
    config = {
        "project_name": project_name,
        "original_excel_path": str(target_excel_path),
        "relative_excel_path": target_excel_path.name,
        "target_excel_name": target_excel_path.name
    }
    
    config_path = project_files.get_project_config_path(project_root)
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)
        
    print(f"Exported {len(modules)} VBA modules.")
    print("Project initialization complete.")
