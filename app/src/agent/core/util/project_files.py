from pathlib import Path

def resolve_project_root_from_excel(excel_path: Path) -> Path:
    """
    Excelパスからプロジェクトルートを解決する
    例: C:/dir/sheet.xlsm -> C:/dir/sheet
    """
    return excel_path.parent / excel_path.stem

def resolve_project_root_by_path(path_str: str) -> Path:
    """指定されたパスをプロジェクトルートとして解決する"""
    return Path(path_str).resolve()

def get_vba_dir(project_root: Path) -> Path:
    """プロジェクト内のVBAディレクトリパスを取得する"""
    return project_root / "vba"

def get_project_config_path(project_root: Path) -> Path:
    """プロジェクト設定ファイルのパスを取得する"""
    return project_root / "vba_project.json"
