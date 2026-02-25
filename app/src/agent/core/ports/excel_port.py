from typing import Protocol, List, Any

class ExcelPort(Protocol):
    """Excel操作の契約（インターフェース）定義"""
    
    def open_workbook(self, path: str) -> None:
        """指定されたパスのExcelブックを開く"""
        ...
        
    def close_workbook(self, save: bool = False) -> None:
        """現在のブックを閉じる"""
        ...
        
    def export_vba_modules(self) -> List[Any]:
        """VBAモジュールをエクスポートする"""
        ...
        
    def import_vba_modules(self, modules: List[Any]) -> None:
        """VBAモジュールをインポートする"""
        ...
        
    def execute_macro(self, macro_name: str) -> None:
        """指定されたマクロを実行する"""
        ...
