import win32com.client
from typing import List, Any
from pathlib import Path
from agent.core.ports.excel_port import ExcelPort
from agent.adapter.util.com_guard import with_com_guard

class ExcelComAdapter(ExcelPort):
    """pywin32を使用したExcel操作の実装"""

    VBA_TYPE_STD_MODULE = 1
    VBA_TYPE_CLASS_MODULE = 2
    VBA_TYPE_MS_FORM = 3
    VBA_TYPE_DOCUMENT = 100

    EXT_MAP = {
        VBA_TYPE_STD_MODULE: ".bas",
        VBA_TYPE_CLASS_MODULE: ".cls",
        VBA_TYPE_MS_FORM: ".frm",
        VBA_TYPE_DOCUMENT: ".doccls",
    }

    def __init__(self):
        self._app = None
        self._wb = None

    def open_workbook(self, path: str) -> None:
        def _open():
            self._app = win32com.client.Dispatch("Excel.Application")
            self._app.Visible = False
            self._app.DisplayAlerts = False
            self._wb = self._app.Workbooks.Open(path)
        
        with_com_guard(_open)
        
    def close_workbook(self, save: bool = False) -> None:
        def _close():
            try:
                if self._wb:
                    if save:
                        self._wb.Save()
                    self._wb.Close(SaveChanges=save)
            except Exception as e:
                # 閉じる際のエラーはログに出す程度にして、Quitへ進む
                print(f"Warning: Error closing workbook: {e}")
            finally:
                self._wb = None
            
            try:
                if self._app:
                    self._app.Quit()
            except Exception as e:
                print(f"Warning: Error quitting Excel: {e}")
            finally:
                self._app = None

        with_com_guard(_close)
        
    def export_vba_modules(self) -> List[dict]:
        """
        VBAコンポーネントを読み取り、辞書リストで返す
        [{"name": "Module1", "type": "StdModule", "code": "..."}, ...]
        """
        def _export():
            modules = []
            if not self._wb:
                raise RuntimeError("Workbook is not open")
            
            try:
                project = self._wb.VBProject
            except Exception as e:
                raise RuntimeError(
                    f"Failed to access VBProject. Please enable 'Trust access to the VBA project object model' in Excel Trust Center settings.\nOriginal Error: {e}"
                )
            
            for comp in project.VBComponents:
                if comp.CodeModule.CountOfLines > 0:
                    code = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
                else:
                    code = ""
                
                ext = self.EXT_MAP.get(comp.Type, ".bas")
                
                modules.append({
                    "name": comp.Name,
                    "type": comp.Type,
                    "extension": ext,
                    "code": code
                })
            return modules
            
        return with_com_guard(_export)
        
    def import_vba_modules(self, modules: List[dict]) -> None:
        """モジュールリストをExcel VBProjectに反映する"""
        def _import():
            if not self._wb:
                raise RuntimeError("Workbook is not open")
            
            project = self._wb.VBProject
            
            for mod_data in modules:
                name = mod_data["name"]
                raw_code = mod_data["code"]
                
                # Attribute VB_Name 行を除去（AddFromString時の構文エラー防止）
                lines = raw_code.splitlines()
                filtered_lines = [
                    line for line in lines 
                    if not line.strip().startswith("Attribute VB_Name")
                ]
                new_code = "\n".join(filtered_lines)
                
                try:
                    comp = project.VBComponents(name)
                    code_mod = comp.CodeModule
                    if code_mod.CountOfLines > 0:
                        code_mod.DeleteLines(1, code_mod.CountOfLines)
                    if new_code:
                        code_mod.AddFromString(new_code)
                        
                except Exception:
                    type_id = mod_data.get("type", self.VBA_TYPE_STD_MODULE)
                    if type_id == self.VBA_TYPE_DOCUMENT:
                        print(f"Warning: Cannot add Document component '{name}'. Skipping.")
                        continue
                        
                    try:
                        added = project.VBComponents.Add(type_id)
                        added.Name = name
                        added.CodeModule.AddFromString(new_code)
                    except Exception as e:
                        print(f"Error adding component '{name}': {e}")

        with_com_guard(_import)
        
    def execute_macro(self, macro_name: str) -> None:
        def _exec():
            if not self._app:
                raise RuntimeError("App is not running")
            self._app.Run(macro_name)
            
        with_com_guard(_exec)
