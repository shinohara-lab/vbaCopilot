from typing import Callable, TypeVar, Any
import pythoncom
import win32com.client

T = TypeVar('T')

def with_com_guard(func: Callable[..., T]) -> T:
    """
    COM操作を安全に実行するためのラッパー
    例外処理やリトライロジックをここに実装する
    """
    try:
        pythoncom.CoInitialize()
        return func()
    except Exception as e:
        raise e
