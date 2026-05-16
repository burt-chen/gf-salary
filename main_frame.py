"""嵌入式包裝 — 讓 薪資單批處理工具 跑在 Launcher 的分頁裡。

實作 create_frame(parent) -> ttk.Frame,由 Launcher 動態載入。
"""
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
import tkinter as tk
from tkinter import ttk

_TOOL_ROOT = Path(__file__).parent


def _load_app():
    """用 importlib 從絕對路徑載入 app.py,給唯一模組名避免衝突。"""
    spec = importlib.util.spec_from_file_location(
        "_salary_app", _TOOL_ROOT / "app.py"
    )
    mod = importlib.util.module_from_spec(spec)
    sys.modules["_salary_app"] = mod
    spec.loader.exec_module(mod)
    return mod


_tool = _load_app()
_PDFSalaryTool = _tool.PDFSalaryTool


class _EmbeddedSalary(_PDFSalaryTool):
    """把 PDFSalaryTool 嵌進任意 Tkinter widget(不自建 tk.Tk)。"""

    def __init__(self, parent: tk.Widget) -> None:
        self.root = parent
        # settings.json / employees.json 放使用者家目錄,
        # 工具更新(重裝)時不會被清掉
        self.config_file = Path.home() / ".salary_tool_settings.json"
        self.emp_file = Path.home() / ".salary_tool_employees.json"
        self.settings = self._load_settings()
        self.employees = self._load_employees()

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self) -> None:
        """嵌入模式:不改全域 ttk 主題與字型。"""


def create_frame(parent: tk.Widget) -> ttk.Frame:
    frame = ttk.Frame(parent)
    _EmbeddedSalary(frame)
    return frame
