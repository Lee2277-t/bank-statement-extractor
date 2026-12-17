# -*- coding: utf-8 -*-
"""银行对账单自动识别工具 - 中文桌面界面（纯离线）。

功能：
1. 支持拖入或选择单个/多个 PDF 文件及文件夹（可选递归扫描、可选扫描件 OCR 兜底）。
2. 后台线程扫描识别，带实时进度条，界面不卡顿。
3. 识别结果预览、状态筛选、勾选导出、双击行编辑、批量替换公司名（适配企业更名）、一键打开源 PDF。
4. 导出审计底稿风格 Excel，前 6 列与《银行询证函批量生成工具》字段名完全匹配。
"""

from __future__ import annotations

import ctypes
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple

from statement_core import (
    ScanSummary,
    StatementRecord,
    assign_index_numbers,
    collect_pdf_files,
    export_statements_to_excel,
    extract_company_short,
    normalize_company_name,
    scan_statements,
)

APP_TITLE = "银行对账单自动识别工具"
DEFAULT_OUTPUT_FILENAME = "银行对账单识别结果_发函整理.xlsx"

CHECKED_MARK = "☑"
UNCHECKED_MARK = "☐"

STATUS_CHOICES: Tuple[str, ...] = ("成功", "需核对", "失败")
CURRENCY_CHOICES: Tuple[str, ...] = ("人民币", "美元", "欧元", "港币", "日元", "英镑")

TABLE_COLUMNS: Tuple[Tuple[str, str, int, str, bool], ...] = (
    ("_check", "勾选", 46, "center", False),
    ("index_no", "索引号", 115, "center", False),
    ("company", "单位名称", 215, "w", True),
    ("closing_balance", "银行余额", 125, "e", False),
    ("account_no", "银行账号", 175, "w", False),
    ("confirm_header", "函证抬头", 220, "w", True),
    ("currency", "币种", 64, "center", False),
    ("last_txn_date", "末笔交易日", 94, "center", False),
    ("status", "状态", 66, "center", False),
    ("notes", "核对提示", 220, "w", True),
    ("source_file", "来源文件", 175, "w", False),
)


def enable_high_dpi_awareness() -> None:
    """Windows 高 DPI 适配（容错调用，非 Windows 或旧系统自动跳过）。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _open_path_in_system(target_path: str) -> None:
    """使用系统默认程序打开文件或文件夹。"""
    target = Path(target_path)
    if not target.exists():
        raise FileNotFoundError(f"目标路径不存在：{target_path}")
    if sys.platform == "win32":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def _format_balance(value: Optional[float]) -> str:
    if value is None:
        return ""
    return f"{value:,.2f}"


def _parse_balance_input(raw: str) -> Optional[float]:
    cleaned = (raw or "").strip()
    if not cleaned:
        return None
    for token in (",", "，", " ", "¥", "￥", "元"):
        cleaned = cleaned.replace(token, "")
    return round(float(cleaned), 2)


def _center_toplevel(dlg: tk.Toplevel, parent: tk.Tk) -> None:
    dlg.update_idletasks()
    w = dlg.winfo_reqwidth()
    h = dlg.winfo_reqheight()
    px = parent.winfo_rootx()
    py = parent.winfo_rooty()
    pw = parent.winfo_width()
    ph = parent.winfo_height()
    x = max(0, px + (pw - w) // 2)
    y = max(0, py + (ph - h) // 2)
    dlg.geometry(f"+{x}+{y}")


class _WindowsFileDropHook:
    """Windows 原生 WM_DROPFILES 拖放钩子（纯 ctypes 标准库，64 位指针安全，零外部依赖）。"""

    GWL_WNDPROC = -4
    WM_DROPFILES = 0x0233
    WM_NCDESTROY = 0x0082

    def __init__(self, root: tk.Tk, on_drop: Callable[[List[str]], None]) -> None:
        self._root = root
        self._on_drop = on_drop
        self._hwnd: int = 0
        self._old_wndproc: int = 0
        self._wndproc_ref: Optional[object] = None
        self._installed: bool = False
        self._user32: Optional[ctypes.WinDLL] = None
        self._shell32: Optional[ctypes.WinDLL] = None
        self._set_wnd_long: Optional[object] = None

    def install(self) -> bool:
        if sys.platform != "win32" or self._installed:
            return False
        try:
            self._root.update_idletasks()
            inner_hwnd = int(self._root.winfo_id())
            if not inner_hwnd:
                return False

            is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
            LONG_PTR = ctypes.c_ssize_t
            LRESULT = ctypes.c_ssize_t
            HWND = ctypes.c_void_p
            UINT = ctypes.c_uint
            WPARAM = ctypes.c_size_t
            LPARAM = ctypes.c_ssize_t
            HDROP = ctypes.c_void_p

            user32 = ctypes.WinDLL("user32", use_last_error=True)
            shell32 = ctypes.WinDLL("shell32", use_last_error=True)

            user32.GetParent.argtypes = [HWND]
            user32.GetParent.restype = HWND
            user32.IsWindow.argtypes = [HWND]
            user32.IsWindow.restype = ctypes.c_int

            set_wnd_long = (
                user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
            )
            set_wnd_long.argtypes = [HWND, ctypes.c_int, LONG_PTR]
            set_wnd_long.restype = LONG_PTR

            user32.CallWindowProcW.argtypes = [LONG_PTR, HWND, UINT, WPARAM, LPARAM]
            user32.CallWindowProcW.restype = LRESULT

            shell32.DragAcceptFiles.argtypes = [HWND, ctypes.c_int]
            shell32.DragAcceptFiles.restype = None
            shell32.DragQueryFileW.argtypes = [HDROP, UINT, ctypes.c_wchar_p, UINT]
            shell32.DragQueryFileW.restype = UINT
            shell32.DragFinish.argtypes = [HDROP]
            shell32.DragFinish.restype = None

            parent_hwnd = user32.GetParent(inner_hwnd)
            hwnd = int(parent_hwnd) if parent_hwnd else inner_hwnd
            if not hwnd or not user32.IsWindow(hwnd):
                return False

            WNDPROC_TYPE = ctypes.WINFUNCTYPE(LRESULT, HWND, UINT, WPARAM, LPARAM)

            def _wndproc(h: int, msg: int, wparam: int, lparam: int) -> int:
                if msg == self.WM_DROPFILES:
                    paths: List[str] = []
                    try:
                        count = shell32.DragQueryFileW(wparam, 0xFFFFFFFF, None, 0)
                        for idx in range(count):
                            buf_len = shell32.DragQueryFileW(wparam, idx, None, 0)
                            if buf_len > 0:
                                buf = ctypes.create_unicode_buffer(buf_len + 1)
                                shell32.DragQueryFileW(wparam, idx, buf, buf_len + 1)
                                if buf.value:
                                    paths.append(buf.value)
                    except Exception:
                        pass
                    finally:
                        try:
                            shell32.DragFinish(wparam)
                        except Exception:
                            pass
                    if paths:
                        try:
                            if self._root.winfo_exists():
                                self._root.after(0, self._on_drop, paths)
                        except Exception:
                            pass
                    return 0

                old_proc = self._old_wndproc
                if msg == self.WM_NCDESTROY:
                    self.uninstall()
                if old_proc:
                    return int(
                        user32.CallWindowProcW(old_proc, h, msg, wparam, lparam)
                    )
                return 0

            wndproc_cb = WNDPROC_TYPE(_wndproc)
            cb_addr = ctypes.cast(wndproc_cb, ctypes.c_void_p).value
            if not cb_addr:
                return False

            self._user32 = user32
            self._shell32 = shell32
            self._set_wnd_long = set_wnd_long
            self._hwnd = hwnd
            self._wndproc_ref = wndproc_cb

            old_proc = int(
                set_wnd_long(hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(cb_addr).value)
            )
            if not old_proc:
                self._wndproc_ref = None
                self._hwnd = 0
                return False

            self._old_wndproc = old_proc
            self._installed = True
            shell32.DragAcceptFiles(hwnd, 1)
            return True
        except Exception:
            self._installed = False
            return False

    def uninstall(self) -> None:
        if not self._installed:
            return
        self._installed = False
        hwnd = self._hwnd
        old_proc = self._old_wndproc
        user32 = self._user32
        shell32 = self._shell32
        set_wnd_long = self._set_wnd_long
        self._hwnd = 0
        self._old_wndproc = 0
        try:
            if hwnd and user32 is not None and user32.IsWindow(hwnd):
                if shell32 is not None:
                    shell32.DragAcceptFiles(hwnd, 0)
                if old_proc and set_wnd_long is not None:
                    set_wnd_long(
                        hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(old_proc).value
                    )
        except Exception:
            pass
        finally:
            self._wndproc_ref = None


class StatementExtractorApp:
    """银行对账单自动识别工具主界面控制器。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self._configure_window_geometry()

        # 核心数据状态
        self.input_paths: List[str] = []
        self.collected_pdfs: List[Path] = []
        self.records: List[StatementRecord] = []
        self.checked_indices: Set[int] = set()
        self._tree_item_to_index: Dict[str, int] = {}
        self._is_scanning: bool = False
        self._scan_queue: Optional[queue.Queue[Tuple[str, Any]]] = None
        self._auto_suggested_output_path: str = ""
        self._last_exported_path: str = ""
        self._drop_hook: Optional[_WindowsFileDropHook] = None

        # 区域一：导入与扫描变量
        self.input_summary_var = tk.StringVar(
            value="尚未选择对账单（可直接将 PDF 文件或文件夹拖入本窗口）"
        )
        self.recursive_var = tk.BooleanVar(value=True)
        self.enable_ocr_var = tk.BooleanVar(value=False)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.scan_status_var = tk.StringVar(value="就绪")

        # 区域二：筛选与统计变量
        self.filter_mode_var = tk.StringVar(value="all")
        self.table_stats_var = tk.StringVar(value="尚未扫描识别对账单")

        # 区域三：导出变量
        self.output_excel_var = tk.StringVar(value="")
        self.export_status_var = tk.StringVar(value="")

        self._setup_style()
        self._build_layout()
        self._bind_events()
        self._install_file_drop_hook()

    # ------------------------------------------------------------------
    # 窗口、样式与界面构建
    # ------------------------------------------------------------------
    def _configure_window_geometry(self) -> None:
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        win_w = min(1200, max(960, sw - 80))
        win_h = min(820, max(660, sh - 90))
        pos_x = max(0, (sw - win_w) // 2)
        pos_y = max(0, (sh - win_h) // 2)
        self.root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
        self.root.minsize(920, 620)

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        available = set(style.theme_names())
        for preferred in ("vista", "xpnative", "clam", "default"):
            if preferred in available:
                try:
                    style.theme_use(preferred)
                    break
                except tk.TclError:
                    continue

        base_font = ("Microsoft YaHei UI", 9)
        bold_font = ("Microsoft YaHei UI", 9, "bold")

        self.root.option_add("*Font", base_font)
        self.root.configure(background="#F4F6F9")

        style.configure(".", font=base_font)
        style.configure("TFrame", background="#F4F6F9")
        style.configure("TLabelframe", background="#F4F6F9")
        style.configure(
            "TLabelframe.Label",
            background="#F4F6F9",
            foreground="#1E293B",
            font=bold_font,
        )
        style.configure("TLabel", background="#F4F6F9", foreground="#1F2937")
        style.configure("Muted.TLabel", background="#F4F6F9", foreground="#64748B")
        style.configure(
            "Preview.TLabel",
            background="#F4F6F9",
            foreground="#0B57D0",
            font=bold_font,
        )
        style.configure(
            "Ok.TLabel",
            background="#F4F6F9",
            foreground="#15803D",
            font=bold_font,
        )
        style.configure(
            "Warn.TLabel",
            background="#F4F6F9",
            foreground="#B45309",
            font=bold_font,
        )
        style.configure("TCheckbutton", background="#F4F6F9")
        style.configure("TRadiobutton", background="#F4F6F9")
        style.configure("Treeview", rowheight=26, font=base_font)
        style.configure("Treeview.Heading", font=bold_font)
        style.configure("TButton", padding=(9, 4))
        style.configure("Small.TButton", padding=(7, 2))
        style.configure("Accent.TButton", font=bold_font, padding=(14, 5))

    def _build_layout(self) -> None:
        # 顶部深蓝标题栏（左侧仅标题，不放宣传副标题；右侧仅放轻量实用按钮「清空列表」）
        header = tk.Frame(self.root, bg="#1E3A5F", padx=14, pady=7)
        header.pack(fill="x")

        tk.Label(
            header,
            text=APP_TITLE,
            bg="#1E3A5F",
            fg="#FFFFFF",
            font=("Microsoft YaHei UI", 11, "bold"),
        ).pack(side="left")

        self.header_clear_btn = tk.Button(
            header,
            text="清空列表",
            command=self._clear_all,
            bg="#2B4C7E",
            fg="#FFFFFF",
            activebackground="#3B629C",
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            padx=10,
            pady=3,
            cursor="hand2",
            font=("Microsoft YaHei UI", 9),
        )
        self.header_clear_btn.pack(side="right")

        main = ttk.Frame(self.root, padding=(10, 6, 10, 8))
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(1, weight=1, minsize=260)

        self._build_section_import(main)
        self._build_section_results(main)
        self._build_section_export(main)

    def _build_section_import(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="一、导入银行对账单（支持直接拖入 PDF 或文件夹）",
            padding=(10, 6),
        )
        frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        frame.columnconfigure(0, weight=1)

        # Row 0: 已选摘要 + 选择按钮
        r0 = ttk.Frame(frame)
        r0.grid(row=0, column=0, sticky="ew", pady=(0, 5))

        self.input_summary_label = ttk.Label(
            r0,
            textvariable=self.input_summary_var,
            style="Muted.TLabel",
        )
        self.input_summary_label.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.clear_input_btn = ttk.Button(
            r0, text="清空", width=7, command=self._clear_all
        )
        self.clear_input_btn.pack(side="right")

        self.add_pdfs_btn = ttk.Button(
            r0, text="添加 PDF 文件...", command=self._browse_pdfs
        )
        self.add_pdfs_btn.pack(side="right", padx=(0, 6))

        self.add_folder_btn = ttk.Button(
            r0, text="选择文件夹...", command=self._browse_folder
        )
        self.add_folder_btn.pack(side="right", padx=(0, 6))

        # Row 1: 复选框 + 开始扫描识别 + 进度条与进度文字
        r1 = ttk.Frame(frame)
        r1.grid(row=1, column=0, sticky="ew")

        self.recursive_chk = ttk.Checkbutton(
            r1,
            text="包含子文件夹",
            variable=self.recursive_var,
            command=self._on_recursive_changed,
        )
        self.recursive_chk.pack(side="left", padx=(0, 14))

        self.ocr_chk = ttk.Checkbutton(
            r1,
            text="扫描件 OCR 兜底（慢）",
            variable=self.enable_ocr_var,
        )
        self.ocr_chk.pack(side="left", padx=(0, 16))

        self.scan_btn = ttk.Button(
            r1,
            text="开始扫描识别",
            style="Accent.TButton",
            command=self._start_scan,
        )
        self.scan_btn.pack(side="left", padx=(0, 14))

        self.progress_bar = ttk.Progressbar(
            r1,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
        )
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 10))

        self.scan_status_label = ttk.Label(
            r1,
            textvariable=self.scan_status_var,
            style="Muted.TLabel",
            width=30,
            anchor="e",
        )
        self.scan_status_label.pack(side="right")

    def _build_section_results(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="二、识别结果预览与核对",
            padding=(10, 6),
        )
        frame.grid(row=1, column=0, sticky="nsew", pady=(0, 6))
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        # Row 0: 筛选 + 勾选控制 + 实用按钮
        toolbar = ttk.Frame(frame)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Label(toolbar, text="显示：").pack(side="left")
        ttk.Radiobutton(
            toolbar,
            text="全部",
            variable=self.filter_mode_var,
            value="all",
            command=self._refresh_table,
        ).pack(side="left", padx=(2, 8))
        ttk.Radiobutton(
            toolbar,
            text="仅看需核对/失败",
            variable=self.filter_mode_var,
            value="issues",
            command=self._refresh_table,
        ).pack(side="left", padx=(0, 10))

        ttk.Separator(toolbar, orient="vertical").pack(
            side="left", fill="y", padx=(0, 10), pady=2
        )

        ttk.Button(
            toolbar,
            text="全选",
            style="Small.TButton",
            command=self._select_all_visible,
        ).pack(side="left")
        ttk.Button(
            toolbar,
            text="取消全选",
            style="Small.TButton",
            command=self._deselect_all_visible,
        ).pack(side="left", padx=(6, 10))

        ttk.Separator(toolbar, orient="vertical").pack(
            side="left", fill="y", padx=(0, 10), pady=2
        )

        ttk.Button(
            toolbar,
            text="编辑选中行",
            style="Small.TButton",
            command=self._edit_selected_row,
        ).pack(side="left")
        ttk.Button(
            toolbar,
            text="批量替换公司名",
            style="Small.TButton",
            command=self._open_batch_replace_dialog,
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            toolbar,
            text="打开对应 PDF",
            style="Small.TButton",
            command=self._open_selected_pdf,
        ).pack(side="left", padx=(6, 0))

        # Row 1: Treeview + 滚动条
        tree_wrap = ttk.Frame(frame)
        tree_wrap.grid(row=1, column=0, sticky="nsew")
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        col_ids = tuple(c[0] for c in TABLE_COLUMNS)
        self.result_tree = ttk.Treeview(
            tree_wrap,
            columns=col_ids,
            show="headings",
            selectmode="browse",
        )
        for col_id, col_text, col_w, col_anchor, col_stretch in TABLE_COLUMNS:
            self.result_tree.heading(col_id, text=col_text, anchor=col_anchor)
            self.result_tree.column(
                col_id,
                width=col_w,
                minwidth=min(col_w, 46),
                anchor=col_anchor,
                stretch=col_stretch,
            )

        self.result_tree.tag_configure(
            "ok_odd", background="#FFFFFF", foreground="#111827"
        )
        self.result_tree.tag_configure(
            "ok_even", background="#F8FAFC", foreground="#111827"
        )
        self.result_tree.tag_configure(
            "warn", background="#FFFBEB", foreground="#92400E"
        )
        self.result_tree.tag_configure(
            "fail", background="#FEF2F2", foreground="#991B1B"
        )

        v_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.result_tree.yview
        )
        h_scroll = ttk.Scrollbar(
            tree_wrap, orient="horizontal", command=self.result_tree.xview
        )
        self.result_tree.configure(
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set
        )

        self.result_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        # Row 2: 汇总统计栏
        stats_bar = ttk.Frame(frame)
        stats_bar.grid(row=2, column=0, sticky="ew", pady=(5, 0))

        ttk.Label(
            stats_bar,
            textvariable=self.table_stats_var,
            style="Preview.TLabel",
        ).pack(side="left")

        ttk.Label(
            stats_bar,
            text="单击「勾选」列切换导出，双击任意行可编辑",
            style="Muted.TLabel",
        ).pack(side="right")

    def _build_section_export(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="三、导出发函清单 Excel",
            padding=(10, 6),
        )
        frame.grid(row=2, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        # Row 0: 输出路径 + 浏览
        ttk.Label(frame, text="输出 Excel (.xlsx)：").grid(
            row=0, column=0, sticky="w", pady=(0, 5)
        )
        ttk.Entry(frame, textvariable=self.output_excel_var).grid(
            row=0, column=1, sticky="ew", padx=(6, 8), pady=(0, 5)
        )
        ttk.Button(
            frame, text="浏览...", width=9, command=self._browse_output_excel
        ).grid(row=0, column=2, sticky="e", pady=(0, 5))

        # Row 1: 导出按钮 + 打开 Excel + 打开输出目录 + 状态
        btn_row = ttk.Frame(frame)
        btn_row.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(0, 4))

        self.export_btn = ttk.Button(
            btn_row,
            text="导出发函清单 Excel",
            style="Accent.TButton",
            command=self._on_export_clicked,
        )
        self.export_btn.pack(side="left")

        self.open_excel_btn = ttk.Button(
            btn_row,
            text="打开 Excel",
            command=self._open_exported_excel,
        )
        self.open_excel_btn.pack(side="left", padx=(8, 0))

        self.open_dir_btn = ttk.Button(
            btn_row,
            text="打开输出目录",
            command=self._open_output_dir,
        )
        self.open_dir_btn.pack(side="left", padx=(8, 12))

        ttk.Label(
            btn_row,
            textvariable=self.export_status_var,
            style="Ok.TLabel",
        ).pack(side="left", fill="x", expand=True)

        # Row 2: 底部一行说明
        ttk.Label(
            frame,
            text="导出的 Excel 列名与《银行询证函批量生成工具》完全匹配，可直接拖入生成函证。",
            style="Muted.TLabel",
        ).grid(row=2, column=0, columnspan=3, sticky="w")

    def _bind_events(self) -> None:
        self.result_tree.bind("<Button-1>", self._on_tree_single_click)
        self.result_tree.bind("<Double-1>", self._on_tree_double_click)
        self.result_tree.bind("<Return>", lambda _e: self._edit_selected_row())
        self.root.bind("<Destroy>", self._on_root_destroy, add="+")

    # ------------------------------------------------------------------
    # Windows 原生文件拖放
    # ------------------------------------------------------------------
    def _install_file_drop_hook(self) -> None:
        if sys.platform != "win32":
            return
        try:
            hook = _WindowsFileDropHook(self.root, self.handle_dropped_paths)
            if hook.install():
                self._drop_hook = hook
        except Exception:
            self._drop_hook = None

    def _on_root_destroy(self, event: tk.Event) -> None:
        if event.widget is self.root and self._drop_hook is not None:
            self._drop_hook.uninstall()
            self._drop_hook = None

    def handle_dropped_paths(
        self, paths: Sequence[str], show_errors: bool = True
    ) -> None:
        if self._is_scanning:
            if show_errors:
                messagebox.showinfo(
                    "提示", "正在扫描识别对账单，请等待完成后再拖入。", parent=self.root
                )
            return

        valid_paths: List[str] = []
        for raw in paths:
            p = Path(raw)
            if p.is_dir() or (p.is_file() and p.suffix.lower() == ".pdf"):
                valid_paths.append(str(p))

        if not valid_paths:
            if show_errors:
                messagebox.showwarning(
                    "无法导入",
                    "请拖入银行对账单 PDF 文件或包含 PDF 文件的文件夹。",
                    parent=self.root,
                )
            return

        total = self.add_input_paths(valid_paths)
        if total == 0 and show_errors:
            messagebox.showwarning(
                "未发现 PDF 文件",
                "所拖入的文件夹下未找到 .pdf 对账单文件（可检查「包含子文件夹」选项）。",
                parent=self.root,
            )

    # ------------------------------------------------------------------
    # 区域一：导入、清空与扫描识别
    # ------------------------------------------------------------------
    def add_input_paths(self, paths: Sequence[str]) -> int:
        """添加待扫描的 PDF 文件或目录路径，去重并更新已选摘要及默认输出路径。"""
        existing = {str(Path(p).resolve()) for p in self.input_paths}
        first_new_path: Optional[Path] = None

        for raw in paths:
            p = Path(raw)
            if not p.exists():
                continue
            if not (p.is_dir() or p.suffix.lower() == ".pdf"):
                continue
            resolved = str(p.resolve())
            if resolved not in existing:
                existing.add(resolved)
                self.input_paths.append(str(p))
                if first_new_path is None:
                    first_new_path = p

        self._refresh_collected_pdfs()

        if first_new_path is not None:
            self._maybe_suggest_output_excel(first_new_path)

        return len(self.collected_pdfs)

    def _refresh_collected_pdfs(self) -> None:
        self.collected_pdfs = collect_pdf_files(
            self.input_paths, recursive=bool(self.recursive_var.get())
        )
        pdf_count = len(self.collected_pdfs)
        src_count = len(self.input_paths)
        if src_count == 0:
            self.input_summary_var.set(
                "尚未选择对账单（可直接将 PDF 文件或文件夹拖入本窗口）"
            )
            self.input_summary_label.configure(style="Muted.TLabel")
        elif pdf_count == 0:
            self.input_summary_var.set(
                f"已选 {src_count} 个目录/项，当前范围内未找到 PDF 文件"
            )
            self.input_summary_label.configure(style="Warn.TLabel")
        else:
            if src_count == 1:
                only = Path(self.input_paths[0])
                hint = only.name or str(only)
                self.input_summary_var.set(f"已选 {pdf_count} 个 PDF 文件（{hint}）")
            else:
                self.input_summary_var.set(
                    f"已选 {pdf_count} 个 PDF 文件（来自 {src_count} 个文件/目录）"
                )
            self.input_summary_label.configure(style="Preview.TLabel")

    def _maybe_suggest_output_excel(self, source_path: Path) -> None:
        current = self.output_excel_var.get().strip()
        if current and current != self._auto_suggested_output_path:
            return
        base_dir = source_path if source_path.is_dir() else source_path.parent
        suggested = str(base_dir / DEFAULT_OUTPUT_FILENAME)
        self._auto_suggested_output_path = suggested
        self.output_excel_var.set(suggested)

    def _on_recursive_changed(self) -> None:
        self._refresh_collected_pdfs()

    def _browse_folder(self) -> None:
        if self._is_scanning:
            return
        folder = filedialog.askdirectory(
            title="选择包含银行对账单 PDF 的文件夹", parent=self.root
        )
        if folder:
            self.add_input_paths([folder])

    def _browse_pdfs(self) -> None:
        if self._is_scanning:
            return
        files = filedialog.askopenfilenames(
            title="选择银行对账单 PDF 文件",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
            parent=self.root,
        )
        if files:
            self.add_input_paths(list(files))

    def _clear_all(self) -> None:
        if self._is_scanning:
            messagebox.showinfo(
                "提示", "正在扫描识别，请等待完成后再清空。", parent=self.root
            )
            return
        self.input_paths.clear()
        self.collected_pdfs.clear()
        self.records.clear()
        self.checked_indices.clear()
        self._tree_item_to_index.clear()
        self.progress_var.set(0.0)
        self.scan_status_var.set("就绪")
        self.export_status_var.set("")
        if self.output_excel_var.get().strip() == self._auto_suggested_output_path:
            self.output_excel_var.set("")
            self._auto_suggested_output_path = ""
        self._refresh_collected_pdfs()
        self._refresh_table()

    def _set_scan_controls_state(self, scanning: bool) -> None:
        state = "disabled" if scanning else "normal"
        self.scan_btn.configure(
            state=state, text="正在扫描识别..." if scanning else "开始扫描识别"
        )
        self.add_folder_btn.configure(state=state)
        self.add_pdfs_btn.configure(state=state)
        self.clear_input_btn.configure(state=state)
        self.header_clear_btn.configure(state=state)
        self.recursive_chk.configure(state=state)
        self.ocr_chk.configure(state=state)
        self.export_btn.configure(state=state)

    def _start_scan(self) -> None:
        if self._is_scanning:
            return
        self._refresh_collected_pdfs()
        if not self.collected_pdfs:
            messagebox.showinfo(
                "请先导入对账单",
                "请先选择文件夹、添加 PDF 文件，或直接将 PDF / 文件夹拖入窗口。",
                parent=self.root,
            )
            return

        scan_paths = list(self.input_paths)
        recursive = bool(self.recursive_var.get())
        enable_ocr = bool(self.enable_ocr_var.get())

        self._is_scanning = True
        self._set_scan_controls_state(True)
        self.progress_var.set(0.0)
        self.scan_status_var.set(f"准备扫描 {len(self.collected_pdfs)} 个 PDF...")
        self.export_status_var.set("")

        scan_q: queue.Queue[Tuple[str, Any]] = queue.Queue()
        self._scan_queue = scan_q

        def _worker() -> None:
            try:
                def _on_progress(cur: int, total: int, pdf_path: str) -> None:
                    scan_q.put(("progress", (cur, total, pdf_path)))

                summary = scan_statements(
                    scan_paths,
                    recursive=recursive,
                    enable_ocr=enable_ocr,
                    progress_callback=_on_progress,
                )
                scan_q.put(("done", summary))
            except Exception as exc:  # noqa: BLE001
                scan_q.put(("error", str(exc)))

        threading.Thread(target=_worker, daemon=True).start()
        self.root.after(40, self._poll_scan_queue)

    def _poll_scan_queue(self) -> None:
        scan_q = self._scan_queue
        if scan_q is None:
            return
        finished = False
        while True:
            try:
                kind, payload = scan_q.get_nowait()
            except queue.Empty:
                break
            if kind == "progress":
                cur, total, pdf_path = payload
                self._on_scan_progress(cur, total, pdf_path)
            elif kind == "done":
                self._scan_queue = None
                self._on_scan_done(payload)
                finished = True
                break
            elif kind == "error":
                self._scan_queue = None
                self._on_scan_error(payload)
                finished = True
                break
        if not finished and self._is_scanning:
            try:
                if self.root.winfo_exists():
                    self.root.after(40, self._poll_scan_queue)
            except tk.TclError:
                pass

    def _on_scan_progress(self, cur: int, total: int, pdf_path: str) -> None:
        pct = (cur / total * 100.0) if total > 0 else 0.0
        self.progress_var.set(pct)
        fname = Path(pdf_path).name
        if len(fname) > 22:
            fname = fname[:19] + "..."
        self.scan_status_var.set(f"识别中 ({cur}/{total})：{fname}")

    def _on_scan_done(self, summary: ScanSummary) -> None:
        self._is_scanning = False
        self._set_scan_controls_state(False)
        self.progress_var.set(100.0 if summary.total_files > 0 else 0.0)
        self.scan_status_var.set(
            f"完成：共 {summary.total_records} 条（成功 {summary.succeeded} / 核对 {summary.need_review} / 失败 {summary.failed}）"
        )
        self.apply_scan_summary(summary)

    def _on_scan_error(self, error_msg: str) -> None:
        self._is_scanning = False
        self._set_scan_controls_state(False)
        self.scan_status_var.set("扫描出错")
        messagebox.showerror("扫描识别失败", error_msg, parent=self.root)

    def apply_scan_summary(self, summary: ScanSummary) -> None:
        """载入扫描结果，默认勾选所有非失败记录并刷新表格。"""
        self.records = list(summary.records)
        self.checked_indices = {
            idx for idx, rec in enumerate(self.records) if rec.status != "失败"
        }
        self._refresh_table()

    # ------------------------------------------------------------------
    # 区域二：表格渲染、筛选、勾选、编辑与批量替换
    # ------------------------------------------------------------------
    def set_filter_mode(self, mode: str) -> None:
        if mode not in ("all", "issues"):
            raise ValueError(f"不支持的筛选模式：{mode}")
        self.filter_mode_var.set(mode)
        self._refresh_table()

    def _visible_record_indices(self) -> List[int]:
        mode = self.filter_mode_var.get()
        if mode == "issues":
            return [
                idx
                for idx, rec in enumerate(self.records)
                if rec.status in ("需核对", "失败")
            ]
        return list(range(len(self.records)))

    def _record_to_row_values(self, idx: int, rec: StatementRecord) -> Tuple[str, ...]:
        mark = CHECKED_MARK if idx in self.checked_indices else UNCHECKED_MARK
        return (
            mark,
            rec.index_no,
            rec.company,
            _format_balance(rec.closing_balance),
            rec.account_no,
            rec.confirm_header,
            rec.currency,
            rec.last_txn_date,
            rec.status,
            rec.note_text,
            Path(rec.source_file).name if rec.source_file else "",
        )

    def _record_row_tag(self, row_pos: int, rec: StatementRecord) -> str:
        if rec.status == "失败":
            return "fail"
        if rec.status == "需核对":
            return "warn"
        return "ok_odd" if row_pos % 2 == 0 else "ok_even"

    def _refresh_table(self, keep_selection_index: Optional[int] = None) -> None:
        self.result_tree.delete(*self.result_tree.get_children())
        self._tree_item_to_index.clear()

        visible_indices = self._visible_record_indices()
        target_iid: Optional[str] = None
        for pos, rec_idx in enumerate(visible_indices):
            rec = self.records[rec_idx]
            iid = f"rec_{rec_idx}"
            self.result_tree.insert(
                "",
                "end",
                iid=iid,
                values=self._record_to_row_values(rec_idx, rec),
                tags=(self._record_row_tag(pos, rec),),
            )
            self._tree_item_to_index[iid] = rec_idx
            if keep_selection_index is not None and rec_idx == keep_selection_index:
                target_iid = iid

        if target_iid is not None:
            self.result_tree.selection_set(target_iid)
            self.result_tree.focus(target_iid)
            self.result_tree.see(target_iid)

        self._update_summary_bar()

    def _update_summary_bar(self) -> None:
        total = len(self.records)
        if total == 0:
            self.table_stats_var.set("尚未扫描识别对账单")
            return

        succeeded = sum(1 for r in self.records if r.status == "成功")
        need_review = sum(1 for r in self.records if r.status == "需核对")
        failed = sum(1 for r in self.records if r.status == "失败")
        checked_recs = self.get_checked_records()
        checked_count = len(checked_recs)
        checked_sum = sum(
            r.closing_balance for r in checked_recs if r.closing_balance is not None
        )
        visible_count = len(self._tree_item_to_index)
        filter_suffix = (
            f"（当前筛选显示 {visible_count} 条）"
            if self.filter_mode_var.get() == "issues"
            else ""
        )
        self.table_stats_var.set(
            f"共 {total} 条 | 成功 {succeeded} | 需核对 {need_review} | 失败 {failed}"
            f" | 已勾选 {checked_count} 条 | 勾选余额合计 {checked_sum:,.2f}{filter_suffix}"
        )

    def _select_all_visible(self) -> None:
        for idx in self._visible_record_indices():
            self.checked_indices.add(idx)
        self._refresh_table()

    def _deselect_all_visible(self) -> None:
        for idx in self._visible_record_indices():
            self.checked_indices.discard(idx)
        self._refresh_table()

    def _get_selected_record_index(self) -> Optional[int]:
        sel = self.result_tree.selection()
        if not sel:
            return None
        return self._tree_item_to_index.get(sel[0])

    def _on_tree_single_click(self, event: tk.Event) -> None:
        region = self.result_tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        col = self.result_tree.identify_column(event.x)
        if col != "#1":
            return
        iid = self.result_tree.identify_row(event.y)
        if not iid or iid not in self._tree_item_to_index:
            return
        rec_idx = self._tree_item_to_index[iid]
        if rec_idx in self.checked_indices:
            self.checked_indices.remove(rec_idx)
        else:
            self.checked_indices.add(rec_idx)
        rec = self.records[rec_idx]
        self.result_tree.item(iid, values=self._record_to_row_values(rec_idx, rec))
        self._update_summary_bar()

    def _on_tree_double_click(self, event: tk.Event) -> None:
        region = self.result_tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        col = self.result_tree.identify_column(event.x)
        if col == "#1":
            return
        iid = self.result_tree.identify_row(event.y)
        if not iid or iid not in self._tree_item_to_index:
            return
        self.result_tree.selection_set(iid)
        self.result_tree.focus(iid)
        self._open_edit_dialog(self._tree_item_to_index[iid])

    def _edit_selected_row(self) -> None:
        idx = self._get_selected_record_index()
        if idx is None:
            messagebox.showinfo("提示", "请先在列表中选中一行记录。", parent=self.root)
            return
        self._open_edit_dialog(idx)

    def _open_edit_dialog(self, record_index: int) -> None:
        rec = self.records[record_index]
        dlg = tk.Toplevel(self.root)
        dlg.title("编辑识别结果")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(True, False)
        dlg.configure(background="#F4F6F9")

        body = ttk.Frame(dlg, padding=(14, 12))
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)

        src_name = Path(rec.source_file).name if rec.source_file else "—"
        page_info = f"（第 {rec.pages} 页）" if rec.pages else ""
        ttk.Label(
            body,
            text=f"来源文件：{src_name}{page_info}",
            style="Muted.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))

        if rec.branch or rec.note_text:
            extra = []
            if rec.branch:
                extra.append(f"原开户行：{rec.branch}")
            if rec.note_text:
                extra.append(f"提示：{rec.note_text}")
            ttk.Label(
                body,
                text=" | ".join(extra),
                style="Muted.TLabel",
                wraplength=480,
            ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 8))

        company_var = tk.StringVar(value=rec.company)
        balance_var = tk.StringVar(value=_format_balance(rec.closing_balance))
        account_var = tk.StringVar(value=rec.account_no)
        header_var = tk.StringVar(value=rec.confirm_header)
        index_var = tk.StringVar(value=rec.index_no)
        currency_var = tk.StringVar(value=rec.currency or "人民币")
        status_var = tk.StringVar(
            value=rec.status if rec.status in STATUS_CHOICES else "需核对"
        )

        row_cursor = 2
        entry_specs = [
            ("单位名称：", company_var),
            ("银行余额：", balance_var),
            ("银行账号：", account_var),
            ("函证抬头：", header_var),
            ("索引号：", index_var),
        ]
        first_entry: Optional[ttk.Entry] = None
        for label_text, var in entry_specs:
            ttk.Label(body, text=label_text).grid(
                row=row_cursor, column=0, sticky="w", pady=4, padx=(0, 8)
            )
            ent = ttk.Entry(body, textvariable=var, width=46)
            ent.grid(row=row_cursor, column=1, sticky="ew", pady=4)
            if first_entry is None:
                first_entry = ent
            row_cursor += 1

        ttk.Label(body, text="币种：").grid(
            row=row_cursor, column=0, sticky="w", pady=4, padx=(0, 8)
        )
        currency_combo = ttk.Combobox(
            body, textvariable=currency_var, values=CURRENCY_CHOICES, width=20
        )
        currency_combo.grid(row=row_cursor, column=1, sticky="w", pady=4)
        row_cursor += 1

        ttk.Label(body, text="状态：").grid(
            row=row_cursor, column=0, sticky="w", pady=4, padx=(0, 8)
        )
        status_combo = ttk.Combobox(
            body,
            textvariable=status_var,
            values=STATUS_CHOICES,
            state="readonly",
            width=20,
        )
        status_combo.grid(row=row_cursor, column=1, sticky="w", pady=4)
        row_cursor += 1

        btn_bar = ttk.Frame(body)
        btn_bar.grid(row=row_cursor, column=0, columnspan=2, sticky="e", pady=(12, 0))

        def _on_save(_event: Optional[tk.Event] = None) -> None:
            try:
                parsed_balance = _parse_balance_input(balance_var.get())
            except ValueError:
                messagebox.showerror(
                    "余额格式错误",
                    "请输入有效的数字金额（可带千分位逗号），或留空。",
                    parent=dlg,
                )
                return

            old_status = rec.status
            old_balance = rec.closing_balance

            rec.company = normalize_company_name(company_var.get())
            fallback_short = (
                Path(rec.source_file).parent.name if rec.source_file else ""
            )
            rec.company_short = extract_company_short(
                rec.company, fallback=fallback_short
            )
            rec.closing_balance = parsed_balance
            if parsed_balance != old_balance:
                rec.balance_source = "人工修正"
            rec.account_no = account_var.get().strip()
            rec.confirm_header = header_var.get().strip()
            rec.index_no = index_var.get().strip()
            rec.currency = currency_var.get().strip() or "人民币"
            rec.status = status_var.get().strip() or "需核对"

            if old_status == "失败" and rec.status != "失败":
                self.checked_indices.add(record_index)

            dlg.destroy()
            self._refresh_table(keep_selection_index=record_index)

        ttk.Button(btn_bar, text="取消", width=9, command=dlg.destroy).pack(
            side="right"
        )
        ttk.Button(
            btn_bar,
            text="确定",
            style="Accent.TButton",
            width=10,
            command=_on_save,
        ).pack(side="right", padx=(0, 8))

        dlg.bind("<Return>", _on_save)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        _center_toplevel(dlg, self.root)
        if first_entry is not None:
            first_entry.focus_set()

    def batch_replace_company_name(
        self, find_text: str, replace_text: str, recalc_index: bool = False
    ) -> int:
        """批量替换识别结果中的单位名称片段，可选同步重算受影响公司的索引号。"""
        needle = (find_text or "").strip()
        if not needle:
            return 0

        replaced_count = 0
        affected_companies: Set[str] = set()
        for rec in self.records:
            if needle in rec.company:
                new_company = normalize_company_name(
                    rec.company.replace(needle, replace_text)
                )
                rec.company = new_company
                fallback_short = (
                    Path(rec.source_file).parent.name if rec.source_file else ""
                )
                rec.company_short = extract_company_short(
                    new_company, fallback=fallback_short
                )
                affected_companies.add(new_company)
                replaced_count += 1

        if recalc_index and replaced_count > 0:
            for rec in self.records:
                if rec.company in affected_companies:
                    rec.index_no = ""
            assign_index_numbers(self.records)

        if replaced_count > 0:
            self._refresh_table()
        return replaced_count

    def _open_batch_replace_dialog(self) -> None:
        if not self.records:
            messagebox.showinfo("提示", "当前列表中没有可替换的记录。", parent=self.root)
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("批量替换公司名")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(True, False)
        dlg.configure(background="#F4F6F9")

        body = ttk.Frame(dlg, padding=(14, 12))
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)

        ttk.Label(
            body,
            text="适用于企业更名后，银行对账单仍显示旧名（如「示例旧名」→「示例新名」）的批量修正：",
            style="Muted.TLabel",
            wraplength=440,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        find_var = tk.StringVar(value="")
        replace_var = tk.StringVar(value="")
        recalc_var = tk.BooleanVar(value=True)
        match_hint_var = tk.StringVar(value="请输入要查找的文本")

        ttk.Label(body, text="查找文本：").grid(
            row=1, column=0, sticky="w", pady=4, padx=(0, 8)
        )
        find_entry = ttk.Entry(body, textvariable=find_var, width=38)
        find_entry.grid(row=1, column=1, sticky="ew", pady=4)

        ttk.Label(body, text="替换为：").grid(
            row=2, column=0, sticky="w", pady=4, padx=(0, 8)
        )
        ttk.Entry(body, textvariable=replace_var, width=38).grid(
            row=2, column=1, sticky="ew", pady=4
        )

        ttk.Checkbutton(
            body,
            text="同步重算受影响公司的索引号",
            variable=recalc_var,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 4))

        ttk.Label(
            body,
            textvariable=match_hint_var,
            style="Preview.TLabel",
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 8))

        def _update_match_hint(*_args: object) -> None:
            needle = find_var.get().strip()
            if not needle:
                match_hint_var.set("请输入要查找的文本")
                return
            hits = [r for r in self.records if needle in r.company]
            if hits:
                match_hint_var.set(f"当前匹配 {len(hits)} 条记录")
            else:
                match_hint_var.set("当前无匹配记录")

        find_var.trace_add("write", _update_match_hint)

        btn_bar = ttk.Frame(body)
        btn_bar.grid(row=5, column=0, columnspan=2, sticky="e", pady=(4, 0))

        def _on_apply(_event: Optional[tk.Event] = None) -> None:
            needle = find_var.get().strip()
            if not needle:
                messagebox.showwarning("提示", "请输入要查找的文本。", parent=dlg)
                return
            count = self.batch_replace_company_name(
                needle, replace_var.get(), recalc_index=bool(recalc_var.get())
            )
            if count == 0:
                messagebox.showinfo(
                    "未匹配", f"未找到包含「{needle}」的单位名称。", parent=dlg
                )
                return
            dlg.destroy()
            messagebox.showinfo(
                "替换完成",
                f"已批量更新 {count} 条记录的单位名称"
                + ("并同步重算索引号。" if recalc_var.get() else "。"),
                parent=self.root,
            )

        ttk.Button(btn_bar, text="取消", width=9, command=dlg.destroy).pack(
            side="right"
        )
        ttk.Button(
            btn_bar,
            text="执行替换",
            style="Accent.TButton",
            width=10,
            command=_on_apply,
        ).pack(side="right", padx=(0, 8))

        dlg.bind("<Return>", _on_apply)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        _center_toplevel(dlg, self.root)
        find_entry.focus_set()

    def _open_selected_pdf(self) -> None:
        idx = self._get_selected_record_index()
        if idx is None:
            messagebox.showinfo("提示", "请先在列表中选中一行记录。", parent=self.root)
            return
        src = self.records[idx].source_file
        if not src:
            messagebox.showwarning("提示", "该记录没有关联的 PDF 路径。", parent=self.root)
            return
        try:
            _open_path_in_system(src)
        except Exception as exc:
            messagebox.showerror("无法打开 PDF", str(exc), parent=self.root)

    # ------------------------------------------------------------------
    # 区域三：导出发函清单 Excel
    # ------------------------------------------------------------------
    def _browse_output_excel(self) -> None:
        current = self.output_excel_var.get().strip()
        initial_dir = str(Path(current).parent) if current else ""
        initial_file = Path(current).name if current else DEFAULT_OUTPUT_FILENAME
        chosen = filedialog.asksaveasfilename(
            title="选择导出 Excel 文件路径",
            defaultextension=".xlsx",
            initialdir=initial_dir or None,
            initialfile=initial_file,
            filetypes=[("Excel 工作簿", "*.xlsx")],
            parent=self.root,
        )
        if chosen:
            if not chosen.lower().endswith(".xlsx"):
                chosen += ".xlsx"
            self.output_excel_var.set(chosen)

    def get_checked_records(self) -> List[StatementRecord]:
        return [
            rec
            for idx, rec in enumerate(self.records)
            if idx in self.checked_indices
        ]

    def export_checked_to_excel(self, output_path: Optional[str] = None) -> str:
        """导出当前已勾选的记录到指定 Excel 文件，返回最终文件路径。"""
        selected = self.get_checked_records()
        if not selected:
            raise ValueError("没有可导出的勾选记录，请先扫描识别并勾选需要导出的行。")

        target = (
            output_path
            if output_path is not None
            else self.output_excel_var.get().strip()
        )
        if not target:
            raise ValueError("请先设置导出 Excel 文件路径。")
        if not target.lower().endswith(".xlsx"):
            target += ".xlsx"
            if output_path is None:
                self.output_excel_var.set(target)

        exported = export_statements_to_excel(selected, target)
        self._last_exported_path = exported
        self.export_status_var.set(f"已导出 {len(selected)} 条记录 -> {Path(exported).name}")
        return exported

    def _on_export_clicked(self) -> None:
        try:
            exported = self.export_checked_to_excel()
        except ValueError as exc:
            messagebox.showwarning("无法导出", str(exc), parent=self.root)
            return
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("导出失败", str(exc), parent=self.root)
            return

        count = len(self.get_checked_records())
        messagebox.showinfo(
            "导出成功",
            f"已成功导出 {count} 条发函记录到：\n{exported}",
            parent=self.root,
        )

    def _open_exported_excel(self) -> None:
        target = self._last_exported_path or self.output_excel_var.get().strip()
        if not target or not Path(target).exists():
            messagebox.showinfo(
                "提示", "尚未找到已导出的 Excel 文件，请先执行导出。", parent=self.root
            )
            return
        try:
            _open_path_in_system(target)
        except Exception as exc:
            messagebox.showerror("无法打开 Excel", str(exc), parent=self.root)

    def _open_output_dir(self) -> None:
        target = self._last_exported_path or self.output_excel_var.get().strip()
        if not target:
            messagebox.showinfo("提示", "请先设置输出 Excel 路径。", parent=self.root)
            return
        out_dir = Path(target).parent
        if not out_dir.exists():
            messagebox.showwarning(
                "提示", f"输出目录尚未创建：{out_dir}", parent=self.root
            )
            return
        try:
            _open_path_in_system(str(out_dir))
        except Exception as exc:
            messagebox.showerror("无法打开输出目录", str(exc), parent=self.root)


def main() -> None:
    enable_high_dpi_awareness()
    root = tk.Tk()
    StatementExtractorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
