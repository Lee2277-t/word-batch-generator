# -*- coding: utf-8 -*-
"""Word 模板批量生成工具（100% 离线中文桌面界面，自动识别 + 手动兜底双模式）。

基于 core.py 提供的核心扫描、三级自动识别（黄色高亮 / {{占位符}} / 无高亮智能样本反推）、
手动指定替换与批量生成引擎构建，采用 Python 标准库 Tkinter / ttk 实现，无需额外 GUI 依赖。
"""

from __future__ import annotations

import ctypes
import os
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Dict, List, Optional, Sequence, Set, Tuple

from core import (
    AutoDetectResult,
    DETECTION_LABELS_TO_CODE,
    DETECTION_MODES,
    ExcelDataset,
    ExcelRow,
    FORMAT_LABELS_TO_CODE,
    FORMAT_OPTIONS,
    FieldMapping,
    GenerationConfig,
    GenerationItemResult,
    GenerationSummary,
    HighlightSlot,
    RULE_SOURCE_LABELS,
    TextReplaceRule,
    apply_profile_to_slots,
    apply_profile_to_text_rules,
    auto_detect_template,
    batch_generate,
    count_text_rule_matches,
    extract_template_text_snippets,
    format_value,
    load_excel_data,
    load_profile,
    render_filename,
    sanitize_path_component,
    save_profile,
    scan_docx_highlights,
    scan_docx_placeholders,
    suggest_filename_pattern,
)

APP_TITLE = "Word 模板批量生成工具（离线版）"
UNMAPPED_HIGHLIGHT_LABEL = "（仅去高亮，不替换）"
UNMAPPED_TEXT_LABEL = "（未选择列）"
# 兼容外部引用别名
UNMAPPED_COL_LABEL = UNMAPPED_HIGHLIGHT_LABEL
NO_GROUP_LABEL = "（不分文件夹，全部平铺）"
NO_MERGE_COL2_LABEL = "（不选第二列）"
NO_SECOND_NAME_COL_LABEL = "（仅用前面一列）"
FILENAME_SEPARATORS: Dict[str, str] = {
    "下划线 _": "_",
    "短横线 -": "-",
    "空格": " ",
    "无连接符": "",
}
FILENAME_SEP_VALUE_TO_LABEL: Dict[str, str] = {v: k for k, v in FILENAME_SEPARATORS.items()}
AUTO_SAMPLE_ROW_LABEL = "自动匹配"
CHECKED_MARK = "☑"
UNCHECKED_MARK = "☐"
ROW_NUMBER_TOKEN = "行号"

FORMAT_LABELS: List[str] = list(FORMAT_OPTIONS.values())
DETECTION_MODE_LABELS: List[str] = list(DETECTION_MODES.values())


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


def _open_directory_in_explorer(dir_path: str) -> None:
    """在系统文件管理器中打开指定文件夹。"""
    target = Path(dir_path)
    if not target.exists():
        raise FileNotFoundError(f"输出目录尚不存在：{dir_path}")
    if sys.platform == "win32":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def _truncate_text(text: str, max_len: int = 36) -> str:
    cleaned = str(text or "").replace("\r", " ").replace("\n", " ").strip()
    if len(cleaned) <= max_len:
        return cleaned
    return cleaned[: max_len - 1] + "…"


def _group_rows_for_preview(
    rows: Sequence[ExcelRow],
    merge_group_columns: Sequence[str],
) -> List[List[ExcelRow]]:
    """与 core.py 一致的保序分组逻辑，用于实时统计多行合并后的预计生成份数。"""
    active_cols = [c.strip() for c in merge_group_columns if c and c.strip()]
    if not active_cols:
        return [[r] for r in rows]

    groups_by_key: Dict[Tuple[str, ...], List[ExcelRow]] = {}
    ordered_keys: List[Tuple[str, ...]] = []
    for row in rows:
        key = tuple(row.display_values.get(c, "").strip() for c in active_cols)
        if not any(key):
            key = (f"__row_{row.row_number}",)
        if key not in groups_by_key:
            groups_by_key[key] = []
            ordered_keys.append(key)
        groups_by_key[key].append(row)
    return [groups_by_key[k] for k in ordered_keys]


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

            set_wnd_long = user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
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
                    return int(user32.CallWindowProcW(old_proc, h, msg, wparam, lparam))
                return 0

            wndproc_cb = WNDPROC_TYPE(_wndproc)
            cb_addr = ctypes.cast(wndproc_cb, ctypes.c_void_p).value
            if not cb_addr:
                return False

            # 先保存引用，避免 SetWindowLongPtrW 后立即触发消息时 GC 或空引用
            self._user32 = user32
            self._shell32 = shell32
            self._set_wnd_long = set_wnd_long
            self._hwnd = hwnd
            self._wndproc_ref = wndproc_cb

            old_proc = int(set_wnd_long(hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(cb_addr).value))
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
                    set_wnd_long(hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(old_proc).value)
        except Exception:
            pass
        finally:
            self._wndproc_ref = None


class MappingEditDialog(tk.Toplevel):
    """单个黄色高亮槽位的模态编辑对话框。"""

    def __init__(
        self,
        parent: tk.Misc,
        mapping: FieldMapping,
        headers: List[str],
        sample_row: Optional[ExcelRow] = None,
    ) -> None:
        super().__init__(parent)
        self.title(f"编辑高亮槽位 #{mapping.slot_id + 1} 映射规则")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.result: Optional[FieldMapping] = None
        self._source = mapping
        self._sample_row = sample_row

        self.enabled_var = tk.BooleanVar(value=mapping.enabled)
        self.column_var = tk.StringVar(
            value=mapping.column if mapping.column else UNMAPPED_HIGHLIGHT_LABEL
        )
        self.format_var = tk.StringVar(
            value=FORMAT_OPTIONS.get(mapping.fmt, FORMAT_OPTIONS["text"])
        )
        self.prefix_var = tk.StringVar(value=mapping.prefix)
        self.suffix_var = tk.StringVar(value=mapping.suffix)
        self.preview_var = tk.StringVar(value="")

        self._headers = list(headers)
        self._build_ui()
        self._bind_traces()
        self._update_preview()
        self._center_over_parent(parent)

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding=16)
        container.pack(fill="both", expand=True)

        info_frame = ttk.LabelFrame(container, text="模板黄色高亮槽位信息", padding=10)
        info_frame.pack(fill="x", pady=(0, 10))
        info_frame.columnconfigure(1, weight=1)

        ttk.Label(info_frame, text="所在位置：").grid(row=0, column=0, sticky="w", pady=2)
        ttk.Label(info_frame, text=self._source.location).grid(
            row=0, column=1, sticky="w", pady=2
        )

        ttk.Label(info_frame, text="模板原文：").grid(row=1, column=0, sticky="nw", pady=2)
        ttk.Label(
            info_frame,
            text=self._source.original_text,
            wraplength=400,
            foreground="#1F2937",
        ).grid(row=1, column=1, sticky="w", pady=2)

        form = ttk.LabelFrame(container, text="替换规则设置", padding=10)
        form.pack(fill="x", pady=(0, 12))
        form.columnconfigure(1, weight=1)

        ttk.Checkbutton(
            form,
            text="启用此槽位替换为 Excel 数据（取消勾选则保留原文并仅清除黄色高亮）",
            variable=self.enabled_var,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        ttk.Label(form, text="对应 Excel 列：").grid(row=1, column=0, sticky="w", pady=4)
        col_values = [UNMAPPED_HIGHLIGHT_LABEL] + self._headers
        ttk.Combobox(
            form,
            textvariable=self.column_var,
            values=col_values,
            state="readonly",
            width=38,
        ).grid(row=1, column=1, sticky="ew", pady=4, padx=(6, 0))

        ttk.Label(form, text="数据格式：").grid(row=2, column=0, sticky="w", pady=4)
        ttk.Combobox(
            form,
            textvariable=self.format_var,
            values=FORMAT_LABELS,
            state="readonly",
            width=38,
        ).grid(row=2, column=1, sticky="ew", pady=4, padx=(6, 0))

        ttk.Label(form, text="保留前缀：").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.prefix_var, width=40).grid(
            row=3, column=1, sticky="ew", pady=4, padx=(6, 0)
        )

        ttk.Label(form, text="保留后缀：").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.suffix_var, width=40).grid(
            row=4, column=1, sticky="ew", pady=4, padx=(6, 0)
        )

        ttk.Label(form, text="替换效果预览：").grid(row=5, column=0, sticky="nw", pady=(8, 2))
        ttk.Label(
            form,
            textvariable=self.preview_var,
            foreground="#0B57D0",
            wraplength=400,
        ).grid(row=5, column=1, sticky="w", pady=(8, 2), padx=(6, 0))

        btn_bar = ttk.Frame(container)
        btn_bar.pack(fill="x")
        ttk.Button(btn_bar, text="取消", command=self.destroy, width=10).pack(
            side="right", padx=(6, 0)
        )
        ttk.Button(
            btn_bar,
            text="确定保存",
            command=self._on_confirm,
            style="Accent.TButton",
            width=12,
        ).pack(side="right")

        self.bind("<Return>", lambda _e: self._on_confirm())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _bind_traces(self) -> None:
        self.column_var.trace_add("write", self._on_column_changed)
        self.enabled_var.trace_add("write", lambda *_: self._update_preview())
        self.format_var.trace_add("write", lambda *_: self._update_preview())
        self.prefix_var.trace_add("write", lambda *_: self._update_preview())
        self.suffix_var.trace_add("write", lambda *_: self._update_preview())

    def _on_column_changed(self, *_: object) -> None:
        col = self.column_var.get()
        if col == UNMAPPED_HIGHLIGHT_LABEL:
            if self.enabled_var.get():
                self.enabled_var.set(False)
        else:
            if not self.enabled_var.get():
                self.enabled_var.set(True)
        self._update_preview()

    def _update_preview(self) -> None:
        col = self.column_var.get()
        enabled = self.enabled_var.get() and col != UNMAPPED_HIGHLIGHT_LABEL
        if not enabled:
            self.preview_var.set(f"{self._source.original_text}（保留原文，仅去高亮）")
            return
        if self._sample_row is None:
            self.preview_var.set(f"{self.prefix_var.get()}<{col}>{self.suffix_var.get()}")
            return
        fmt_code = FORMAT_LABELS_TO_CODE.get(self.format_var.get(), "text")
        raw_val = self._sample_row.values.get(col)
        formatted = format_value(raw_val, fmt_code)
        self.preview_var.set(f"{self.prefix_var.get()}{formatted}{self.suffix_var.get()}")

    def _on_confirm(self) -> None:
        col_val = self.column_var.get()
        actual_col = "" if col_val == UNMAPPED_HIGHLIGHT_LABEL else col_val
        fmt_code = FORMAT_LABELS_TO_CODE.get(self.format_var.get(), "text")
        enabled = bool(self.enabled_var.get() and actual_col)
        self.result = FieldMapping(
            slot_id=self._source.slot_id,
            part_name=self._source.part_name,
            location=self._source.location,
            original_text=self._source.original_text,
            prefix=self.prefix_var.get(),
            suffix=self.suffix_var.get(),
            column=actual_col,
            fmt=fmt_code,
            enabled=enabled,
        )
        self.destroy()

    def _center_over_parent(self, parent: tk.Misc) -> None:
        self.update_idletasks()
        try:
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            w = self.winfo_width()
            h = self.winfo_height()
            x = max(0, px + (pw - w) // 2)
            y = max(0, py + (ph - h) // 2)
            self.geometry(f"+{x}+{y}")
        except tk.TclError:
            pass


class TextRuleEditDialog(tk.Toplevel):
    """新增或编辑文本/手动替换规则（TextReplaceRule）的模态对话框，内置「从模板选词」。"""

    def __init__(
        self,
        parent: tk.Misc,
        headers: List[str],
        snippets: List[Tuple[str, str]],
        rule: Optional[TextReplaceRule] = None,
        sample_row: Optional[ExcelRow] = None,
        docx_path: Optional[str] = None,
    ) -> None:
        super().__init__(parent)
        self._is_new = rule is None
        self._source_rule = rule
        self._headers = list(headers)
        self._snippets = list(snippets)
        self._filtered_snippets: List[Tuple[str, str]] = list(snippets)
        self._sample_row = sample_row
        self._docx_path = docx_path or ""
        self.result: Optional[TextReplaceRule] = None

        self.title("新增手动替换规则" if self._is_new else "编辑文本替换规则")
        self.resizable(True, False)
        self.minsize(560, 480)
        self.transient(parent)
        self.grab_set()

        init_find = rule.find_text if rule else ""
        init_col = (
            rule.column
            if (rule and rule.column)
            else (headers[0] if (self._is_new and headers) else UNMAPPED_TEXT_LABEL)
        )
        init_fmt = (
            FORMAT_OPTIONS.get(rule.fmt, FORMAT_OPTIONS["text"])
            if rule
            else FORMAT_OPTIONS["text"]
        )
        init_prefix = rule.prefix if rule else ""
        init_suffix = rule.suffix if rule else ""
        init_enabled = rule.enabled if rule else True

        self.filter_var = tk.StringVar(value="")
        self.find_text_var = tk.StringVar(value=init_find)
        self.enabled_var = tk.BooleanVar(value=init_enabled)
        self.column_var = tk.StringVar(value=init_col)
        self.format_var = tk.StringVar(value=init_fmt)
        self.prefix_var = tk.StringVar(value=init_prefix)
        self.suffix_var = tk.StringVar(value=init_suffix)
        self.match_hint_var = tk.StringVar(value="输入或从上方点选模板文字以检查命中次数")
        self.preview_var = tk.StringVar(value="—")

        self._build_ui()
        self._bind_traces()
        self._refresh_snippet_list()
        self._update_match_hint()
        self._update_preview()
        self._center_over_parent(parent)

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding=14)
        container.pack(fill="both", expand=True)

        # 区域 A：从模板选词
        picker = ttk.LabelFrame(
            container,
            text="从模板选词（点击列表中的模板片段，自动填入下方查找框）",
            padding=8,
        )
        picker.pack(fill="both", expand=True, pady=(0, 10))
        picker.columnconfigure(1, weight=1)

        ttk.Label(picker, text="快速筛选：").grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(picker, textvariable=self.filter_var).grid(
            row=0, column=1, sticky="ew", padx=(6, 0), pady=(0, 6)
        )

        list_wrap = ttk.Frame(picker)
        list_wrap.grid(row=1, column=0, columnspan=2, sticky="nsew")
        list_wrap.columnconfigure(0, weight=1)
        list_wrap.rowconfigure(0, weight=1)
        picker.rowconfigure(1, weight=1)

        self.snippet_listbox = tk.Listbox(
            list_wrap,
            height=6,
            activestyle="dotbox",
            exportselection=False,
            font=("Microsoft YaHei UI", 9),
        )
        s_scroll = ttk.Scrollbar(
            list_wrap, orient="vertical", command=self.snippet_listbox.yview
        )
        self.snippet_listbox.configure(yscrollcommand=s_scroll.set)
        self.snippet_listbox.grid(row=0, column=0, sticky="nsew")
        s_scroll.grid(row=0, column=1, sticky="ns")
        self.snippet_listbox.bind("<<ListboxSelect>>", self._on_snippet_selected)

        # 区域 B：替换规则表单
        form = ttk.LabelFrame(container, text="替换规则设置", padding=10)
        form.pack(fill="x", pady=(0, 12))
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="原模板查找文字：").grid(row=0, column=0, sticky="w", pady=4)
        find_entry = ttk.Entry(form, textvariable=self.find_text_var, width=44)
        find_entry.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=4)
        find_entry.focus_set()

        ttk.Label(form, text="模板命中检查：").grid(row=1, column=0, sticky="w", pady=2)
        self.match_hint_label = ttk.Label(
            form,
            textvariable=self.match_hint_var,
            foreground="#64748B",
            wraplength=420,
        )
        self.match_hint_label.grid(row=1, column=1, sticky="w", padx=(6, 0), pady=2)

        ttk.Checkbutton(
            form,
            text="启用此替换规则",
            variable=self.enabled_var,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 4))

        ttk.Label(form, text="对应 Excel 列：").grid(row=3, column=0, sticky="w", pady=4)
        col_values = [UNMAPPED_TEXT_LABEL] + self._headers
        ttk.Combobox(
            form,
            textvariable=self.column_var,
            values=col_values,
            state="readonly",
            width=42,
        ).grid(row=3, column=1, sticky="ew", padx=(6, 0), pady=4)

        ttk.Label(form, text="数据格式：").grid(row=4, column=0, sticky="w", pady=4)
        ttk.Combobox(
            form,
            textvariable=self.format_var,
            values=FORMAT_LABELS,
            state="readonly",
            width=42,
        ).grid(row=4, column=1, sticky="ew", padx=(6, 0), pady=4)

        affix_row = ttk.Frame(form)
        affix_row.grid(row=5, column=0, columnspan=2, sticky="ew", pady=4)
        affix_row.columnconfigure(1, weight=1)
        affix_row.columnconfigure(3, weight=1)
        ttk.Label(affix_row, text="保留前缀：").grid(row=0, column=0, sticky="w")
        ttk.Entry(affix_row, textvariable=self.prefix_var).grid(
            row=0, column=1, sticky="ew", padx=(6, 12)
        )
        ttk.Label(affix_row, text="保留后缀：").grid(row=0, column=2, sticky="w")
        ttk.Entry(affix_row, textvariable=self.suffix_var).grid(
            row=0, column=3, sticky="ew", padx=(6, 0)
        )

        ttk.Label(form, text="首行替换预览：").grid(row=6, column=0, sticky="nw", pady=(6, 2))
        ttk.Label(
            form,
            textvariable=self.preview_var,
            foreground="#0B57D0",
            wraplength=420,
        ).grid(row=6, column=1, sticky="w", padx=(6, 0), pady=(6, 2))

        # 按钮栏
        btn_bar = ttk.Frame(container)
        btn_bar.pack(fill="x")
        ttk.Button(btn_bar, text="取消", command=self.destroy, width=10).pack(
            side="right", padx=(6, 0)
        )
        ttk.Button(
            btn_bar,
            text="确定保存",
            command=self._on_confirm,
            style="Accent.TButton",
            width=12,
        ).pack(side="right")

        self.bind("<Escape>", lambda _e: self.destroy())

    def _bind_traces(self) -> None:
        self.filter_var.trace_add("write", lambda *_: self._refresh_snippet_list())
        self.find_text_var.trace_add("write", lambda *_: self._on_find_text_changed())
        self.column_var.trace_add("write", self._on_column_changed)
        self.enabled_var.trace_add("write", lambda *_: self._update_preview())
        self.format_var.trace_add("write", lambda *_: self._update_preview())
        self.prefix_var.trace_add("write", lambda *_: self._update_preview())
        self.suffix_var.trace_add("write", lambda *_: self._update_preview())

    def _refresh_snippet_list(self) -> None:
        kw = self.filter_var.get().strip().lower()
        self.snippet_listbox.delete(0, "end")
        if not self._snippets:
            self._filtered_snippets = []
            self.snippet_listbox.insert("end", "（请先选择 Word 模板以加载可选词片段）")
            return
        self._filtered_snippets = [
            (loc, txt)
            for loc, txt in self._snippets
            if not kw or kw in txt.lower() or kw in loc.lower()
        ]
        for loc, txt in self._filtered_snippets:
            self.snippet_listbox.insert("end", f"[{loc}]  {txt}")

    def _on_snippet_selected(self, _event: object = None) -> None:
        sel = self.snippet_listbox.curselection()
        if not sel or not self._filtered_snippets:
            return
        idx = sel[0]
        if idx >= len(self._filtered_snippets):
            return
        _loc, snippet_text = self._filtered_snippets[idx]
        self.find_text_var.set(snippet_text)

    def _on_find_text_changed(self) -> None:
        self._update_match_hint()
        self._update_preview()

    def _on_column_changed(self, *_: object) -> None:
        col = self.column_var.get()
        if col == UNMAPPED_TEXT_LABEL:
            if self.enabled_var.get():
                self.enabled_var.set(False)
        else:
            if not self.enabled_var.get():
                self.enabled_var.set(True)
        self._update_preview()

    def _update_match_hint(self) -> None:
        needle = self.find_text_var.get()
        if not needle:
            self.match_hint_var.set("请输入原模板中需要被替换的文字（或从上方列表点选）")
            self.match_hint_label.configure(foreground="#64748B")
            return
        if not self._docx_path or not Path(self._docx_path).is_file():
            self.match_hint_var.set("（尚未加载模板，暂无法检查命中次数）")
            self.match_hint_label.configure(foreground="#64748B")
            return
        try:
            probe = TextReplaceRule(find_text=needle)
            count_text_rule_matches(self._docx_path, [probe])
            if probe.match_count > 0:
                locs_preview = "、".join(probe.locations[:3])
                if len(probe.locations) > 3:
                    locs_preview += f" 等{len(probe.locations)}处位置"
                self.match_hint_var.set(
                    f"命中 {probe.match_count} 处（{locs_preview}）"
                )
                self.match_hint_label.configure(foreground="#15803D")
            else:
                self.match_hint_var.set(
                    "命中 0 处：当前模板中未找到完全一致的文字，请检查或从上方列表点选"
                )
                self.match_hint_label.configure(foreground="#DC2626")
        except Exception as exc:
            self.match_hint_var.set(f"检查命中失败：{exc}")
            self.match_hint_label.configure(foreground="#DC2626")

    def _update_preview(self) -> None:
        needle = self.find_text_var.get()
        col = self.column_var.get()
        if not needle:
            self.preview_var.set("—")
            return
        if not self.enabled_var.get() or col == UNMAPPED_TEXT_LABEL:
            self.preview_var.set(f"保留原文「{needle}」（未启用替换）")
            return
        if self._sample_row is None:
            self.preview_var.set(
                f"「{needle}」 → {self.prefix_var.get()}<{col}>{self.suffix_var.get()}"
            )
            return
        fmt_code = FORMAT_LABELS_TO_CODE.get(self.format_var.get(), "text")
        formatted = format_value(self._sample_row.values.get(col), fmt_code)
        self.preview_var.set(
            f"「{needle}」 → {self.prefix_var.get()}{formatted}{self.suffix_var.get()}"
        )

    def _on_confirm(self) -> None:
        needle = self.find_text_var.get()
        if not needle:
            messagebox.showwarning("提示", "请填写「原模板查找文字」。", parent=self)
            return
        col_val = self.column_var.get()
        actual_col = "" if col_val == UNMAPPED_TEXT_LABEL else col_val
        fmt_code = FORMAT_LABELS_TO_CODE.get(self.format_var.get(), "text")
        enabled = bool(self.enabled_var.get() and actual_col)
        source = "manual" if self._is_new else (self._source_rule.source if self._source_rule else "manual")
        new_rule = TextReplaceRule(
            find_text=needle,
            column=actual_col,
            fmt=fmt_code,
            prefix=self.prefix_var.get(),
            suffix=self.suffix_var.get(),
            enabled=enabled,
            source=source,
        )
        if self._docx_path and Path(self._docx_path).is_file():
            try:
                count_text_rule_matches(self._docx_path, [new_rule])
            except Exception:
                pass
        self.result = new_rule
        self.destroy()

    def _center_over_parent(self, parent: tk.Misc) -> None:
        self.update_idletasks()
        try:
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            w = self.winfo_width()
            h = self.winfo_height()
            x = max(0, px + (pw - w) // 2)
            y = max(0, py + (ph - h) // 2)
            self.geometry(f"+{x}+{y}")
        except tk.TclError:
            pass


class BatchGeneratorApp:
    """Word 模板批量生成工具主界面应用类（支持自动识别与手动兜底统一管理）。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        init_w = min(1100, max(900, sw - 80))
        init_h = min(820, max(640, sh - 90))
        self.root.geometry(f"{init_w}x{init_h}")
        self.root.minsize(880, 600)

        # 核心数据状态
        self.slots: List[HighlightSlot] = []
        self.mappings: List[FieldMapping] = []
        self.text_rules: List[TextReplaceRule] = []
        self.resolved_mode: str = "auto"
        self.detected_sample_row_number: Optional[int] = None
        self.dataset: Optional[ExcelDataset] = None
        self.selected_row_numbers: Set[int] = set()

        # 内部 UI 控制状态
        self._loading_editor: bool = False
        self._suppress_auto_events: bool = False
        self._selected_rule_iid: Optional[str] = None
        self._auto_suggested_output_dir: str = ""
        self._is_generating: bool = False
        self._preview_col_ids: List[str] = []
        self._sample_row_label_to_num: Dict[str, Optional[int]] = {
            AUTO_SAMPLE_ROW_LABEL: None
        }
        self._template_snippets_cache: Tuple[str, List[Tuple[str, str]]] = ("", [])

        # 区域一：文件、清单与识别模式变量
        self.template_var = tk.StringVar()
        self.excel_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.header_row_var = tk.StringVar(value="1")
        self.detect_mode_var = tk.StringVar(value=DETECTION_MODES["auto"])
        self.sample_row_var = tk.StringVar(value=AUTO_SAMPLE_ROW_LABEL)
        self.scan_hint_var = tk.StringVar(value="请选择 Word 模板和 Excel 清单开始")

        # 区域二：标签页 1 统一规则内联编辑变量
        self.mapping_summary_var = tk.StringVar(value="尚未扫描模板")
        self.edit_enabled_var = tk.BooleanVar(value=False)
        self.edit_find_text_var = tk.StringVar(value="")
        self.edit_column_var = tk.StringVar(value=UNMAPPED_HIGHLIGHT_LABEL)
        self.edit_format_var = tk.StringVar(value=FORMAT_OPTIONS["text"])
        self.edit_prefix_var = tk.StringVar(value="")
        self.edit_suffix_var = tk.StringVar(value="")
        self.edit_preview_var = tk.StringVar(value="—")

        # 区域二：标签页 2 预览统计变量
        self.preview_stats_var = tk.StringVar(value="尚未加载 Excel 清单")

        # 区域三：输出与执行变量
        self.filename_pattern_var = tk.StringVar(value="")
        self.name_col1_var = tk.StringVar(value=ROW_NUMBER_TOKEN)
        self.name_sep_var = tk.StringVar(value="下划线 _")
        self.name_col2_var = tk.StringVar(value=NO_SECOND_NAME_COL_LABEL)
        self.custom_filename_mode_var = tk.BooleanVar(value=False)
        self._syncing_filename_controls: bool = False
        self.filename_preview_var = tk.StringVar(value="—")
        self.group_by_var = tk.StringVar(value=NO_GROUP_LABEL)
        self.merge_enabled_var = tk.BooleanVar(value=False)
        self.merge_col1_var = tk.StringVar(value="")
        self.merge_col2_var = tk.StringVar(value=NO_MERGE_COL2_LABEL)
        self._merge_cols_user_edited: bool = False
        self.skip_hidden_var = tk.BooleanVar(value=False)
        self.remove_highlights_var = tk.BooleanVar(value=True)
        self.overwrite_var = tk.BooleanVar(value=True)
        self.export_merged_print_var = tk.BooleanVar(value=False)
        self.export_pdf_var = tk.BooleanVar(value=False)
        self.export_ledger_var = tk.BooleanVar(value=False)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(value="就绪")
        self._drop_hook: Optional[_WindowsFileDropHook] = None

        self._setup_style()
        self._build_layout()
        self._bind_events()
        self._set_editor_state(mode="disabled")
        self._install_file_drop_hook()

    # ------------------------------------------------------------------
    # 样式与界面构建
    # ------------------------------------------------------------------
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
        title_font = ("Microsoft YaHei UI", 11, "bold")

        self.root.option_add("*Font", base_font)
        self.root.configure(background="#F4F6F9")

        style.configure(".", font=base_font)
        style.configure("TFrame", background="#F4F6F9")
        style.configure("Header.TFrame", background="#1E3A5F")
        style.configure(
            "HeaderTitle.TLabel",
            background="#1E3A5F",
            foreground="#FFFFFF",
            font=title_font,
        )
        style.configure(
            "HeaderSub.TLabel",
            background="#1E3A5F",
            foreground="#CBD5E1",
            font=("Microsoft YaHei UI", 8),
        )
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
        style.configure("TCheckbutton", background="#F4F6F9")
        style.configure("TNotebook", background="#F4F6F9")
        style.configure("TNotebook.Tab", padding=(14, 6), font=bold_font)
        style.configure("Treeview", rowheight=26, font=base_font)
        style.configure("Treeview.Heading", font=bold_font)
        style.configure("TButton", padding=(9, 4))
        style.configure(
            "Accent.TButton",
            font=bold_font,
            padding=(14, 5),
        )

    def _build_layout(self) -> None:
        header = ttk.Frame(self.root, style="Header.TFrame", padding=(14, 6))
        header.pack(fill="x")
        ttk.Label(header, text=APP_TITLE, style="HeaderTitle.TLabel").pack(side="left")

        main = ttk.Frame(self.root, padding=(10, 6, 10, 8))
        main.pack(fill="both", expand=True)
        main.rowconfigure(1, weight=1, minsize=200)
        main.columnconfigure(0, weight=1)

        self._build_section_files(main)
        self._build_section_notebook(main)
        self._build_section_execution(main)

    def _build_section_files(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="一、文件与清单设置（支持直接拖入 Word / Excel / 文件夹）",
            padding=(10, 5),
        )
        frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        frame.columnconfigure(1, weight=1)

        # Row 0: Word 模板
        ttk.Label(frame, text="Word 模板 (.docx)：").grid(row=0, column=0, sticky="w", pady=2)
        ttk.Entry(frame, textvariable=self.template_var).grid(
            row=0, column=1, sticky="ew", padx=(6, 8), pady=2
        )
        ttk.Button(frame, text="浏览...", width=10, command=self._browse_template).grid(
            row=0, column=2, sticky="e", pady=2
        )

        # Row 1: Excel 清单
        ttk.Label(frame, text="Excel 清单 (.xlsx)：").grid(row=1, column=0, sticky="w", pady=2)
        ttk.Entry(frame, textvariable=self.excel_var).grid(
            row=1, column=1, sticky="ew", padx=(6, 8), pady=2
        )
        ttk.Button(frame, text="浏览...", width=10, command=self._browse_excel).grid(
            row=1, column=2, sticky="e", pady=2
        )

        # Row 2: 输出文件夹
        ttk.Label(frame, text="输出文件夹：").grid(row=2, column=0, sticky="w", pady=2)
        ttk.Entry(frame, textvariable=self.output_var).grid(
            row=2, column=1, sticky="ew", padx=(6, 8), pady=2
        )
        ttk.Button(frame, text="浏览...", width=10, command=self._browse_output_dir).grid(
            row=2, column=2, sticky="e", pady=2
        )

        # Row 3: 工作表 + 表头行号 + 识别模式
        row3 = ttk.Frame(frame)
        row3.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(5, 2))

        ttk.Label(row3, text="工作表 (Sheet)：").pack(side="left")
        self.sheet_combo = ttk.Combobox(
            row3,
            textvariable=self.sheet_var,
            state="readonly",
            width=20,
        )
        self.sheet_combo.pack(side="left", padx=(4, 14))

        ttk.Label(row3, text="表头行号：").pack(side="left")
        self.header_spin = ttk.Spinbox(
            row3,
            from_=1,
            to=200,
            textvariable=self.header_row_var,
            width=5,
            command=self._on_excel_option_changed,
        )
        self.header_spin.pack(side="left", padx=(4, 14))

        ttk.Label(row3, text="识别模式：").pack(side="left")
        self.detect_mode_combo = ttk.Combobox(
            row3,
            textvariable=self.detect_mode_var,
            values=DETECTION_MODE_LABELS,
            state="readonly",
            width=40,
        )
        self.detect_mode_combo.pack(side="left", padx=(4, 0), fill="x", expand=True)

        # Row 4: 基准样本行 + 重新扫描按钮 + 识别结果摘要
        row4 = ttk.Frame(frame)
        row4.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(2, 1))

        ttk.Label(row4, text="基准样本行：").pack(side="left")
        self.sample_row_combo = ttk.Combobox(
            row4,
            textvariable=self.sample_row_var,
            values=[AUTO_SAMPLE_ROW_LABEL],
            state="readonly",
            width=26,
        )
        self.sample_row_combo.pack(side="left", padx=(4, 12))

        self.rescan_btn = ttk.Button(
            row4,
            text="重新扫描并自动匹配",
            command=self.rescan_and_auto_map,
        )
        self.rescan_btn.pack(side="left")

        ttk.Label(
            row4,
            textvariable=self.scan_hint_var,
            style="Preview.TLabel",
        ).pack(side="left", padx=(12, 0), fill="x", expand=True)

    def _build_section_notebook(self, parent: ttk.Frame) -> None:
        self.notebook = ttk.Notebook(parent)
        self.notebook.grid(row=1, column=0, sticky="nsew", pady=(0, 6))

        self.tab_mapping = ttk.Frame(self.notebook, padding=8)
        self.tab_preview = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.tab_mapping, text=" 替换规则配置（自动识别 + 手动兜底） ")
        self.notebook.add(self.tab_preview, text=" 清单数据预览与勾选 ")

        self._build_rules_tab(self.tab_mapping)
        self._build_preview_tab(self.tab_preview)

    def _build_rules_tab(self, parent: ttk.Frame) -> None:
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)

        # 顶部工具栏
        toolbar = ttk.Frame(parent)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Button(
            toolbar,
            text="+ 新增手动替换规则",
            style="Accent.TButton",
            command=self._open_add_manual_rule_dialog,
        ).pack(side="left")
        ttk.Button(
            toolbar, text="编辑所选", command=self._open_selected_rule_dialog
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            toolbar, text="删除所选", command=self._delete_selected_rule
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            toolbar,
            text="刷新命中检查",
            command=lambda: self.refresh_text_rule_matches(show_feedback=True),
        ).pack(side="left", padx=(6, 0))
        ttk.Separator(toolbar, orient="vertical").pack(
            side="left", fill="y", padx=8, pady=2
        )
        ttk.Button(
            toolbar, text="保存配置方案", command=self._save_profile_dialog
        ).pack(side="left")
        ttk.Button(
            toolbar, text="加载配置方案", command=self._load_profile_dialog
        ).pack(side="left", padx=(6, 0))

        ttk.Label(
            toolbar,
            textvariable=self.mapping_summary_var,
            style="Muted.TLabel",
        ).pack(side="right")

        # 统一规则表 Treeview（同时展示高亮槽位映射与文本/手动替换规则）
        tree_wrap = ttk.Frame(parent)
        tree_wrap.grid(row=1, column=0, sticky="nsew")
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        cols = (
            "idx",
            "source",
            "location",
            "find_text",
            "column",
            "fmt",
            "prefix",
            "status",
        )
        self.mapping_tree = ttk.Treeview(
            tree_wrap,
            columns=cols,
            show="headings",
            selectmode="browse",
        )
        self.rules_tree = self.mapping_tree

        headings = {
            "idx": ("序号", 44, "center"),
            "source": ("来源", 74, "center"),
            "location": ("位置 / 命中", 140, "w"),
            "find_text": ("原模板文字", 200, "w"),
            "column": ("对应 Excel 列", 155, "w"),
            "fmt": ("数据格式", 145, "w"),
            "prefix": ("保留前缀", 88, "w"),
            "status": ("状态 / 首行预览", 170, "w"),
        }
        for col_id, (text, width, anchor) in headings.items():
            self.mapping_tree.heading(col_id, text=text, anchor=anchor)
            self.mapping_tree.column(
                col_id,
                width=width,
                minwidth=42,
                anchor=anchor,
                stretch=(col_id in ("find_text", "column", "status")),
            )

        self.mapping_tree.tag_configure("odd", background="#FFFFFF")
        self.mapping_tree.tag_configure("even", background="#F8FAFC")
        self.mapping_tree.tag_configure("manual", background="#EFF6FF")
        self.mapping_tree.tag_configure("unmapped", foreground="#9CA3AF")
        self.mapping_tree.tag_configure("disabled", foreground="#6B7280")
        self.mapping_tree.tag_configure("zero_hit", foreground="#DC2626")

        v_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.mapping_tree.yview
        )
        h_scroll = ttk.Scrollbar(
            tree_wrap, orient="horizontal", command=self.mapping_tree.xview
        )
        self.mapping_tree.configure(
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set
        )

        self.mapping_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        # 底部：所选规则快捷编辑区（支持高亮槽位与文本/手动规则即时编辑）
        editor = ttk.LabelFrame(
            parent,
            text="所选规则快捷编辑区（点选上方任意行即时修改，双击弹窗详细编辑）",
            padding=(10, 6),
        )
        editor.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        editor.columnconfigure(2, weight=1)
        editor.columnconfigure(4, weight=1)
        editor.columnconfigure(6, weight=1)

        # Row 0: 启用 + 模板查找文本 + 对应 Excel 列 + 数据格式
        self.edit_enabled_chk = ttk.Checkbutton(
            editor, text="启用替换", variable=self.edit_enabled_var
        )
        self.edit_enabled_chk.grid(row=0, column=0, sticky="w", padx=(0, 10), pady=2)

        ttk.Label(editor, text="模板查找文本：").grid(row=0, column=1, sticky="w", pady=2)
        self.edit_find_text_entry = ttk.Entry(
            editor, textvariable=self.edit_find_text_var, width=22
        )
        self.edit_find_text_entry.grid(
            row=0, column=2, sticky="ew", padx=(4, 12), pady=2
        )

        ttk.Label(editor, text="对应 Excel 列：").grid(row=0, column=3, sticky="w", pady=2)
        self.edit_column_combo = ttk.Combobox(
            editor,
            textvariable=self.edit_column_var,
            values=[UNMAPPED_HIGHLIGHT_LABEL],
            state="readonly",
            width=22,
        )
        self.edit_column_combo.grid(row=0, column=4, sticky="ew", padx=(4, 12), pady=2)

        ttk.Label(editor, text="数据格式：").grid(row=0, column=5, sticky="w", pady=2)
        self.edit_format_combo = ttk.Combobox(
            editor,
            textvariable=self.edit_format_var,
            values=FORMAT_LABELS,
            state="readonly",
            width=26,
        )
        self.edit_format_combo.grid(row=0, column=6, sticky="ew", padx=(4, 0), pady=2)

        # Row 1: 保留前缀 + 保留后缀 + 首行替换预览
        ttk.Label(editor, text="保留前缀：").grid(row=1, column=0, sticky="w", pady=(4, 2))
        self.edit_prefix_entry = ttk.Entry(
            editor, textvariable=self.edit_prefix_var, width=18
        )
        self.edit_prefix_entry.grid(
            row=1, column=1, columnspan=2, sticky="ew", padx=(4, 12), pady=(4, 2)
        )

        ttk.Label(editor, text="保留后缀：").grid(row=1, column=3, sticky="w", pady=(4, 2))
        self.edit_suffix_entry = ttk.Entry(
            editor, textvariable=self.edit_suffix_var, width=16
        )
        self.edit_suffix_entry.grid(
            row=1, column=4, sticky="ew", padx=(4, 12), pady=(4, 2)
        )

        preview_box = ttk.Frame(editor)
        preview_box.grid(row=1, column=5, columnspan=2, sticky="ew", pady=(4, 2))
        ttk.Label(preview_box, text="首行效果：", style="Muted.TLabel").pack(side="left")
        ttk.Label(
            preview_box, textvariable=self.edit_preview_var, style="Preview.TLabel"
        ).pack(side="left", padx=(2, 0))

    def _build_preview_tab(self, parent: ttk.Frame) -> None:
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)

        toolbar = ttk.Frame(parent)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Button(toolbar, text="全选", command=self._select_all_rows).pack(side="left")
        ttk.Button(
            toolbar, text="仅选可见行", command=self._select_visible_rows
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            toolbar, text="取消全选", command=self._deselect_all_rows
        ).pack(side="left", padx=(6, 0))

        ttk.Label(
            toolbar,
            text="（提示：单击任意行可切换勾选状态）",
            style="Muted.TLabel",
        ).pack(side="left", padx=(12, 0))

        ttk.Label(
            toolbar,
            textvariable=self.preview_stats_var,
            style="Preview.TLabel",
        ).pack(side="right")

        tree_wrap = ttk.Frame(parent)
        tree_wrap.grid(row=1, column=0, sticky="nsew")
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        self.preview_tree = ttk.Treeview(
            tree_wrap,
            columns=("_check", "_row", "_visible"),
            show="headings",
            selectmode="none",
        )
        self.preview_tree.heading("_check", text="勾选", anchor="center")
        self.preview_tree.heading("_row", text="行号", anchor="center")
        self.preview_tree.heading("_visible", text="状态", anchor="center")
        self.preview_tree.column("_check", width=50, minwidth=44, anchor="center", stretch=False)
        self.preview_tree.column("_row", width=56, minwidth=48, anchor="center", stretch=False)
        self.preview_tree.column("_visible", width=62, minwidth=54, anchor="center", stretch=False)

        self.preview_tree.tag_configure("visible_odd", background="#FFFFFF", foreground="#111827")
        self.preview_tree.tag_configure("visible_even", background="#F8FAFC", foreground="#111827")
        self.preview_tree.tag_configure("hidden_odd", background="#F3F4F6", foreground="#9CA3AF")
        self.preview_tree.tag_configure("hidden_even", background="#ECEEF2", foreground="#9CA3AF")

        v_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.preview_tree.yview
        )
        h_scroll = ttk.Scrollbar(
            tree_wrap, orient="horizontal", command=self.preview_tree.xview
        )
        self.preview_tree.configure(
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set
        )

        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

    def _build_section_execution(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="三、输出选项与执行", padding=(10, 5))
        frame.grid(row=2, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        # Row 0: 直观的「输出文件命名」选择器（下拉选择列名拼接，零学习成本）
        ttk.Label(frame, text="输出文件命名：").grid(row=0, column=0, sticky="w", pady=2)
        naming_row = ttk.Frame(frame)
        naming_row.grid(row=0, column=1, columnspan=2, sticky="ew", padx=(6, 0), pady=2)

        ttk.Label(naming_row, text="主名称列", style="Muted.TLabel").pack(side="left")
        self.name_col1_combo = ttk.Combobox(
            naming_row,
            textvariable=self.name_col1_var,
            values=[ROW_NUMBER_TOKEN],
            state="readonly",
            width=18,
        )
        self.name_col1_combo.pack(side="left", padx=(4, 8))

        ttk.Label(naming_row, text="+", style="Muted.TLabel").pack(side="left")
        self.name_sep_combo = ttk.Combobox(
            naming_row,
            textvariable=self.name_sep_var,
            values=list(FILENAME_SEPARATORS.keys()),
            state="readonly",
            width=10,
        )
        self.name_sep_combo.pack(side="left", padx=(6, 6))
        ttk.Label(naming_row, text="+", style="Muted.TLabel").pack(side="left")

        ttk.Label(naming_row, text="附加列", style="Muted.TLabel").pack(side="left", padx=(6, 0))
        self.name_col2_combo = ttk.Combobox(
            naming_row,
            textvariable=self.name_col2_var,
            values=[NO_SECOND_NAME_COL_LABEL, ROW_NUMBER_TOKEN],
            state="readonly",
            width=20,
        )
        self.name_col2_combo.pack(side="left", padx=(4, 12))

        ttk.Checkbutton(
            naming_row,
            text="自定义命名规则",
            variable=self.custom_filename_mode_var,
            command=self._toggle_custom_filename_row,
        ).pack(side="left")

        # Row 1: 可选高级自定义行（默认隐藏，仅在勾选「自定义命名规则」时显示）
        self.custom_filename_frame = ttk.Frame(frame)
        self.custom_filename_frame.columnconfigure(0, weight=1)
        self.filename_entry = ttk.Entry(
            self.custom_filename_frame, textvariable=self.filename_pattern_var
        )
        self.filename_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        ttk.Label(
            self.custom_filename_frame,
            text="用 {列名} 表示引用 Excel 列，如 {索引号}_{单位名称-最新名称}",
            style="Muted.TLabel",
        ).grid(row=0, column=1, sticky="e")

        # Row 2: 命名效果示例
        ttk.Label(frame, text="命名效果示例：", style="Muted.TLabel").grid(
            row=2, column=0, sticky="w", pady=(1, 2)
        )
        ttk.Label(
            frame,
            textvariable=self.filename_preview_var,
            style="Preview.TLabel",
        ).grid(row=2, column=1, columnspan=2, sticky="w", padx=(6, 0), pady=(1, 2))

        # Row 3: 按列分文件夹 + 基础选项
        opt_row = ttk.Frame(frame)
        opt_row.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(1, 2))

        ttk.Label(opt_row, text="按列分文件夹：").pack(side="left")
        self.group_by_combo = ttk.Combobox(
            opt_row,
            textvariable=self.group_by_var,
            values=[NO_GROUP_LABEL],
            state="readonly",
            width=22,
        )
        self.group_by_combo.pack(side="left", padx=(4, 14))

        ttk.Checkbutton(
            opt_row,
            text="跳过 Excel 筛选隐藏行",
            variable=self.skip_hidden_var,
            command=self._on_output_option_changed,
        ).pack(side="left", padx=(0, 12))

        ttk.Checkbutton(
            opt_row,
            text="清除黄色高亮（推荐）",
            variable=self.remove_highlights_var,
        ).pack(side="left", padx=(0, 12))

        ttk.Checkbutton(
            opt_row,
            text="覆盖同名文件",
            variable=self.overwrite_var,
        ).pack(side="left")

        # Row 4: 一对多多行合并设置（紧凑单行）
        merge_row = ttk.Frame(frame)
        merge_row.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(1, 2))

        ttk.Label(merge_row, text="合并同组明细：").pack(side="left")
        ttk.Checkbutton(
            merge_row,
            text="同一对象多行合并进同份Word表格",
            variable=self.merge_enabled_var,
            command=self._on_merge_option_changed,
        ).pack(side="left", padx=(4, 10))

        ttk.Label(merge_row, text="依据列1", style="Muted.TLabel").pack(side="left")
        self.merge_col1_combo = ttk.Combobox(
            merge_row,
            textvariable=self.merge_col1_var,
            values=[],
            state="disabled",
            width=18,
        )
        self.merge_col1_combo.pack(side="left", padx=(4, 8))

        ttk.Label(merge_row, text="+ 列2（可选）", style="Muted.TLabel").pack(side="left")
        self.merge_col2_combo = ttk.Combobox(
            merge_row,
            textvariable=self.merge_col2_var,
            values=[NO_MERGE_COL2_LABEL],
            state="disabled",
            width=18,
        )
        self.merge_col2_combo.pack(side="left", padx=(4, 0))

        # Row 5: 三大导出增强选项
        export_row = ttk.Frame(frame)
        export_row.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(1, 3))

        ttk.Label(export_row, text="导出增强：").pack(side="left")
        ttk.Checkbutton(
            export_row,
            text="导出合并打印总档(.docx)",
            variable=self.export_merged_print_var,
        ).pack(side="left", padx=(4, 14))

        ttk.Checkbutton(
            export_row,
            text="同步转PDF（需Word/WPS）",
            variable=self.export_pdf_var,
        ).pack(side="left", padx=(0, 14))

        ttk.Checkbutton(
            export_row,
            text="导出发函控制清单(.xlsx)",
            variable=self.export_ledger_var,
        ).pack(side="left")

        # Row 6: 执行按钮、进度条、状态文本
        action_row = ttk.Frame(frame)
        action_row.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(1, 3))

        self.generate_btn = ttk.Button(
            action_row,
            text="开始批量生成",
            style="Accent.TButton",
            command=self._start_batch_generation,
        )
        self.generate_btn.pack(side="left")

        self.open_dir_btn = ttk.Button(
            action_row,
            text="打开输出文件夹",
            command=self._open_output_dir,
        )
        self.open_dir_btn.pack(side="left", padx=(8, 14))

        self.progress_bar = ttk.Progressbar(
            action_row,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
        )
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 10))

        ttk.Label(
            action_row,
            textvariable=self.status_var,
            style="Muted.TLabel",
            width=24,
            anchor="e",
        ).pack(side="right")

        # Row 7: 生成日志输出区（紧凑 3 行高度，为中间规则表留出充足空间）
        log_wrap = ttk.Frame(frame)
        log_wrap.grid(row=7, column=0, columnspan=3, sticky="ew")
        log_wrap.columnconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_wrap,
            height=3,
            wrap="word",
            state="disabled",
            background="#FFFFFF",
            foreground="#1F2937",
            relief="solid",
            borderwidth=1,
            font=("Microsoft YaHei UI", 8),
        )
        log_scroll = ttk.Scrollbar(
            log_wrap, orient="vertical", command=self.log_text.yview
        )
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=0, column=0, sticky="ew")
        log_scroll.grid(row=0, column=1, sticky="ns")

    def _bind_events(self) -> None:
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_excel_option_changed)
        self.header_spin.bind("<Return>", self._on_excel_option_changed)
        self.header_spin.bind("<FocusOut>", self._on_excel_option_changed)
        self.detect_mode_combo.bind("<<ComboboxSelected>>", self._on_detect_mode_changed)
        self.sample_row_combo.bind("<<ComboboxSelected>>", self._on_sample_row_changed)

        self.mapping_tree.bind("<<TreeviewSelect>>", self._on_rule_select)
        self.mapping_tree.bind("<Double-1>", lambda _e: self._open_selected_rule_dialog())

        self.preview_tree.bind("<Button-1>", self._on_preview_click)

        # 内联编辑器即时同步
        self.edit_enabled_var.trace_add("write", self._on_editor_changed)
        self.edit_find_text_var.trace_add("write", self._on_editor_changed)
        self.edit_column_var.trace_add("write", self._on_editor_column_changed)
        self.edit_format_var.trace_add("write", self._on_editor_changed)
        self.edit_prefix_var.trace_add("write", self._on_editor_changed)
        self.edit_suffix_var.trace_add("write", self._on_editor_changed)
        self.edit_find_text_entry.bind("<FocusOut>", self._on_editor_find_text_commit)
        self.edit_find_text_entry.bind("<Return>", self._on_editor_find_text_commit)

        # 文件名、分组与多行合并选项实时预览
        self.name_col1_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_simple_naming_changed())
        self.name_sep_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_simple_naming_changed())
        self.name_col2_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_simple_naming_changed())
        self.merge_col1_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_merge_combo_selected())
        self.merge_col2_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_merge_combo_selected())
        self.filename_pattern_var.trace_add("write", lambda *_: self._update_filename_preview())
        self.group_by_var.trace_add("write", lambda *_: self._update_filename_preview())
        self.root.bind("<Destroy>", self._on_root_destroy, add="+")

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
        """处理拖入窗口的文件/文件夹路径（可由 WM_DROPFILES 回调或测试直接调用）。"""
        if not paths:
            return

        new_tpl: Optional[str] = None
        new_excel: Optional[str] = None
        new_dir: Optional[str] = None

        for raw in paths:
            cleaned = str(raw or "").strip().strip('"')
            if not cleaned:
                continue
            p = Path(cleaned)
            if p.is_dir():
                if new_dir is None:
                    new_dir = str(p)
                continue
            if not p.is_file():
                continue
            if p.name.startswith("~$"):
                continue
            ext = p.suffix.lower()
            if ext == ".docx" and new_tpl is None:
                new_tpl = str(p)
            elif ext in (".xlsx", ".xlsm") and new_excel is None:
                new_excel = str(p)

        if not new_tpl and not new_excel and not new_dir:
            self._append_log("拖入的项目不包含受支持的 .docx 模板、.xlsx 清单或文件夹。")
            if show_errors:
                messagebox.showinfo(
                    "拖放提示",
                    "请拖入 Word 模板（.docx）、Excel 清单（.xlsx/.xlsm）或输出文件夹。",
                    parent=self.root,
                )
            return

        if new_dir is not None:
            self.output_var.set(new_dir)
            self._auto_suggested_output_dir = ""
            self._append_log(f"已通过拖拽设置输出文件夹：{new_dir}")

        if new_tpl is not None and new_excel is not None:
            self.template_var.set(new_tpl)
            self._template_snippets_cache = ("", [])
            self.excel_var.set(new_excel)
            self.sheet_var.set("")
            self.sample_row_var.set(AUTO_SAMPLE_ROW_LABEL)
            if new_dir is None:
                self._suggest_default_output_dir()
            self._append_log(
                f"已通过拖拽同时加载模板「{Path(new_tpl).name}」与清单「{Path(new_excel).name}」。"
            )
            self.rescan_and_auto_map(show_errors=show_errors)
        elif new_tpl is not None:
            self._append_log(f"已通过拖拽加载 Word 模板：{Path(new_tpl).name}")
            self.set_template_path(new_tpl, show_errors=show_errors)
        elif new_excel is not None:
            self._append_log(f"已通过拖拽加载 Excel 清单：{Path(new_excel).name}")
            self.set_excel_path(new_excel, show_errors=show_errors)
        elif new_dir is not None:
            self.status_var.set("已更新输出文件夹")

    # ------------------------------------------------------------------
    # 识别模式、基准样本行与文件加载
    # ------------------------------------------------------------------
    def _get_detect_mode_code(self) -> str:
        return DETECTION_LABELS_TO_CODE.get(self.detect_mode_var.get(), "auto")

    def _get_selected_sample_row_number(self) -> Optional[int]:
        return self._sample_row_label_to_num.get(self.sample_row_var.get(), None)

    def set_detect_mode(
        self, mode_code: str, rescan: bool = True, show_errors: bool = True
    ) -> None:
        """编程或 UI 设置识别模式（auto/highlight/sample/placeholder/manual）。"""
        if mode_code not in DETECTION_MODES:
            raise ValueError(f"不支持的识别模式：{mode_code}")
        self._suppress_auto_events = True
        try:
            self.detect_mode_var.set(DETECTION_MODES[mode_code])
        finally:
            self._suppress_auto_events = False
        if rescan and self.template_var.get().strip() and self.excel_var.get().strip():
            self.rescan_and_auto_map(show_errors=show_errors)

    def set_sample_row(
        self, row_number: Optional[int], rescan: bool = True, show_errors: bool = True
    ) -> None:
        """设置样本反推使用的基准样本行号（None 表示自动匹配）。"""
        target_label = AUTO_SAMPLE_ROW_LABEL
        if row_number is not None:
            for lbl, num in self._sample_row_label_to_num.items():
                if num == row_number:
                    target_label = lbl
                    break
        self._suppress_auto_events = True
        try:
            self.sample_row_var.set(target_label)
        finally:
            self._suppress_auto_events = False
        if rescan and self.template_var.get().strip() and self.excel_var.get().strip():
            self.rescan_and_auto_map(show_errors=show_errors)

    def _on_detect_mode_changed(self, _event: object = None) -> None:
        if self._suppress_auto_events:
            return
        if self.template_var.get().strip() and self.excel_var.get().strip():
            self.rescan_and_auto_map(show_errors=True)
        elif self.template_var.get().strip():
            self._scan_template_only(show_errors=True)

    def _on_sample_row_changed(self, _event: object = None) -> None:
        if self._suppress_auto_events:
            return
        if not (self.template_var.get().strip() and self.excel_var.get().strip()):
            return
        mode = self._get_detect_mode_code()
        if mode in ("auto", "sample"):
            self.rescan_and_auto_map(show_errors=True)

    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root,
            title="选择 Word 模板文件",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if path:
            self.set_template_path(path)

    def _browse_excel(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root,
            title="选择 Excel 数据清单",
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if path:
            self.set_excel_path(path)

    def _browse_output_dir(self) -> None:
        initial = self.output_var.get().strip() or None
        folder = filedialog.askdirectory(
            parent=self.root,
            title="选择生成结果输出文件夹",
            initialdir=initial,
        )
        if folder:
            self.output_var.set(folder)
            self._auto_suggested_output_dir = ""

    def set_template_path(self, path: str, show_errors: bool = True) -> None:
        """设置 Word 模板路径，自动扫描并在条件齐全时执行自动识别。"""
        self.template_var.set(path)
        self._template_snippets_cache = ("", [])
        self._suggest_default_output_dir()
        if self.excel_var.get().strip():
            self.rescan_and_auto_map(show_errors=show_errors)
        else:
            self._scan_template_only(show_errors=show_errors)

    def set_excel_path(self, path: str, show_errors: bool = True) -> None:
        """设置 Excel 清单路径，刷新工作表、样本行与建议输出目录，并自动识别。"""
        self.excel_var.set(path)
        self.sheet_var.set("")
        self.sample_row_var.set(AUTO_SAMPLE_ROW_LABEL)
        self._suggest_default_output_dir()
        if self.template_var.get().strip():
            self.rescan_and_auto_map(show_errors=show_errors)
        else:
            self._load_excel_only(show_errors=show_errors)

    def _suggest_default_output_dir(self) -> None:
        current = self.output_var.get().strip()
        if current and current != self._auto_suggested_output_dir:
            return
        excel_path = self.excel_var.get().strip()
        tpl_path = self.template_var.get().strip()
        base_file = Path(excel_path) if excel_path else (Path(tpl_path) if tpl_path else None)
        if base_file is None:
            return
        stem = Path(tpl_path).stem if tpl_path else base_file.stem
        suggested = str(base_file.parent / f"{stem}_批量生成")
        self.output_var.set(suggested)
        self._auto_suggested_output_dir = suggested

    def _get_header_row(self) -> int:
        raw = self.header_row_var.get().strip()
        try:
            val = int(raw)
            if val < 1:
                raise ValueError("表头行号必须大于等于 1")
            return val
        except ValueError as exc:
            raise ValueError("表头行号必须为正整数（如 1）") from exc

    def _get_template_snippets(self) -> List[Tuple[str, str]]:
        tpl_path = self.template_var.get().strip()
        if not tpl_path or not Path(tpl_path).is_file():
            return []
        if self._template_snippets_cache[0] == tpl_path:
            return self._template_snippets_cache[1]
        try:
            snippets = extract_template_text_snippets(tpl_path)
            self._template_snippets_cache = (tpl_path, snippets)
            return snippets
        except Exception:
            return []

    def _extract_preserved_manual_rules(self, tpl_path: str) -> List[TextReplaceRule]:
        """保留用户手动添加的替换规则，并刷新其在当前模板中的命中统计。"""
        manual_rules = [
            TextReplaceRule.from_dict(r.to_dict())
            for r in self.text_rules
            if r.source == "manual"
        ]
        if manual_rules and tpl_path and Path(tpl_path).is_file():
            try:
                count_text_rule_matches(tpl_path, manual_rules)
            except Exception:
                pass
        return manual_rules

    def _scan_template_only(self, show_errors: bool = True) -> bool:
        tpl_path = self.template_var.get().strip()
        if not tpl_path:
            return False
        mode = self._get_detect_mode_code()
        preserved_manual = self._extract_preserved_manual_rules(tpl_path)
        try:
            slots = scan_docx_highlights(tpl_path) if mode in ("auto", "highlight") else []
            ph_rules = (
                scan_docx_placeholders(tpl_path, None)
                if (mode == "placeholder" or (mode == "auto" and not slots))
                else []
            )
            self.slots = slots
            self.mappings = [
                FieldMapping(
                    slot_id=s.slot_id,
                    part_name=s.part_name,
                    location=s.location,
                    original_text=s.original_text,
                    prefix=s.prefix,
                    suffix="",
                    column="",
                    fmt="text",
                    enabled=False,
                )
                for s in slots
            ]
            self.text_rules = ph_rules + preserved_manual
            if slots:
                self.resolved_mode = "highlight"
                hint = f"已扫描 {len(slots)} 个黄色高亮槽位，请继续选择 Excel 清单"
            elif ph_rules:
                self.resolved_mode = "placeholder"
                hint = f"已扫描 {len(ph_rules)} 个 {{{{占位符}}}}，请继续选择 Excel 清单"
            else:
                self.resolved_mode = "manual" if mode == "manual" else "sample"
                hint = "模板无黄色高亮；选择 Excel 清单后将自动启用「无高亮智能样本反推」，也可随时手动新增规则"
            self._refresh_rules_tree()
            self.scan_hint_var.set(hint)
            self._append_log(f"已扫描模板「{Path(tpl_path).name}」：{hint}")
            return True
        except Exception as exc:
            if show_errors:
                messagebox.showerror("扫描 Word 模板失败", str(exc), parent=self.root)
            self._append_log(f"[错误] 扫描模板失败：{exc}")
            return False

    def _load_excel_only(self, show_errors: bool = True) -> bool:
        excel_path = self.excel_var.get().strip()
        if not excel_path:
            return False
        try:
            header_row = self._get_header_row()
            sheet = self.sheet_var.get() or None
            dataset = load_excel_data(excel_path, sheet_name=sheet, header_row=header_row)
            self._apply_loaded_dataset(dataset)
            if not self.filename_pattern_var.get().strip():
                self._apply_filename_pattern_to_ui(suggest_filename_pattern(dataset, [], []))
            self._update_filename_preview()
            self.scan_hint_var.set(
                f"已加载清单（{len(dataset.rows)} 行，{len(dataset.headers)} 列），请继续选择 Word 模板"
            )
            self._append_log(
                f"已读取清单「{Path(excel_path).name}」工作表「{dataset.active_sheet}」："
                f"共 {len(dataset.rows)} 行（可见 {dataset.visible_count} / 隐藏 {dataset.hidden_count}）。"
            )
            return True
        except Exception as exc:
            if show_errors:
                messagebox.showerror("读取 Excel 清单失败", str(exc), parent=self.root)
            self._append_log(f"[错误] 读取清单失败：{exc}")
            return False

    def _build_sample_row_options(self, dataset: ExcelDataset) -> None:
        prev_num = self._get_selected_sample_row_number()
        mapping: Dict[str, Optional[int]] = {AUTO_SAMPLE_ROW_LABEL: None}
        labels: List[str] = [AUTO_SAMPLE_ROW_LABEL]

        # 挑选 1~2 个代表性字段作为下拉框行摘要，方便用户辨认
        preview_cols: List[str] = []
        for kw in ("索引", "编号", "单位", "公司", "名称", "客户"):
            col = next((h for h in dataset.headers if kw in h and h not in preview_cols), None)
            if col:
                preview_cols.append(col)
            if len(preview_cols) >= 2:
                break
        if not preview_cols:
            preview_cols = list(dataset.headers[:2])

        selected_label = AUTO_SAMPLE_ROW_LABEL
        for row in dataset.rows:
            parts = [
                _truncate_text(row.display_values.get(c, ""), 16)
                for c in preview_cols
                if row.display_values.get(c, "")
            ]
            brief = " / ".join(parts) if parts else "（空摘要）"
            label = f"第 {row.row_number} 行 | {brief}"
            mapping[label] = row.row_number
            labels.append(label)
            if prev_num is not None and row.row_number == prev_num:
                selected_label = label

        self._sample_row_label_to_num = mapping
        self.sample_row_combo["values"] = labels
        self._suppress_auto_events = True
        try:
            self.sample_row_var.set(selected_label)
        finally:
            self._suppress_auto_events = False

    def _apply_loaded_dataset(self, dataset: ExcelDataset) -> None:
        self.dataset = dataset
        self.sheet_combo["values"] = dataset.sheet_names
        self.sheet_var.set(dataset.active_sheet)
        self.selected_row_numbers = {r.row_number for r in dataset.rows}

        self._build_sample_row_options(dataset)

        col1_values = dataset.headers + [ROW_NUMBER_TOKEN]
        col2_values = [NO_SECOND_NAME_COL_LABEL] + dataset.headers + [ROW_NUMBER_TOKEN]
        self.name_col1_combo["values"] = col1_values
        self.name_col2_combo["values"] = col2_values
        if col1_values and self.name_col1_var.get() not in col1_values:
            self.name_col1_var.set(col1_values[0])
        if self.name_col2_var.get() not in col2_values:
            self.name_col2_var.set(NO_SECOND_NAME_COL_LABEL)

        group_values = [NO_GROUP_LABEL] + dataset.headers
        self.group_by_combo["values"] = group_values
        if self.group_by_var.get() not in group_values:
            self.group_by_var.set(NO_GROUP_LABEL)

        # 更新一对多多行合并依据列下拉（智能预选默认列）
        merge_col1_vals = list(dataset.headers)
        merge_col2_vals = [NO_MERGE_COL2_LABEL] + list(dataset.headers)
        self.merge_col1_combo["values"] = merge_col1_vals
        self.merge_col2_combo["values"] = merge_col2_vals
        default_m1, default_m2 = self._suggest_default_merge_columns(dataset.headers)
        if not self._merge_cols_user_edited or self.merge_col1_var.get() not in merge_col1_vals:
            self.merge_col1_var.set(default_m1)
        if not self._merge_cols_user_edited or self.merge_col2_var.get() not in merge_col2_vals:
            self.merge_col2_var.set(default_m2)
        self._sync_merge_combos_state()

        self._refresh_preview_tree()
        self._update_preview_stats()

    def _on_excel_option_changed(self, _event: object = None) -> None:
        if self._suppress_auto_events:
            return
        if not self.excel_var.get().strip():
            return
        if self.template_var.get().strip():
            self.rescan_and_auto_map(show_errors=True)
        else:
            self._load_excel_only(show_errors=True)

    def rescan_and_auto_map(self, show_errors: bool = True) -> bool:
        """重新扫描模板与清单，调用 auto_detect_template 自动识别，同时保留已有手动规则。"""
        tpl_path = self.template_var.get().strip()
        excel_path = self.excel_var.get().strip()

        if not tpl_path and not excel_path:
            if show_errors:
                messagebox.showwarning(
                    "提示", "请先选择 Word 模板和 Excel 清单文件。", parent=self.root
                )
            return False
        if tpl_path and not excel_path:
            return self._scan_template_only(show_errors=show_errors)
        if excel_path and not tpl_path:
            return self._load_excel_only(show_errors=show_errors)

        mode = self._get_detect_mode_code()
        sample_row_no = self._get_selected_sample_row_number()
        preserved_manual = self._extract_preserved_manual_rules(tpl_path)

        try:
            header_row = self._get_header_row()
            sheet = self.sheet_var.get() or None
            dataset = load_excel_data(excel_path, sheet_name=sheet, header_row=header_row)
            detect_result: AutoDetectResult = auto_detect_template(
                tpl_path,
                dataset,
                mode=mode,
                sample_row_number=sample_row_no,
            )
            combined_text_rules = list(detect_result.text_rules) + preserved_manual
            pattern = suggest_filename_pattern(
                dataset, detect_result.mappings, combined_text_rules
            )
        except Exception as exc:
            if show_errors:
                messagebox.showerror("扫描与自动匹配失败", str(exc), parent=self.root)
            self._append_log(f"[错误] 扫描与自动匹配失败：{exc}")
            return False

        self.slots = list(detect_result.slots)
        self.mappings = list(detect_result.mappings)
        self.text_rules = combined_text_rules
        self.resolved_mode = detect_result.resolved_mode
        self.detected_sample_row_number = detect_result.sample_row_number

        self._apply_loaded_dataset(dataset)
        self._apply_filename_pattern_to_ui(pattern)
        self._refresh_rules_tree()
        self._update_filename_preview()

        summary_msg = detect_result.summary_message
        if preserved_manual:
            summary_msg += f"（已保留 {len(preserved_manual)} 条手动规则）"
        self.scan_hint_var.set(summary_msg)
        self.status_var.set("自动识别完成")
        self._append_log(summary_msg)
        return True

    # ------------------------------------------------------------------
    # 标签页 1：统一替换规则表、快捷编辑与手动兜底
    # ------------------------------------------------------------------
    def _parse_rule_iid(self, iid: str) -> Tuple[str, int]:
        kind, raw_idx = iid.split(":", 1)
        return kind, int(raw_idx)

    def _get_slot_mapping_by_id(self, slot_id: int) -> Optional[FieldMapping]:
        for m in self.mappings:
            if m.slot_id == slot_id:
                return m
        return None

    def _format_rule_preview(
        self,
        enabled: bool,
        column: str,
        fmt: str,
        prefix: str,
        suffix: str,
        fallback_text: str,
    ) -> str:
        if not enabled or not column:
            return fallback_text
        if self.dataset and column not in self.dataset.headers:
            return f"列缺失：{column}"
        sample_row = self._get_first_effective_row() or (
            self.dataset.rows[0] if self.dataset and self.dataset.rows else None
        )
        if sample_row is None:
            return f"启用 → {prefix}<{column}>{suffix}"
        val = format_value(sample_row.values.get(column), fmt)
        return f"启用 → {_truncate_text(f'{prefix}{val}{suffix}', 24)}"

    def _mapping_row_values(self, disp_idx: int, mapping: FieldMapping) -> tuple:
        col_disp = mapping.column if mapping.column else UNMAPPED_HIGHLIGHT_LABEL
        fmt_disp = FORMAT_OPTIONS.get(mapping.fmt, mapping.fmt)
        fallback = "已禁用(去高亮)" if mapping.column else "仅去高亮"
        status_disp = self._format_rule_preview(
            mapping.enabled,
            mapping.column,
            mapping.fmt,
            mapping.prefix,
            mapping.suffix,
            fallback,
        )
        return (
            disp_idx,
            RULE_SOURCE_LABELS["highlight"],
            mapping.location,
            mapping.original_text,
            col_disp,
            fmt_disp,
            mapping.prefix,
            status_disp,
        )

    def _text_rule_row_values(self, disp_idx: int, rule: TextReplaceRule) -> tuple:
        source_disp = RULE_SOURCE_LABELS.get(rule.source, "手动指定")
        if rule.match_count > 0:
            loc_suffix = f" · {rule.locations[0]}" if len(rule.locations) == 1 else ""
            loc_disp = f"命中 {rule.match_count} 处{loc_suffix}"
        else:
            loc_disp = "命中 0 处（未匹配）"

        col_disp = rule.column if rule.column else UNMAPPED_TEXT_LABEL
        fmt_disp = FORMAT_OPTIONS.get(rule.fmt, rule.fmt)

        if rule.enabled and rule.column and rule.match_count == 0 and self.template_var.get().strip():
            status_disp = "未命中(0处)"
        else:
            fallback = "已禁用" if rule.column else "未指定列"
            status_disp = self._format_rule_preview(
                rule.enabled,
                rule.column,
                rule.fmt,
                rule.prefix,
                rule.suffix,
                fallback,
            )
        return (
            disp_idx,
            source_disp,
            loc_disp,
            rule.find_text,
            col_disp,
            fmt_disp,
            rule.prefix,
            status_disp,
        )

    def _mapping_row_tags(self, row_pos: int, mapping: FieldMapping) -> tuple:
        stripe = "odd" if row_pos % 2 == 0 else "even"
        if not mapping.column:
            return (stripe, "unmapped")
        if not mapping.enabled:
            return (stripe, "disabled")
        return (stripe,)

    def _text_rule_row_tags(self, row_pos: int, rule: TextReplaceRule) -> tuple:
        base_tag = "manual" if rule.source == "manual" else ("odd" if row_pos % 2 == 0 else "even")
        if rule.enabled and rule.column and rule.match_count == 0 and self.template_var.get().strip():
            return (base_tag, "zero_hit")
        if not rule.column:
            return (base_tag, "unmapped")
        if not rule.enabled:
            return (base_tag, "disabled")
        return (base_tag,)

    def _refresh_rules_tree(self, select_iid: Optional[str] = None) -> None:
        prev_iid = select_iid if select_iid is not None else self._selected_rule_iid
        for iid in self.mapping_tree.get_children():
            self.mapping_tree.delete(iid)

        row_pos = 0
        for mapping in self.mappings:
            iid = f"slot:{mapping.slot_id}"
            self.mapping_tree.insert(
                "",
                "end",
                iid=iid,
                values=self._mapping_row_values(row_pos + 1, mapping),
                tags=self._mapping_row_tags(row_pos, mapping),
            )
            row_pos += 1

        for r_idx, rule in enumerate(self.text_rules):
            iid = f"rule:{r_idx}"
            self.mapping_tree.insert(
                "",
                "end",
                iid=iid,
                values=self._text_rule_row_values(row_pos + 1, rule),
                tags=self._text_rule_row_tags(row_pos, rule),
            )
            row_pos += 1

        self._update_rules_summary()

        children = self.mapping_tree.get_children()
        if children:
            target = prev_iid if prev_iid in children else children[0]
            self.mapping_tree.selection_set(target)
            self.mapping_tree.focus(target)
            self._load_iid_into_editor(target)
        else:
            self._selected_rule_iid = None
            self._set_editor_state(mode="disabled")

    def _update_rules_summary(self) -> None:
        total_slots = len(self.mappings)
        active_slots = sum(1 for m in self.mappings if m.enabled and m.column)
        total_text = len(self.text_rules)
        active_text = sum(1 for r in self.text_rules if r.enabled and r.find_text and r.column)
        manual_cnt = sum(1 for r in self.text_rules if r.source == "manual")
        zero_hit_cnt = sum(
            1
            for r in self.text_rules
            if r.enabled and r.find_text and r.column and r.match_count == 0
        )

        total_all = total_slots + total_text
        active_all = active_slots + active_text
        if total_all == 0:
            self.mapping_summary_var.set("当前暂无替换规则（可切换识别模式或点击“+ 新增手动替换规则”）")
            return

        parts = [f"共 {total_all} 条规则", f"已启用 {active_all} 条"]
        if total_slots:
            parts.append(f"高亮 {total_slots}")
        if total_text - manual_cnt > 0:
            parts.append(f"自动文本 {total_text - manual_cnt}")
        if manual_cnt:
            parts.append(f"手动 {manual_cnt}")
        if zero_hit_cnt and self.template_var.get().strip():
            parts.append(f"⚠ {zero_hit_cnt} 条未命中")
        self.mapping_summary_var.set(" | ".join(parts))

    def _set_editor_state(self, mode: str) -> None:
        """mode: 'disabled' | 'slot' | 'rule'"""
        if mode == "disabled":
            self.edit_enabled_chk.configure(state="disabled")
            self.edit_find_text_entry.configure(state="disabled")
            self.edit_column_combo.configure(state="disabled")
            self.edit_format_combo.configure(state="disabled")
            self.edit_prefix_entry.configure(state="disabled")
            self.edit_suffix_entry.configure(state="disabled")
            self._loading_editor = True
            try:
                self.edit_enabled_var.set(False)
                self.edit_find_text_var.set("")
                self.edit_column_var.set(UNMAPPED_HIGHLIGHT_LABEL)
                self.edit_format_var.set(FORMAT_OPTIONS["text"])
                self.edit_prefix_var.set("")
                self.edit_suffix_var.set("")
                self.edit_preview_var.set("—")
            finally:
                self._loading_editor = False
            return

        headers = self.dataset.headers if self.dataset else []
        self.edit_enabled_chk.configure(state="normal")
        self.edit_column_combo.configure(state="readonly")
        self.edit_format_combo.configure(state="readonly")
        self.edit_prefix_entry.configure(state="normal")
        self.edit_suffix_entry.configure(state="normal")

        if mode == "slot":
            self.edit_find_text_entry.configure(state="readonly")
            self.edit_column_combo["values"] = [UNMAPPED_HIGHLIGHT_LABEL] + headers
        else:
            self.edit_find_text_entry.configure(state="normal")
            self.edit_column_combo["values"] = [UNMAPPED_TEXT_LABEL] + headers

    def _on_rule_select(self, _event: object = None) -> None:
        sel = self.mapping_tree.selection()
        if not sel:
            self._selected_rule_iid = None
            self._set_editor_state(mode="disabled")
            return
        self._load_iid_into_editor(sel[0])

    def _load_iid_into_editor(self, iid: str) -> None:
        kind, idx = self._parse_rule_iid(iid)
        self._selected_rule_iid = iid

        if kind == "slot":
            mapping = self._get_slot_mapping_by_id(idx)
            if mapping is None:
                self._selected_rule_iid = None
                self._set_editor_state(mode="disabled")
                return
            self._set_editor_state(mode="slot")
            self._loading_editor = True
            try:
                self.edit_enabled_var.set(mapping.enabled)
                self.edit_find_text_var.set(mapping.original_text)
                self.edit_column_var.set(
                    mapping.column if mapping.column else UNMAPPED_HIGHLIGHT_LABEL
                )
                self.edit_format_var.set(
                    FORMAT_OPTIONS.get(mapping.fmt, FORMAT_OPTIONS["text"])
                )
                self.edit_prefix_var.set(mapping.prefix)
                self.edit_suffix_var.set(mapping.suffix)
            finally:
                self._loading_editor = False
            self._update_editor_preview()
            return

        if kind == "rule" and 0 <= idx < len(self.text_rules):
            rule = self.text_rules[idx]
            self._set_editor_state(mode="rule")
            self._loading_editor = True
            try:
                self.edit_enabled_var.set(rule.enabled)
                self.edit_find_text_var.set(rule.find_text)
                self.edit_column_var.set(
                    rule.column if rule.column else UNMAPPED_TEXT_LABEL
                )
                self.edit_format_var.set(
                    FORMAT_OPTIONS.get(rule.fmt, FORMAT_OPTIONS["text"])
                )
                self.edit_prefix_var.set(rule.prefix)
                self.edit_suffix_var.set(rule.suffix)
            finally:
                self._loading_editor = False
            self._update_editor_preview()
            return

        self._selected_rule_iid = None
        self._set_editor_state(mode="disabled")

    def _on_editor_column_changed(self, *_: object) -> None:
        if self._loading_editor or self._selected_rule_iid is None:
            return
        col = self.edit_column_var.get()
        is_empty = col in (UNMAPPED_HIGHLIGHT_LABEL, UNMAPPED_TEXT_LABEL, "")
        self._loading_editor = True
        try:
            self.edit_enabled_var.set(not is_empty)
        finally:
            self._loading_editor = False
        self._on_editor_changed()

    def _on_editor_changed(self, *_: object) -> None:
        if self._loading_editor or self._selected_rule_iid is None:
            return
        iid = self._selected_rule_iid
        if not self.mapping_tree.exists(iid):
            return

        kind, idx = self._parse_rule_iid(iid)
        col_val = self.edit_column_var.get()
        fmt_code = FORMAT_LABELS_TO_CODE.get(self.edit_format_var.get(), "text")
        row_pos = self.mapping_tree.index(iid)

        if kind == "slot":
            mapping = self._get_slot_mapping_by_id(idx)
            if mapping is None:
                return
            mapping.column = "" if col_val == UNMAPPED_HIGHLIGHT_LABEL else col_val
            mapping.enabled = bool(self.edit_enabled_var.get() and mapping.column)
            mapping.fmt = fmt_code
            mapping.prefix = self.edit_prefix_var.get()
            mapping.suffix = self.edit_suffix_var.get()
            self.mapping_tree.item(
                iid,
                values=self._mapping_row_values(row_pos + 1, mapping),
                tags=self._mapping_row_tags(row_pos, mapping),
            )
        elif kind == "rule" and 0 <= idx < len(self.text_rules):
            rule = self.text_rules[idx]
            rule.find_text = self.edit_find_text_var.get()
            rule.column = "" if col_val == UNMAPPED_TEXT_LABEL else col_val
            rule.enabled = bool(self.edit_enabled_var.get() and rule.column)
            rule.fmt = fmt_code
            rule.prefix = self.edit_prefix_var.get()
            rule.suffix = self.edit_suffix_var.get()
            self.mapping_tree.item(
                iid,
                values=self._text_rule_row_values(row_pos + 1, rule),
                tags=self._text_rule_row_tags(row_pos, rule),
            )

        self._update_rules_summary()
        self._update_editor_preview()

    def _on_editor_find_text_commit(self, _event: object = None) -> None:
        """在底部快捷编辑区改完查找文本后，立即重算该条规则的模板命中次数。"""
        if self._selected_rule_iid is None:
            return
        kind, idx = self._parse_rule_iid(self._selected_rule_iid)
        if kind != "rule" or not (0 <= idx < len(self.text_rules)):
            return
        tpl_path = self.template_var.get().strip()
        if not tpl_path or not Path(tpl_path).is_file():
            return
        try:
            rule = self.text_rules[idx]
            count_text_rule_matches(tpl_path, [rule])
            iid = self._selected_rule_iid
            if self.mapping_tree.exists(iid):
                row_pos = self.mapping_tree.index(iid)
                self.mapping_tree.item(
                    iid,
                    values=self._text_rule_row_values(row_pos + 1, rule),
                    tags=self._text_rule_row_tags(row_pos, rule),
                )
            self._update_rules_summary()
        except Exception:
            pass

    def _update_editor_preview(self) -> None:
        if self._selected_rule_iid is None:
            self.edit_preview_var.set("—")
            return
        kind, idx = self._parse_rule_iid(self._selected_rule_iid)
        sample_row = self._get_first_effective_row() or (
            self.dataset.rows[0] if self.dataset and self.dataset.rows else None
        )

        if kind == "slot":
            mapping = self._get_slot_mapping_by_id(idx)
            if mapping is None:
                self.edit_preview_var.set("—")
                return
            if not mapping.enabled or not mapping.column:
                self.edit_preview_var.set(f"{_truncate_text(mapping.original_text, 28)}（仅去高亮）")
                return
            if sample_row is None:
                self.edit_preview_var.set(f"{mapping.prefix}<{mapping.column}>{mapping.suffix}")
                return
            val = format_value(sample_row.values.get(mapping.column), mapping.fmt)
            self.edit_preview_var.set(_truncate_text(f"{mapping.prefix}{val}{mapping.suffix}", 38))
            return

        if kind == "rule" and 0 <= idx < len(self.text_rules):
            rule = self.text_rules[idx]
            if not rule.enabled or not rule.column:
                self.edit_preview_var.set("（未启用替换）")
                return
            if sample_row is None:
                self.edit_preview_var.set(f"{rule.prefix}<{rule.column}>{rule.suffix}")
                return
            val = format_value(sample_row.values.get(rule.column), rule.fmt)
            self.edit_preview_var.set(_truncate_text(f"{rule.prefix}{val}{rule.suffix}", 38))
            return

        self.edit_preview_var.set("—")

    def add_text_rule(
        self, rule: TextReplaceRule, refresh_matches: bool = True
    ) -> None:
        """添加一条文本/手动替换规则并刷新统一规则表。"""
        tpl_path = self.template_var.get().strip()
        if refresh_matches and tpl_path and Path(tpl_path).is_file():
            try:
                count_text_rule_matches(tpl_path, [rule])
            except Exception:
                pass
        self.text_rules.append(rule)
        new_iid = f"rule:{len(self.text_rules) - 1}"
        self._refresh_rules_tree(select_iid=new_iid)
        self._append_log(
            f"已添加{RULE_SOURCE_LABELS.get(rule.source, '手动指定')}规则："
            f"「{rule.find_text}」→「{rule.column or '未指定列'}」（命中 {rule.match_count} 处）。"
        )

    def _open_add_manual_rule_dialog(self) -> None:
        headers = self.dataset.headers if self.dataset else []
        snippets = self._get_template_snippets()
        sample_row = self._get_first_effective_row() or (
            self.dataset.rows[0] if self.dataset and self.dataset.rows else None
        )
        dialog = TextRuleEditDialog(
            self.root,
            headers=headers,
            snippets=snippets,
            rule=None,
            sample_row=sample_row,
            docx_path=self.template_var.get().strip(),
        )
        self.root.wait_window(dialog)
        if dialog.result is not None:
            self.add_text_rule(dialog.result, refresh_matches=True)

    def _open_selected_rule_dialog(self) -> None:
        sel = self.mapping_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在表格中选择一条替换规则。", parent=self.root)
            return
        iid = sel[0]
        kind, idx = self._parse_rule_iid(iid)
        headers = self.dataset.headers if self.dataset else []
        sample_row = self._get_first_effective_row() or (
            self.dataset.rows[0] if self.dataset and self.dataset.rows else None
        )

        if kind == "slot":
            mapping = self._get_slot_mapping_by_id(idx)
            if mapping is None:
                return
            dialog = MappingEditDialog(self.root, mapping, headers, sample_row=sample_row)
            self.root.wait_window(dialog)
            if dialog.result is not None:
                for pos, m in enumerate(self.mappings):
                    if m.slot_id == dialog.result.slot_id:
                        self.mappings[pos] = dialog.result
                        break
                self._refresh_rules_tree(select_iid=iid)
            return

        if kind == "rule" and 0 <= idx < len(self.text_rules):
            rule = self.text_rules[idx]
            snippets = self._get_template_snippets()
            dialog = TextRuleEditDialog(
                self.root,
                headers=headers,
                snippets=snippets,
                rule=rule,
                sample_row=sample_row,
                docx_path=self.template_var.get().strip(),
            )
            self.root.wait_window(dialog)
            if dialog.result is not None:
                self.text_rules[idx] = dialog.result
                self._refresh_rules_tree(select_iid=iid)

    def _delete_selected_rule(self) -> None:
        sel = self.mapping_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在表格中选择要删除的规则。", parent=self.root)
            return
        iid = sel[0]
        kind, idx = self._parse_rule_iid(iid)
        if kind == "slot":
            messagebox.showinfo(
                "提示",
                "黄色高亮槽位来自模板本身，不支持直接删除。\n"
                "若无需替换该处，请取消勾选「启用替换」，生成时将仅清除其黄色高亮。",
                parent=self.root,
            )
            return
        if kind == "rule" and 0 <= idx < len(self.text_rules):
            removed = self.text_rules.pop(idx)
            self._selected_rule_iid = None
            self._refresh_rules_tree()
            self._append_log(f"已删除替换规则：「{removed.find_text}」。")

    def refresh_text_rule_matches(self, show_feedback: bool = False) -> bool:
        """调用 count_text_rule_matches 实时核对所有文本/手动规则的模板命中次数。"""
        tpl_path = self.template_var.get().strip()
        if not tpl_path or not Path(tpl_path).is_file():
            if show_feedback:
                messagebox.showwarning("提示", "请先选择有效的 Word 模板文件。", parent=self.root)
            return False
        if not self.text_rules:
            if show_feedback:
                messagebox.showinfo(
                    "命中检查", "当前没有文本/手动替换规则需要检查。", parent=self.root
                )
            return True
        try:
            count_text_rule_matches(tpl_path, self.text_rules)
        except Exception as exc:
            if show_feedback:
                messagebox.showerror("刷新命中检查失败", str(exc), parent=self.root)
            self._append_log(f"[错误] 刷新命中检查失败：{exc}")
            return False

        self._refresh_rules_tree(select_iid=self._selected_rule_iid)
        zero_rules = [r for r in self.text_rules if r.match_count == 0]
        total_hits = sum(r.match_count for r in self.text_rules)
        self._append_log(
            f"命中检查完成：共核对 {len(self.text_rules)} 条文本规则，总命中 {total_hits} 处"
            + (f"，其中 {len(zero_rules)} 条命中 0 处。" if zero_rules else "，全部有效命中。")
        )
        if show_feedback:
            if zero_rules:
                names = "\n".join(f"• {r.find_text}" for r in zero_rules[:8])
                messagebox.showwarning(
                    "发现未命中规则",
                    f"共检查 {len(self.text_rules)} 条文本规则，以下 {len(zero_rules)} 条在当前模板中命中 0 处：\n\n"
                    f"{names}\n\n建议双击编辑并使用「从模板选词」核对准确文字。",
                    parent=self.root,
                )
            else:
                messagebox.showinfo(
                    "命中检查通过",
                    f"全部 {len(self.text_rules)} 条文本规则均有效命中模板（总计 {total_hits} 处）。",
                    parent=self.root,
                )
        return True

    def save_profile_to_path(self, path: str) -> None:
        """将当前映射、文本/手动规则与生成选项保存为 v2/v3 兼容 JSON 配置方案。"""
        header_row = self._get_header_row()
        options = {
            "detect_mode": self._get_detect_mode_code(),
            "sample_row_number": self._get_selected_sample_row_number(),
            "filename_pattern": self.filename_pattern_var.get().strip(),
            "group_by_column": self._get_group_by_column(),
            "merge_group_columns": self._get_merge_group_columns(),
            "skip_hidden_rows": bool(self.skip_hidden_var.get()),
            "remove_highlights": bool(self.remove_highlights_var.get()),
            "overwrite": bool(self.overwrite_var.get()),
            "export_merged_print_docx": bool(self.export_merged_print_var.get()),
            "export_pdf": bool(self.export_pdf_var.get()),
            "export_ledger": bool(self.export_ledger_var.get()),
            "sheet_name": self.sheet_var.get(),
            "header_row": header_row,
        }
        save_profile(path, self.mappings, options=options, text_rules=self.text_rules)

    def load_profile_from_path(self, path: str, show_errors: bool = True) -> bool:
        """加载 v1/v2 JSON 配置方案并套用到当前模板与清单。"""
        try:
            profile = load_profile(path)
            tpl_path = self.template_var.get().strip()
            has_tpl = bool(tpl_path and Path(tpl_path).is_file())
            headers = self.dataset.headers if self.dataset else []
            options = profile.get("options") or {}

            # 恢复识别模式与样本行（不触发二次自动扫描覆盖配置）
            prof_mode = str(options.get("detect_mode") or "")
            if prof_mode in DETECTION_MODES:
                self.set_detect_mode(prof_mode, rescan=False, show_errors=False)
            if "sample_row_number" in options:
                raw_sample = options.get("sample_row_number")
                self.set_sample_row(
                    int(raw_sample) if raw_sample is not None else None,
                    rescan=False,
                    show_errors=False,
                )

            # 如配置包含高亮映射且当前尚未扫描槽位，自动补扫
            prof_mappings: List[FieldMapping] = list(profile.get("mappings") or [])
            if prof_mappings and has_tpl and not self.slots:
                self.slots = scan_docx_highlights(tpl_path)

            if self.slots and prof_mappings:
                self.mappings = apply_profile_to_slots(
                    self.slots, prof_mappings, headers
                )
            elif not prof_mappings:
                self.mappings = []
            else:
                self.mappings = prof_mappings

            prof_text_rules: List[TextReplaceRule] = list(profile.get("text_rules") or [])
            self.text_rules = apply_profile_to_text_rules(
                prof_text_rules,
                headers,
                docx_path=tpl_path if has_tpl else None,
            )

            if options.get("filename_pattern"):
                self._apply_filename_pattern_to_ui(str(options["filename_pattern"]))
            grp = str(options.get("group_by_column") or "")
            if grp and grp in headers:
                self.group_by_var.set(grp)
            else:
                self.group_by_var.set(NO_GROUP_LABEL)
            if "skip_hidden_rows" in options:
                self.skip_hidden_var.set(bool(options["skip_hidden_rows"]))
            if "remove_highlights" in options:
                self.remove_highlights_var.set(bool(options["remove_highlights"]))
            if "overwrite" in options:
                self.overwrite_var.set(bool(options["overwrite"]))

            if "merge_group_columns" in options:
                raw_merge = [
                    str(c).strip()
                    for c in (options.get("merge_group_columns") or [])
                    if str(c).strip()
                ]
                valid_merge = [c for c in raw_merge if not headers or c in headers]
                if valid_merge:
                    self.merge_enabled_var.set(True)
                    self.merge_col1_var.set(valid_merge[0])
                    self.merge_col2_var.set(
                        valid_merge[1] if len(valid_merge) >= 2 else NO_MERGE_COL2_LABEL
                    )
                    self._merge_cols_user_edited = True
                else:
                    self.merge_enabled_var.set(False)
                self._sync_merge_combos_state()

            if "export_merged_print_docx" in options:
                self.export_merged_print_var.set(bool(options["export_merged_print_docx"]))
            if "export_pdf" in options:
                self.export_pdf_var.set(bool(options["export_pdf"]))
            if "export_ledger" in options:
                self.export_ledger_var.set(bool(options["export_ledger"]))

            self._refresh_rules_tree()
            self._update_preview_stats()
            self._update_filename_preview()
            self.status_var.set("已应用配置方案")
            self._append_log(
                f"已加载配置方案（v{profile.get('version', 1)}）："
                f"高亮映射 {len(self.mappings)} 条，文本/手动规则 {len(self.text_rules)} 条 -> {path}"
            )
            return True
        except Exception as exc:
            if show_errors:
                messagebox.showerror("加载配置方案失败", str(exc), parent=self.root)
            self._append_log(f"[错误] 加载配置方案失败：{exc}")
            return False

    def _save_profile_dialog(self) -> None:
        if not self.mappings and not self.text_rules:
            messagebox.showwarning("无法保存", "当前没有可保存的替换规则。", parent=self.root)
            return
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="保存替换规则配置方案",
            defaultextension=".json",
            filetypes=[("JSON 配置方案", "*.json"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            self.save_profile_to_path(path)
            self.status_var.set("配置方案已保存")
            self._append_log(f"配置方案已保存至：{path}")
            messagebox.showinfo("保存成功", f"配置方案已保存：\n{path}", parent=self.root)
        except Exception as exc:
            messagebox.showerror("保存配置方案失败", str(exc), parent=self.root)

    def _load_profile_dialog(self) -> None:
        path = filedialog.askopenfilename(
            parent=self.root,
            title="加载替换规则配置方案",
            filetypes=[("JSON 配置方案", "*.json"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.load_profile_from_path(path, show_errors=True)

    # ------------------------------------------------------------------
    # 标签页 2：清单数据预览与勾选
    # ------------------------------------------------------------------
    def _refresh_preview_tree(self) -> None:
        for iid in self.preview_tree.get_children():
            self.preview_tree.delete(iid)

        if self.dataset is None:
            return

        data_col_ids = [f"col_{i}" for i in range(len(self.dataset.headers))]
        self._preview_col_ids = data_col_ids
        all_cols = ["_check", "_row", "_visible"] + data_col_ids
        self.preview_tree.configure(columns=all_cols)

        self.preview_tree.heading("_check", text="勾选", anchor="center")
        self.preview_tree.heading("_row", text="行号", anchor="center")
        self.preview_tree.heading("_visible", text="状态", anchor="center")
        self.preview_tree.column("_check", width=48, minwidth=44, anchor="center", stretch=False)
        self.preview_tree.column("_row", width=52, minwidth=44, anchor="center", stretch=False)
        self.preview_tree.column("_visible", width=56, minwidth=48, anchor="center", stretch=False)

        for col_id, header in zip(data_col_ids, self.dataset.headers):
            col_width = min(max(len(header) * 14 + 32, 100), 220)
            self.preview_tree.heading(col_id, text=header, anchor="w")
            self.preview_tree.column(col_id, width=col_width, minwidth=70, anchor="w", stretch=False)

        for idx, row in enumerate(self.dataset.rows):
            checked = row.row_number in self.selected_row_numbers
            mark = CHECKED_MARK if checked else UNCHECKED_MARK
            vis_text = "隐藏" if row.hidden else "可见"
            values = [mark, row.row_number, vis_text] + [
                row.display_values.get(h, "") for h in self.dataset.headers
            ]
            tag_prefix = "hidden" if row.hidden else "visible"
            tag_stripe = "odd" if idx % 2 == 0 else "even"
            self.preview_tree.insert(
                "",
                "end",
                iid=str(row.row_number),
                values=values,
                tags=(f"{tag_prefix}_{tag_stripe}",),
            )

    def _on_preview_click(self, event: tk.Event) -> None:
        if self.dataset is None:
            return
        region = self.preview_tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return
        iid = self.preview_tree.identify_row(event.y)
        if not iid:
            return
        row_num = int(iid)
        if row_num in self.selected_row_numbers:
            self.selected_row_numbers.remove(row_num)
            new_mark = UNCHECKED_MARK
        else:
            self.selected_row_numbers.add(row_num)
            new_mark = CHECKED_MARK
        self.preview_tree.set(iid, "_check", new_mark)
        self._update_preview_stats()
        self._update_filename_preview()
        self._refresh_rules_tree(select_iid=self._selected_rule_iid)

    def _select_all_rows(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers = {r.row_number for r in self.dataset.rows}
        self._sync_preview_checkmarks()

    def _select_visible_rows(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers = {
            r.row_number for r in self.dataset.rows if not r.hidden
        }
        self._sync_preview_checkmarks()

    def _deselect_all_rows(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers = set()
        self._sync_preview_checkmarks()

    def _sync_preview_checkmarks(self) -> None:
        for iid in self.preview_tree.get_children():
            mark = CHECKED_MARK if int(iid) in self.selected_row_numbers else UNCHECKED_MARK
            self.preview_tree.set(iid, "_check", mark)
        self._update_preview_stats()
        self._update_filename_preview()
        self._update_editor_preview()

    def _get_effective_rows(self) -> List[ExcelRow]:
        if self.dataset is None:
            return []
        skip_hidden = bool(self.skip_hidden_var.get())
        return [
            r
            for r in self.dataset.rows
            if r.row_number in self.selected_row_numbers
            and (not skip_hidden or not r.hidden)
        ]

    def _get_first_effective_row(self) -> Optional[ExcelRow]:
        rows = self._get_effective_rows()
        return rows[0] if rows else None

    def _update_preview_stats(self) -> None:
        if self.dataset is None:
            self.preview_stats_var.set("尚未加载 Excel 清单")
            return
        total = len(self.dataset.rows)
        visible = self.dataset.visible_count
        hidden = self.dataset.hidden_count
        checked = len(self.selected_row_numbers)
        base = f"共 {total} 行 | 可见 {visible} 行 | 隐藏 {hidden} 行 | 已勾选 {checked} 行"
        merge_cols = self._get_merge_group_columns()
        if merge_cols:
            doc_cnt = len(self._get_effective_row_groups())
            if self.skip_hidden_var.get():
                base += f"（跳过隐藏+合并后预计生成 {doc_cnt} 份）"
            else:
                base += f"（多行合并后预计生成 {doc_cnt} 份）"
        elif self.skip_hidden_var.get():
            effective = len(self._get_effective_rows())
            base += f"（跳过隐藏行，预计生成 {effective} 份）"
        self.preview_stats_var.set(base)

    # ------------------------------------------------------------------
    # 区域三：输出选项、实时预览与后台批量生成
    # ------------------------------------------------------------------
    def _get_group_by_column(self) -> str:
        val = self.group_by_var.get().strip()
        return "" if (not val or val == NO_GROUP_LABEL) else val

    def _suggest_default_merge_columns(
        self, headers: Sequence[str]
    ) -> Tuple[str, str]:
        if not headers:
            return "", NO_MERGE_COL2_LABEL
        col1 = ""
        if "单位名称-最新名称" in headers:
            col1 = "单位名称-最新名称"
        else:
            col1 = next(
                (h for h in headers if any(k in h for k in ("单位", "公司", "名称", "客户"))),
                headers[0],
            )
        col2 = NO_MERGE_COL2_LABEL
        if "函证抬头" in headers and "函证抬头" != col1:
            col2 = "函证抬头"
        else:
            cand2 = next(
                (
                    h
                    for h in headers
                    if h != col1 and any(k in h for k in ("抬头", "收件", "银行"))
                ),
                None,
            )
            if cand2:
                col2 = cand2
        return col1, col2

    def _sync_merge_combos_state(self) -> None:
        state = "readonly" if self.merge_enabled_var.get() else "disabled"
        self.merge_col1_combo.configure(state=state)
        self.merge_col2_combo.configure(state=state)

    def _get_merge_group_columns(self) -> List[str]:
        if not self.merge_enabled_var.get():
            return []
        cols: List[str] = []
        c1 = self.merge_col1_var.get().strip()
        if c1:
            cols.append(c1)
        c2 = self.merge_col2_var.get().strip()
        if c2 and c2 != NO_MERGE_COL2_LABEL and c2 not in cols:
            cols.append(c2)
        return cols

    def _get_effective_row_groups(self) -> List[List[ExcelRow]]:
        return _group_rows_for_preview(
            self._get_effective_rows(), self._get_merge_group_columns()
        )

    def _on_merge_combo_selected(self) -> None:
        self._merge_cols_user_edited = True
        self._on_merge_option_changed()

    def _on_merge_option_changed(self) -> None:
        if self.merge_enabled_var.get() and self.dataset and self.dataset.headers:
            default_m1, default_m2 = self._suggest_default_merge_columns(
                self.dataset.headers
            )
            if self.merge_col1_var.get() not in self.dataset.headers:
                self.merge_col1_var.set(default_m1)
            valid_c2 = [NO_MERGE_COL2_LABEL] + list(self.dataset.headers)
            if self.merge_col2_var.get() not in valid_c2:
                self.merge_col2_var.set(default_m2)
        self._sync_merge_combos_state()
        self._update_preview_stats()
        self._update_filename_preview()

    def _toggle_custom_filename_row(self) -> None:
        if self.custom_filename_mode_var.get():
            self.custom_filename_frame.grid(
                row=1, column=1, columnspan=2, sticky="ew", padx=(6, 0), pady=(1, 2)
            )
            self.name_col1_combo.configure(state="disabled")
            self.name_sep_combo.configure(state="disabled")
            self.name_col2_combo.configure(state="disabled")
        else:
            self.custom_filename_frame.grid_forget()
            self.name_col1_combo.configure(state="readonly")
            self.name_sep_combo.configure(state="readonly")
            self.name_col2_combo.configure(state="readonly")
            self._on_simple_naming_changed()

    def _on_simple_naming_changed(self) -> None:
        if self._syncing_filename_controls or self.custom_filename_mode_var.get():
            return
        col1 = self.name_col1_var.get().strip()
        col2 = self.name_col2_var.get().strip()
        sep = FILENAME_SEPARATORS.get(self.name_sep_var.get(), "_")

        if col2 == NO_SECOND_NAME_COL_LABEL or not col2:
            self.name_sep_combo.configure(state="disabled")
            pattern = f"{{{col1}}}" if col1 else f"{{{ROW_NUMBER_TOKEN}}}"
        else:
            self.name_sep_combo.configure(state="readonly")
            pattern = f"{{{col1}}}{sep}{{{col2}}}" if col1 else f"{{{col2}}}"

        self._syncing_filename_controls = True
        try:
            self.filename_pattern_var.set(pattern)
        finally:
            self._syncing_filename_controls = False
        self._update_filename_preview()

    def _apply_filename_pattern_to_ui(self, pattern: str) -> None:
        """将模式字符串反向同步到直观双下拉命名控件（复杂模式自动切到自定义模式）。"""
        import re as _re

        pat = (pattern or "").strip()
        self._syncing_filename_controls = True
        try:
            self.filename_pattern_var.set(pat)
            col1_vals = list(self.name_col1_combo["values"])
            col2_vals = list(self.name_col2_combo["values"])

            m2 = _re.fullmatch(r"\{([^{}]+)\}([_ \-]?)\{([^{}]+)\}", pat)
            m1 = _re.fullmatch(r"\{([^{}]+)\}", pat)
            if m2 and m2.group(1) in col1_vals and m2.group(3) in col2_vals:
                self.name_col1_var.set(m2.group(1))
                self.name_sep_var.set(FILENAME_SEP_VALUE_TO_LABEL.get(m2.group(2), "下划线 _"))
                self.name_col2_var.set(m2.group(3))
                self.custom_filename_mode_var.set(False)
                self.custom_filename_frame.grid_forget()
                self.name_col1_combo.configure(state="readonly")
                self.name_sep_combo.configure(state="readonly")
                self.name_col2_combo.configure(state="readonly")
            elif m1 and m1.group(1) in col1_vals:
                self.name_col1_var.set(m1.group(1))
                self.name_col2_var.set(NO_SECOND_NAME_COL_LABEL)
                self.custom_filename_mode_var.set(False)
                self.custom_filename_frame.grid_forget()
                self.name_col1_combo.configure(state="readonly")
                self.name_sep_combo.configure(state="disabled")
                self.name_col2_combo.configure(state="readonly")
            elif pat:
                self.custom_filename_mode_var.set(True)
                self.custom_filename_frame.grid(
                    row=1, column=1, columnspan=2, sticky="ew", padx=(6, 0), pady=(1, 2)
                )
                self.name_col1_combo.configure(state="disabled")
                self.name_sep_combo.configure(state="disabled")
                self.name_col2_combo.configure(state="disabled")
        finally:
            self._syncing_filename_controls = False
        self._update_filename_preview()

    def _on_output_option_changed(self) -> None:
        self._update_preview_stats()
        self._update_filename_preview()
        self._update_editor_preview()

    def _update_filename_preview(self) -> None:
        groups = self._get_effective_row_groups()
        if not groups:
            self.filename_preview_var.set("（当前无待生成的数据行）")
            return
        first_group = groups[0]
        first_row = first_group[0]
        filename = render_filename(self.filename_pattern_var.get(), first_row)
        grp_col = self._get_group_by_column()
        if grp_col:
            grp_val = first_row.display_values.get(grp_col, "")
            grp_name = sanitize_path_component(grp_val) or "未分组"
            sep = "\\" if sys.platform == "win32" else "/"
            rendered_target = f"{grp_name}{sep}{filename}"
        else:
            rendered_target = filename

        if self._get_merge_group_columns():
            self.filename_preview_var.set(
                f"{rendered_target}  （预计生成 {len(groups)} 份；首份合并 {len(first_group)} 条明细，起始第 {first_row.row_number} 行）"
            )
        else:
            self.filename_preview_var.set(
                f"{rendered_target}  （第 {first_row.row_number} 行）"
            )

    def build_generation_config(self) -> GenerationConfig:
        """根据当前界面状态构建 GenerationConfig 快照（含高亮/文本规则、一对多合并与导出增强）。"""
        return GenerationConfig(
            template_path=self.template_var.get().strip(),
            excel_path=self.excel_var.get().strip(),
            output_dir=self.output_var.get().strip(),
            mappings=[FieldMapping.from_dict(m.to_dict()) for m in self.mappings],
            text_rules=[TextReplaceRule.from_dict(r.to_dict()) for r in self.text_rules],
            sheet_name=self.sheet_var.get() or None,
            header_row=self._get_header_row(),
            filename_pattern=self.filename_pattern_var.get().strip(),
            group_by_column=self._get_group_by_column(),
            merge_group_columns=self._get_merge_group_columns(),
            skip_hidden_rows=bool(self.skip_hidden_var.get()),
            remove_highlights=bool(self.remove_highlights_var.get()),
            selected_row_numbers=set(self.selected_row_numbers),
            overwrite=bool(self.overwrite_var.get()),
            export_merged_print_docx=bool(self.export_merged_print_var.get()),
            export_pdf=bool(self.export_pdf_var.get()),
            export_ledger=bool(self.export_ledger_var.get()),
        )

    def _start_batch_generation(self) -> None:
        if self._is_generating:
            return

        tpl_path = self.template_var.get().strip()
        excel_path = self.excel_var.get().strip()
        out_dir = self.output_var.get().strip()

        if not tpl_path or not Path(tpl_path).is_file():
            messagebox.showerror(
                "无法生成", "请选择有效的 Word 模板文件（.docx）。", parent=self.root
            )
            return
        if not excel_path or not Path(excel_path).is_file():
            messagebox.showerror(
                "无法生成", "请选择有效的 Excel 清单文件（.xlsx）。", parent=self.root
            )
            return
        if not out_dir:
            messagebox.showerror("无法生成", "请指定输出文件夹。", parent=self.root)
            return

        try:
            config = self.build_generation_config()
        except ValueError as exc:
            messagebox.showerror("参数错误", str(exc), parent=self.root)
            return

        effective_rows = self._get_effective_rows()
        if not effective_rows:
            messagebox.showwarning(
                "没有可生成的行",
                "当前没有勾选任何可生成的数据行（请检查勾选状态或“跳过 Excel 筛选隐藏行”选项）。",
                parent=self.root,
            )
            return

        has_active_mappings = any(m.enabled and m.column for m in config.mappings)
        has_active_text_rules = any(
            r.enabled and r.find_text and r.column for r in config.text_rules
        )
        if not has_active_mappings and not has_active_text_rules:
            if not config.remove_highlights:
                messagebox.showwarning(
                    "未配置替换规则",
                    "当前未启用任何高亮映射或文本/手动替换规则，且未勾选“清除黄色高亮”。\n"
                    "请先启用自动识别，或点击「+ 新增手动替换规则」添加至少一条替换规则。",
                    parent=self.root,
                )
                return
            proceed = messagebox.askyesno(
                "确认继续",
                "当前没有任何启用的字段替换规则，生成的文件将仅保留模板原文并清除黄色高亮。\n是否继续生成？",
                parent=self.root,
            )
            if not proceed:
                return

        row_groups = self._get_effective_row_groups()
        planned_docs = len(row_groups)

        self._is_generating = True
        self.generate_btn.configure(state="disabled", text="正在生成...")
        self.rescan_btn.configure(state="disabled")
        self.progress_var.set(0.0)
        self.status_var.set(f"准备生成（共 {planned_docs} 份）...")
        extras: List[str] = []
        if config.merge_group_columns:
            extras.append(f"多行合并({'+'.join(config.merge_group_columns)})")
        if config.export_merged_print_docx:
            extras.append("合并打印总档")
        if config.export_pdf:
            extras.append("同步转PDF")
        if config.export_ledger:
            extras.append("发函控制清单")
        extra_str = f"；增强：{'、'.join(extras)}" if extras else ""
        self._append_log(
            f"开始批量生成：共 {planned_docs} 份文档（来源 {len(effective_rows)} 行，高亮映射 "
            f"{sum(1 for m in config.mappings if m.enabled and m.column)} 条 + 文本/手动规则 "
            f"{sum(1 for r in config.text_rules if r.enabled and r.find_text and r.column)} 条{extra_str}）-> {out_dir}"
        )

        def worker() -> None:
            try:
                summary = batch_generate(
                    config,
                    progress_callback=lambda idx, total, item: self._safe_after(
                        self._on_generation_progress, idx, total, item
                    ),
                )
                self._safe_after(self._on_generation_complete, summary)
            except Exception as exc:
                self._safe_after(self._on_generation_error, str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _safe_after(self, func: object, *args: object) -> None:
        try:
            if self.root.winfo_exists():
                self.root.after(0, func, *args)  # type: ignore[arg-type]
        except tk.TclError:
            pass

    def _on_generation_progress(
        self, idx: int, total: int, item: GenerationItemResult
    ) -> None:
        pct = (idx / total * 100.0) if total > 0 else 100.0
        self.progress_var.set(pct)
        self.status_var.set(f"正在生成 {idx}/{total}...")
        row_desc = (
            f"第 {item.row_number} 行等 {item.merged_count} 条明细"
            if item.merged_count > 1
            else f"第 {item.row_number} 行"
        )
        if item.status == "ok":
            name = Path(item.output_path).name if item.output_path else ""
            self._append_log(
                f"[{idx}/{total}] {row_desc} -> {name} "
                f"（替换 {item.replaced_slots} 处，去高亮 {item.removed_highlights} 处）"
            )
        else:
            self._append_log(
                f"[{idx}/{total}] {row_desc} 失败：{item.message}"
            )

    def _on_generation_complete(self, summary: GenerationSummary) -> None:
        self._is_generating = False
        self.generate_btn.configure(state="normal", text="开始批量生成")
        self.rescan_btn.configure(state="normal")
        self.progress_var.set(100.0 if summary.total > 0 else 0.0)
        self.status_var.set(
            f"完成：成功 {summary.succeeded} / 失败 {summary.failed}"
        )

        detail_lines: List[str] = [
            f"Word 文档：共 {summary.total} 份，成功 {summary.succeeded} 份"
            + (f"，失败 {summary.failed} 份" if summary.failed else "")
        ]
        if summary.merged_print_path:
            detail_lines.append(f"合并打印总档：{summary.merged_print_path}")
        if summary.pdf_succeeded > 0 or summary.pdf_failed > 0 or summary.pdf_error:
            if summary.pdf_succeeded > 0 and summary.pdf_failed == 0:
                engine = f"（{summary.pdf_engine}）" if summary.pdf_engine else ""
                detail_lines.append(
                    f"PDF 导出：成功 {summary.pdf_succeeded} 份{engine} -> {summary.pdf_dir}"
                )
            elif summary.pdf_succeeded > 0:
                detail_lines.append(
                    f"PDF 导出：成功 {summary.pdf_succeeded} 份，失败 {summary.pdf_failed} 份（{summary.pdf_error}）"
                )
            else:
                reason = summary.pdf_error or "本机未检测到可用的 Word / WPS COM 组件"
                detail_lines.append(f"PDF 导出：未生成（{reason}；已保留全部 Word 文档）")
        if summary.ledger_path:
            detail_lines.append(f"发函控制清单：{summary.ledger_path}")

        for line in detail_lines:
            self._append_log(f"[汇总] {line}")
        self._append_log(f"输出目录：{summary.output_dir}")

        dialog_body = "\n".join(detail_lines) + f"\n\n输出文件夹：\n{summary.output_dir}"
        if summary.failed == 0:
            messagebox.showinfo("批量生成完成", dialog_body, parent=self.root)
        else:
            messagebox.showwarning(
                "批量生成完成（部分失败）",
                dialog_body + "\n\n请查看下方日志了解失败原因。",
                parent=self.root,
            )

    def _on_generation_error(self, error_msg: str) -> None:
        self._is_generating = False
        self.generate_btn.configure(state="normal", text="开始批量生成")
        self.rescan_btn.configure(state="normal")
        self.status_var.set("生成出错")
        self._append_log(f"[错误] 批量生成中止：{error_msg}")
        messagebox.showerror("批量生成失败", error_msg, parent=self.root)

    def _open_output_dir(self) -> None:
        out_dir = self.output_var.get().strip()
        if not out_dir:
            messagebox.showinfo("提示", "请先设置输出文件夹。", parent=self.root)
            return
        try:
            _open_directory_in_explorer(out_dir)
        except Exception as exc:
            messagebox.showerror("无法打开文件夹", str(exc), parent=self.root)

    def _append_log(self, message: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        try:
            self.log_text.configure(state="normal")
            self.log_text.insert("end", f"[{ts}] {message}\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        except tk.TclError:
            pass


def main() -> None:
    enable_high_dpi_awareness()
    root = tk.Tk()
    BatchGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
