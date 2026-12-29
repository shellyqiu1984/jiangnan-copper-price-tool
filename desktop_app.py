"""Native Tkinter desktop application for 江南红本 copper-price comparison (no browser, no HTTP server)."""
from __future__ import annotations

import argparse
import json
import math
import queue
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk

from export_xlsx import build_export_bytes
from pricing_core import (
    APP_VERSION,
    EXCEL_EXTENSIONS,
    build_summary,
    detect_copper_in_text,
    detect_date_label,
    load_rules,
    parse_workbook,
)

APP_NAME = "江南红本 · 铜价单价对照"

PAPER = "#F4F0E8"
CARD = "#FFFDF9"
INK = "#1F2E2D"
INK_SOFT = "#43504D"
MUTED = "#7D7062"
LINE = "#E2D7C6"
LINE_STRONG = "#CFBDA6"
COPPER = "#B56535"
COPPER_DARK = "#8A4724"
COPPER_SOFT = "#F3E4D4"
COPPER_WASH = "#FAF1E7"
SAGE = "#3F6B5D"
SAGE_SOFT = "#E7F0EA"
RED = "#A94331"
RED_SOFT = "#FBEAE5"
AMBER = "#94601B"
AMBER_SOFT = "#FBF1DF"
PALETTE = ("#3F6B5D", "#4E8878", "#507182", "#B56535", "#C0913F", "#8A5C7A", "#A24C3E", "#6E7D4E")


def resource_path(*parts: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base.joinpath(*parts)


def external_rules_path() -> str | None:
    if getattr(sys, "frozen", False):
        candidate = Path(sys.executable).resolve().parent / "voltage_rules.json"
        if candidate.is_file():
            return str(candidate)
    return None


def _is_excel_file(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() in EXCEL_EXTENSIONS and not path.name.startswith("~$")


def collect_excel_files(path: str | Path) -> list[Path]:
    p = Path(path)
    if p.is_dir():
        try:
            return sorted((f for f in p.iterdir() if _is_excel_file(f)), key=lambda f: f.name.lower())
        except OSError:
            return []
    return [p] if _is_excel_file(p) else []


def collect_input_paths(paths: Iterable[str | Path]) -> list[Path]:
    result: list[Path] = []
    seen: set[str] = set()
    for raw in paths:
        for path in collect_excel_files(raw):
            try:
                key = str(path.resolve()).casefold()
            except OSError:
                key = str(path).casefold()
            if key in seen:
                continue
            seen.add(key)
            result.append(path)
    return result


def _to_num(value: Any) -> float | None:
    if value is None or value == "" or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def fmt_int(value: Any) -> str:
    number = _to_num(value)
    return "—" if number is None else f"{round(number):,}"


def fmt_signed_slope(value: Any) -> str:
    number = _to_num(value)
    if number is None:
        return "—"
    digits = 2 if abs(number) >= 10 else 3
    text = f"{number:,.{digits}f}"
    return f"+{text}" if number > 0 else text


def fmt_range(low: Any, high: Any) -> str:
    if _to_num(low) is None and _to_num(high) is None:
        return "—"
    return f"{fmt_int(low)} – {fmt_int(high)}"


def fmt_axis(value: float) -> str:
    if abs(value) >= 10000:
        return fmt_int(value)
    return f"{value:,.2f}".rstrip("0").rstrip(".")


def nice_ticks(low: float, high: float, count: int) -> list[float]:
    if not (math.isfinite(low) and math.isfinite(high)):
        return []
    if low == high:
        return [low]
    span = high - low
    raw = span / max(1, count)
    magnitude = 10 ** math.floor(math.log10(raw))
    normalized = raw / magnitude
    factor = 10 if normalized >= 7.5 else (5 if normalized >= 3.5 else (2 if normalized >= 1.5 else 1))
    step = factor * magnitude
    first = math.ceil(low / step) * step
    last = math.floor(high / step) * step
    ticks: list[float] = []
    value = first
    while value <= last + step * 1e-6:
        ticks.append(round(value, 10))
        value += step
    if len(ticks) < 2:
        return [low + span * 0.25, low + span * 0.5, low + span * 0.75]
    return ticks


def filter_items(items: Iterable[dict[str, Any]], voltage: str = "全部", query: str = "") -> list[dict[str, Any]]:
    result = list(items)
    if voltage != "全部":
        result = [item for item in result if item.get("voltage") == voltage]
    tokens = query.strip().lower().split()
    if tokens:
        filtered: list[dict[str, Any]] = []
        for item in result:
            haystack = f"{item.get('spec_text', '')} {item.get('model', '')} {item.get('spec', '')} {item.get('voltage', '')} {item.get('sheet', '')}".lower()
            if all(token in haystack for token in tokens):
                filtered.append(item)
        result = filtered
    return result


def order_quotes(quotes: Iterable[dict[str, Any]], quote_order: str = "copper") -> list[dict[str, Any]]:
    def copper_key(quote: dict[str, Any]):
        copper = _to_num(quote.get("copper_price"))
        return (1, 0.0) if copper is None else (0, copper)

    def date_key(quote: dict[str, Any]):
        date_sort = _to_num(quote.get("date_sort"))
        return 999999 if date_sort is None else date_sort

    result = list(quotes)
    if quote_order == "date":
        result.sort(key=lambda q: (date_key(q), copper_key(q), str(q.get("name", "")).casefold()))
    else:
        result.sort(key=lambda q: (copper_key(q), date_key(q), str(q.get("name", "")).casefold()))
    return result


def make_error_info(path: Path, error: str) -> dict[str, Any]:
    date_label, date_sort = detect_date_label(path.name)
    hit = detect_copper_in_text(path.stem)
    return {
        "name": path.name, "size": 0, "mtime": None, "date_label": date_label, "date_sort": date_sort,
        "copper_price": hit[0] if hit else None, "copper_source": "文件名" if hit else None, "copper_raw": hit[1] if hit else None,
        "status": "error", "error": f"读取失败：{error}", "warnings": [], "records": [], "sheet_stats": [],
        "valid_count": 0, "zero_count": 0, "missing_count": 0, "record_count": 0, "duration_ms": 0,
    }


def _shorten(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


class PricingApp:
    def __init__(self, root: tk.Tk, rules: dict[str, Any], initial_paths: Iterable[str | Path] | None = None):
        self.root = root
        self.rules = rules
        self.files: dict[str, dict[str, Any]] = {}
        self.summary: dict[str, Any] | None = None
        self._files_lock = threading.Lock()
        self._ui_queue: queue.Queue[tuple[Any, tuple[Any, ...]]] = queue.Queue()
        self.importing = False
        self.exporting = False
        self._closing = False
        self.voltage = "全部"
        self.query = ""
        self.quote_order = "copper"
        self.page = 1
        self.page_size = 16
        self.selected_id: str | None = None
        self.filtered_items: list[dict[str, Any]] = []
        self.filter_rows: dict[str, tuple[Any, ...]] = {}
        self.kpi_widgets: list[dict[str, Any]] = []
        self._refreshing_tree = False
        self._search_after: str | None = None
        self._placeholder = "搜索型号或规格"
        self._search_placeholder_active = True
        self._chart_points: list[dict[str, Any]] = []
        self._chart_stats: dict[str, Any] = {}
        self._init_fonts()
        self._init_window()
        self._init_style()
        self._build_ui()
        self._refresh_all()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(40, self._drain_ui_queue)
        initial = collect_input_paths(initial_paths or [])
        if initial:
            self.root.after(320, lambda: self._start_import(initial))

    # ------------------------------------------------------------------ fonts / window / style
    def _init_fonts(self) -> None:
        try:
            families = set(tkfont.families(self.root))
        except tk.TclError:
            families = set()
        base = "Microsoft YaHei UI" if "Microsoft YaHei UI" in families else ("Microsoft YaHei" if "Microsoft YaHei" in families else "Segoe UI")
        serif = "STZhongsong" if "STZhongsong" in families else ("SimSun" if "SimSun" in families else base)
        num = "Bahnschrift" if "Bahnschrift" in families else ("Segoe UI" if "Segoe UI" in families else base)
        self.serif_family = serif
        self.f_base = tkfont.Font(family=base, size=10)
        self.f_small = tkfont.Font(family=base, size=9)
        self.f_tiny = tkfont.Font(family=base, size=8)
        self.f_bold = tkfont.Font(family=base, size=10, weight="bold")
        self.f_small_bold = tkfont.Font(family=base, size=9, weight="bold")
        self.f_tiny_bold = tkfont.Font(family=base, size=8, weight="bold")
        self.f_section = tkfont.Font(family=base, size=11, weight="bold")
        self.f_brand = tkfont.Font(family=serif, size=15, weight="bold")
        self.f_eyebrow = tkfont.Font(family=base, size=8, weight="bold")
        self.f_workspace_title = tkfont.Font(family=serif, size=14, weight="bold")
        self.f_index = tkfont.Font(family=num, size=8, weight="bold")
        self.f_kpi = tkfont.Font(family=num, size=21, weight="bold")
        self.f_inspector_title = tkfont.Font(family=serif, size=15, weight="bold")
        self.f_slope = tkfont.Font(family=num, size=19, weight="bold")
        self.f_num_bold = tkfont.Font(family=num, size=10, weight="bold")
        self.f_num_small = tkfont.Font(family=num, size=8)
        self.f_dot = tkfont.Font(family=base, size=8)
        self.f_chart = tkfont.Font(family=num, size=8)
        self.f_chart_label = tkfont.Font(family=base, size=8)

    def _init_window(self) -> None:
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        screen_w, screen_h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        init_w = min(1440, max(1180, screen_w - 120))
        init_h = min(900, max(700, screen_h - 100))
        pos_x = max(0, (screen_w - init_w) // 2)
        pos_y = max(0, (screen_h - init_h) // 2 - 16)
        self.root.geometry(f"{init_w}x{init_h}+{pos_x}+{pos_y}")
        self.root.minsize(min(1180, init_w), 690)
        self.root.configure(bg=PAPER)
        try:
            icon = resource_path("assets", "app.ico")
            if icon.is_file():
                self.root.iconbitmap(default=str(icon))
        except Exception:
            pass

    def _init_style(self) -> None:
        self.style = ttk.Style(self.root)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass
        self.style.configure("Treeview", background=CARD, fieldbackground=CARD, foreground=INK, rowheight=27, font=self.f_base, borderwidth=0, relief="flat")
        self.style.configure("Treeview.Heading", background="#F4ECE1", foreground="#6D5C4B", font=self.f_small_bold, relief="flat", padding=(8, 9))
        self.style.map("Treeview.Heading", background=[("active", "#EADFCF")])
        self.style.map("Treeview", background=[("selected", "#F2E1CD")], foreground=[("selected", INK)])
        self.style.configure("Copper.Horizontal.TProgressbar", troughcolor="#EADFD0", background=COPPER, bordercolor="#EADFD0", lightcolor=COPPER, darkcolor=COPPER, thickness=6)
        self.style.configure("Vertical.TScrollbar", background="#D7C8B5", troughcolor="#F5EEE4", bordercolor="#F5EEE4", arrowcolor="#8C7B68", lightcolor="#D7C8B5", darkcolor="#D7C8B5")
        self.style.configure("Horizontal.TScrollbar", background="#D7C8B5", troughcolor="#F5EEE4", bordercolor="#F5EEE4", arrowcolor="#8C7B68", lightcolor="#D7C8B5", darkcolor="#D7C8B5")

    # ------------------------------------------------------------------ small UI helpers
    def _primary_button(self, parent: tk.Misc, text: str, command, **kw) -> tk.Button:
        options = dict(text=text, command=command, bg=COPPER, fg="#FFFDF9", activebackground=COPPER_DARK, activeforeground="#FFFDF9",
                       disabledforeground="#E3D3C3", relief="flat", bd=0, highlightthickness=0, cursor="hand2",
                       font=self.f_small_bold, padx=14, pady=7)
        options.update(kw)
        return tk.Button(parent, **options)

    def _secondary_button(self, parent: tk.Misc, text: str, command, **kw) -> tk.Button:
        options = dict(text=text, command=command, bg=CARD, fg=INK_SOFT, activebackground=COPPER_WASH, activeforeground=COPPER_DARK,
                       disabledforeground="#B9AEA0", relief="flat", bd=0, highlightthickness=1, highlightbackground=LINE_STRONG, highlightcolor=COPPER,
                       cursor="hand2", font=self.f_small, padx=12, pady=6)
        options.update(kw)
        return tk.Button(parent, **options)

    def _card(self, parent: tk.Misc) -> tuple[tk.Frame, tk.Frame]:
        outer = tk.Frame(parent, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        inner = tk.Frame(outer, bg=CARD)
        inner.pack(fill="both", expand=True, padx=13, pady=11)
        return outer, inner

    def _ui(self, callback, *args: Any) -> None:
        # Workers only enqueue; Tk callback scheduling happens on the main thread.
        if self._closing:
            return
        self._ui_queue.put((callback, args))

    def _drain_ui_queue(self) -> None:
        if self._closing:
            return
        for _ in range(100):
            try:
                callback, args = self._ui_queue.get_nowait()
            except queue.Empty:
                break
            self._safe_call(callback, *args)
        if not self._closing:
            try:
                self.root.after(40, self._drain_ui_queue)
            except tk.TclError:
                pass

    def _safe_call(self, callback, *args: Any) -> None:
        if self._closing:
            return
        try:
            callback(*args)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ layout
    def _build_ui(self) -> None:
        self._build_header()
        self._build_statusbar()
        body = tk.Frame(self.root, bg=PAPER)
        body.pack(side="top", fill="both", expand=True)
        body.grid_columnconfigure(0, weight=0)
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self._build_sidebar(body)
        main = tk.Frame(body, bg=PAPER)
        main.grid(row=0, column=1, sticky="nsew", padx=(8, 16), pady=(12, 12))
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)
        self._build_kpis(main)
        self._build_workspace(main)

    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=INK, height=62)
        header.pack(side="top", fill="x")
        header.pack_propagate(False)
        seal = tk.Label(header, text="红", bg=COPPER, fg="#FFF9F0", font=tkfont.Font(family=self.serif_family, size=20, weight="bold"), padx=10, pady=3)
        seal.pack(side="left", padx=(22, 12), pady=10)
        title_box = tk.Frame(header, bg=INK)
        title_box.pack(side="left")
        tk.Label(title_box, text="江南红本 · 本地报价分析", font=self.f_eyebrow, bg=INK, fg="#D9B998").pack(anchor="w")
        tk.Label(title_box, text="铜价单价对照", font=self.f_brand, bg=INK, fg="#FFFDF9").pack(anchor="w")
        tk.Label(header, text=f"纯桌面版 · v{APP_VERSION}", font=self.f_small, bg="#2C4341", fg="#D9C7B3", padx=12, pady=5).pack(side="right", padx=22)

    def _build_statusbar(self) -> None:
        bar = tk.Frame(self.root, bg="#ECE4D7", height=28)
        bar.pack(side="bottom", fill="x")
        bar.pack_propagate(False)
        self.status_var = tk.StringVar(value="就绪 · 尚未导入报价表")
        tk.Label(bar, textvariable=self.status_var, font=self.f_tiny, bg="#ECE4D7", fg=MUTED).pack(side="left", padx=20)
        tk.Label(bar, text="原始文件只读 · 数据仅保存在内存中", font=self.f_tiny, bg="#ECE4D7", fg="#938473").pack(side="right", padx=20)

    def _build_sidebar(self, body: tk.Frame) -> None:
        self.sidebar_outer = tk.Frame(body, bg=PAPER, width=292)
        self.sidebar_outer.grid(row=0, column=0, sticky="nsew", padx=(16, 8), pady=(12, 12))
        self.sidebar_outer.grid_propagate(False)
        self.sidebar_outer.grid_rowconfigure(0, weight=1)
        self.sidebar_outer.grid_columnconfigure(0, weight=1)
        self.sidebar_canvas = tk.Canvas(self.sidebar_outer, bg=PAPER, highlightthickness=0, bd=0, width=292)
        self.sidebar_canvas.grid(row=0, column=0, sticky="nsew")
        self.sidebar_scroll = ttk.Scrollbar(self.sidebar_outer, orient="vertical", command=self.sidebar_canvas.yview)
        self.sidebar_scroll.grid(row=0, column=1, sticky="ns")
        self.sidebar_canvas.configure(yscrollcommand=self.sidebar_scroll.set, yscrollincrement=20)
        self._sidebar_last_width = -1
        sidebar = tk.Frame(self.sidebar_canvas, bg=PAPER)
        self._sidebar_content = sidebar
        self._sidebar_window = self.sidebar_canvas.create_window((0, 0), window=sidebar, anchor="nw")
        sidebar.bind("<Configure>", self._on_sidebar_configure)
        self.sidebar_canvas.bind("<Configure>", self._on_sidebar_canvas_configure)
        imp_outer, imp = self._card(sidebar)
        imp_outer.pack(fill="x")
        tk.Label(imp, text="导入报价表", font=self.f_section, bg=CARD, fg=INK).pack(anchor="w")
        tk.Label(imp, text="支持 .xls / .xlsx；可多选或整文件夹导入，原始文件只读。", font=self.f_small, bg=CARD, fg=MUTED, justify="left", wraplength=236).pack(anchor="w", pady=(4, 10))
        self.file_btn = self._primary_button(imp, "选择报价文件", self._on_pick_files)
        self.file_btn.pack(fill="x")
        self.folder_btn = self._secondary_button(imp, "选择整个文件夹", self._on_pick_folder)
        self.folder_btn.pack(fill="x", pady=(7, 0))
        self.import_info = tk.Label(imp, text="尚未导入报价表", font=self.f_tiny, bg=CARD, fg=MUTED, anchor="w")
        self.import_info.pack(fill="x", pady=(8, 0))
        self.progress_frame = tk.Frame(imp, bg=CARD)
        self.progress_label = tk.Label(self.progress_frame, text="", font=self.f_tiny, bg=CARD, fg=MUTED, anchor="w")
        self.progress_label.pack(fill="x", pady=(0, 3))
        self.progress_bar = ttk.Progressbar(self.progress_frame, style="Copper.Horizontal.TProgressbar", mode="determinate", maximum=100)
        self.progress_bar.pack(fill="x")

        tools = tk.Frame(sidebar, bg=PAPER)
        tools.pack(fill="x", pady=(10, 0))
        tools.grid_columnconfigure(0, weight=1)
        tools.grid_columnconfigure(1, weight=1)
        self.files_btn = self._secondary_button(tools, "文件识别", self._on_show_files, padx=6, pady=5)
        self.files_btn.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.alerts_btn = self._secondary_button(tools, "导入提示", self._on_show_alerts, padx=6, pady=5)
        self.alerts_btn.grid(row=0, column=1, sticky="ew", padx=(3, 0))

        filter_outer, filter_inner = self._card(sidebar)
        filter_outer.pack(fill="x", pady=(10, 0))
        tk.Label(filter_inner, text="电压等级", font=self.f_section, bg=CARD, fg=INK).pack(anchor="w")
        self.filter_container = tk.Frame(filter_inner, bg=CARD)
        self.filter_container.pack(fill="x", pady=(6, 0))

        self.clear_btn = self._secondary_button(sidebar, "清空当前导入", self._on_clear)
        self.clear_btn.pack(fill="x", pady=(8, 0))

    def _build_kpis(self, parent: tk.Frame) -> None:
        strip = tk.Frame(parent, bg=PAPER)
        strip.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        for i in range(4):
            strip.grid_columnconfigure(i, weight=1, uniform="kpi")
        definitions = [
            ("报价表", "", "light", CARD, LINE, MUTED, INK, MUTED, MUTED),
            ("识别铜价", "Cu", "copper", COPPER_WASH, "#E3CBB3", "#7C5C45", COPPER_DARK, "#9A7C63", "#866B54"),
            ("规格项目", "#", "light", CARD, LINE, MUTED, INK, MUTED, MUTED),
            ("有效报价", "OK", "ink", INK, INK, "#CBBBA8", "#FFFDF9", "#CBBBA8", "#D0C1B0"),
        ]
        self.kpi_widgets = []
        for i, (title, mark, tone, bg, border, label_fg, value_fg, unit_fg, sub_fg) in enumerate(definitions):
            outer = tk.Frame(strip, bg=bg, highlightbackground=border, highlightthickness=1)
            outer.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 5, 0 if i == 3 else 5))
            inner = tk.Frame(outer, bg=bg)
            inner.pack(fill="both", expand=True, padx=14, pady=9)
            top = tk.Frame(inner, bg=bg)
            top.pack(fill="x")
            tk.Label(top, text=title, font=self.f_small, bg=bg, fg=label_fg).pack(side="left")
            tk.Label(top, text=mark, font=self.f_num_small, bg=bg, fg=label_fg).pack(side="right")
            row = tk.Frame(inner, bg=bg)
            row.pack(anchor="w", pady=(1, 1))
            value = tk.Label(row, text="—", font=self.f_kpi, bg=bg, fg=value_fg)
            value.pack(side="left")
            unit = tk.Label(row, text="", font=self.f_small_bold, bg=bg, fg=unit_fg)
            unit.pack(side="left", padx=(4, 0), pady=(9, 0))
            sub = tk.Label(inner, text="尚未导入报价表", font=self.f_tiny, bg=bg, fg=sub_fg, anchor="w", justify="left")
            sub.pack(fill="x")
            self.kpi_widgets.append({"value": value, "unit": unit, "sub": sub})

    def _build_workspace(self, parent: tk.Frame) -> None:
        outer = tk.Frame(parent, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        outer.grid(row=1, column=0, sticky="nsew")
        content = tk.Frame(outer, bg=CARD)
        content.pack(fill="both", expand=True, padx=15, pady=11)
        top_row = tk.Frame(content, bg=CARD)
        top_row.pack(fill="x")
        title_box = tk.Frame(top_row, bg=CARD)
        title_box.pack(side="left")
        tk.Label(title_box, text="02", font=self.f_index, bg=CARD, fg=COPPER_DARK).pack(side="left", padx=(0, 8))
        tk.Label(title_box, text="电压等级 × 型号规格", font=self.f_workspace_title, bg=CARD, fg=INK).pack(side="left")
        self.export_btn = self._primary_button(top_row, "导出 Excel", self._on_export, padx=16, pady=6)
        self.export_btn.pack(side="right")

        second_row = tk.Frame(content, bg=CARD)
        second_row.pack(fill="x", pady=(3, 0))
        tk.Label(second_row, text="点击任意规格，右侧查看斜率、R² 与同铜价价差。报价列为日期与铜价（元/吨），0 为原表未报价。", font=self.f_tiny, bg=CARD, fg=MUTED, justify="left", wraplength=470, anchor="w").pack(side="left")
        tools = tk.Frame(second_row, bg=CARD)
        tools.pack(side="right")
        search_wrap = tk.Frame(tools, bg="#FAF6EF", highlightbackground=LINE, highlightthickness=1)
        search_wrap.pack(side="left")
        tk.Label(search_wrap, text="搜索", font=self.f_tiny, bg="#FAF6EF", fg="#9A8A78", padx=8).pack(side="left", pady=4)
        self.search_var = tk.StringVar(value="")
        self.search_entry = tk.Entry(search_wrap, textvariable=self.search_var, font=self.f_small, bg="#FAF6EF", fg="#9F9181", relief="flat", bd=0, highlightthickness=0, width=24, insertbackground=INK)
        self.search_entry.pack(side="left", padx=(0, 8), pady=4)
        self.search_entry.insert(0, self._placeholder)
        self.search_entry.bind("<FocusIn>", self._on_search_focus_in)
        self.search_entry.bind("<FocusOut>", self._on_search_focus_out)
        self.search_entry.bind("<KeyRelease>", self._on_search_key)
        self.search_entry.bind("<Return>", self._on_search_enter)

        sort_wrap = tk.Frame(tools, bg="#EDE4D7")
        sort_wrap.pack(side="left", padx=(9, 0))
        self.sort_copper_btn = tk.Button(sort_wrap, text="按铜价", command=lambda: self._set_quote_order("copper"), font=self.f_small, relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=10, pady=5)
        self.sort_copper_btn.pack(side="left", padx=2, pady=2)
        self.sort_date_btn = tk.Button(sort_wrap, text="按日期", command=lambda: self._set_quote_order("date"), font=self.f_small, relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=10, pady=5)
        self.sort_date_btn.pack(side="left", padx=(0, 2), pady=2)

        body_frame = tk.Frame(content, bg=CARD)
        body_frame.pack(fill="both", expand=True, pady=(9, 0))
        body_frame.grid_rowconfigure(0, weight=1)
        body_frame.grid_columnconfigure(0, weight=1)
        body_frame.grid_columnconfigure(1, weight=0, minsize=332)

        matrix_panel = tk.Frame(body_frame, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        matrix_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        matrix_panel.grid_rowconfigure(0, weight=1)
        matrix_panel.grid_columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(matrix_panel, show="headings", selectmode="browse", height=self.page_size)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.vbar = ttk.Scrollbar(matrix_panel, orient="vertical", command=self.tree.yview)
        self.vbar.grid(row=0, column=1, sticky="ns")
        self.hbar = ttk.Scrollbar(matrix_panel, orient="horizontal", command=self.tree.xview)
        self.hbar.grid(row=1, column=0, sticky="ew")
        tk.Frame(matrix_panel, bg="#F3ECE2", width=14, height=14).grid(row=1, column=1, sticky="nsew")
        self.tree.configure(yscrollcommand=self.vbar.set, xscrollcommand=self.hbar.set)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)

        pager = tk.Frame(matrix_panel, bg="#FCF8F2")
        pager.grid(row=2, column=0, columnspan=2, sticky="ew")
        self.matrix_summary = tk.Label(pager, text="", font=self.f_tiny, bg="#FCF8F2", fg=MUTED, anchor="w")
        self.matrix_summary.pack(side="left", padx=10, pady=6)
        pager_buttons = tk.Frame(pager, bg="#FCF8F2")
        pager_buttons.pack(side="right", padx=8, pady=4)
        self.first_btn = tk.Button(pager_buttons, text="« 首页", command=lambda: self._go_page(1), font=self.f_tiny, bg="#FCF8F2", fg=INK_SOFT, activebackground=COPPER_WASH, activeforeground=COPPER_DARK, disabledforeground="#B9AEA0", relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=5, pady=3)
        self.first_btn.pack(side="left")
        self.prev_btn = tk.Button(pager_buttons, text="‹ 上一页", command=lambda: self._go_page(self.page - 1), font=self.f_tiny, bg="#FCF8F2", fg=INK_SOFT, activebackground=COPPER_WASH, activeforeground=COPPER_DARK, disabledforeground="#B9AEA0", relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=5, pady=3)
        self.prev_btn.pack(side="left")
        self.page_label = tk.Label(pager_buttons, text="1 / 1", font=self.f_num_small, bg="#FCF8F2", fg=INK_SOFT, padx=7)
        self.page_label.pack(side="left")
        self.next_btn = tk.Button(pager_buttons, text="下一页 ›", command=lambda: self._go_page(self.page + 1), font=self.f_tiny, bg="#FCF8F2", fg=INK_SOFT, activebackground=COPPER_WASH, activeforeground=COPPER_DARK, disabledforeground="#B9AEA0", relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=5, pady=3)
        self.next_btn.pack(side="left")
        self.last_btn = tk.Button(pager_buttons, text="末页 »", command=lambda: self._go_page(999999), font=self.f_tiny, bg="#FCF8F2", fg=INK_SOFT, activebackground=COPPER_WASH, activeforeground=COPPER_DARK, disabledforeground="#B9AEA0", relief="flat", bd=0, highlightthickness=0, cursor="hand2", padx=5, pady=3)
        self.last_btn.pack(side="left")

        self.inspector_outer = tk.Frame(body_frame, bg="#FBF7F0", highlightbackground=LINE, highlightthickness=1, width=332)
        self.inspector_outer.grid(row=0, column=1, sticky="nsew")
        self.inspector_outer.grid_propagate(False)
        self.inspector_outer.grid_rowconfigure(0, weight=1)
        self.inspector_outer.grid_columnconfigure(0, weight=1)
        self.inspector_canvas = tk.Canvas(self.inspector_outer, bg="#FBF7F0", highlightthickness=0, bd=0, yscrollincrement=20)
        self._inspector_last_width = -1
        self.inspector_canvas.grid(row=0, column=0, sticky="nsew")
        self.inspector_scroll = ttk.Scrollbar(self.inspector_outer, orient="vertical", command=self.inspector_canvas.yview)
        self.inspector_scroll.grid(row=0, column=1, sticky="ns")
        self.inspector_canvas.configure(yscrollcommand=self.inspector_scroll.set)
        self.inspector = tk.Frame(self.inspector_canvas, bg="#FBF7F0")
        self._inspector_window = self.inspector_canvas.create_window((0, 0), window=self.inspector, anchor="nw")
        self.inspector.bind("<Configure>", self._on_inspector_configure)
        self.inspector_canvas.bind("<Configure>", self._on_inspector_canvas_configure)
        self.root.bind_all("<MouseWheel>", self._on_mousewheel, add="+")

    # ------------------------------------------------------------------ refresh / summary views
    def _refresh_all(self) -> None:
        self._render_kpis()
        self._render_filters()
        self._style_sort_buttons()
        self._render_matrix()
        self._refresh_sidebar_state()
        self._update_busy_state()

    def _refresh_sidebar_state(self) -> None:
        summary = self.summary
        files_all = summary["totals"]["files_all"] if summary else 0
        alerts = len(summary.get("alerts", [])) if summary else 0
        self.files_btn.configure(text=f"文件识别 ({files_all})" if files_all else "文件识别")
        self.alerts_btn.configure(text=f"导入提示 ({alerts})" if alerts else "导入提示", fg=RED if alerts else INK_SOFT)
        self.import_info.configure(text=f"当前已载入 {files_all} 份报价表" if files_all else "尚未导入报价表")
        if not self.importing and not self.exporting and summary:
            self.status_var.set(f"就绪 · {summary['totals']['files_valid']} 份报价表 · {fmt_int(summary['totals']['items'])} 项规格 · {fmt_int(summary['totals']['valid_quotes'])} 条有效报价")

    def _render_kpis(self) -> None:
        summary = self.summary
        if not summary:
            values = [("—", "份", "尚未导入报价表"), ("—", "档", "等待识别铜价"), ("—", "项", "等待拆分规格"), ("—", "条", "等待导入报价")]
            for widget, (value, unit, sub) in zip(self.kpi_widgets, values):
                widget["value"].configure(text=value)
                widget["unit"].configure(text=unit)
                widget["sub"].configure(text=sub)
            return
        totals = summary["totals"]
        status_sub = f"正常 {fmt_int(totals['files_ok'])} 份 · 需关注 {fmt_int(totals['files_warning'])} 份 · 失败 {fmt_int(totals['files_error'])} 份" if (totals["files_warning"] or totals["files_error"]) else f"全部正常识别 · 共 {fmt_int(totals['records'])} 条原始记录"
        copper_sub = f"{fmt_int(totals['copper_min'])} – {fmt_int(totals['copper_max'])} 元/吨" if totals["copper_levels"] else "未识别到铜价"
        zeros_sub = f"已剔除原表 0 值 {fmt_int(totals['zero_quotes'])} 条" + (f" · 空值 {fmt_int(totals['missing_quotes'])} 条" if totals.get("missing_quotes") else "")
        values = [
            (fmt_int(totals["files_valid"]), "份", status_sub),
            (fmt_int(totals["copper_levels"]), "档", copper_sub),
            (fmt_int(totals["items"]), "项", f"{len(summary.get('voltage_levels', []))} 个电压等级 · 型号与规格已拆分"),
            (fmt_int(totals["valid_quotes"]), "条", zeros_sub),
        ]
        for widget, (value, unit, sub) in zip(self.kpi_widgets, values):
            widget["value"].configure(text=value)
            widget["unit"].configure(text=unit)
            widget["sub"].configure(text=sub)

    def _render_filters(self) -> None:
        for child in self.filter_container.winfo_children():
            child.destroy()
        self.filter_rows = {}
        summary = self.summary
        definitions: list[tuple[str, int, str]] = [("全部", len(summary["items"]) if summary else 0, COPPER)]
        if summary:
            for index, level in enumerate(summary.get("voltage_levels", [])):
                definitions.append((level["name"], level["count"], PALETTE[index % len(PALETTE)]))
        for name, count, color in definitions:
            row = tk.Frame(self.filter_container, bg="#F8F2E9", cursor="hand2")
            row.pack(fill="x", pady=2)
            row.grid_columnconfigure(1, weight=1)
            dot = tk.Label(row, text="●", font=self.f_dot, bg="#F8F2E9", fg=color)
            dot.grid(row=0, column=0, sticky="w", padx=(8, 5), pady=5)
            label = tk.Label(row, text=name, font=self.f_small, bg="#F8F2E9", fg=INK_SOFT, anchor="w")
            label.grid(row=0, column=1, sticky="w")
            cnt = tk.Label(row, text=fmt_int(count), font=self.f_num_small, bg="#F8F2E9", fg=MUTED, anchor="e")
            cnt.grid(row=0, column=2, sticky="e", padx=(4, 8))
            for widget in (row, dot, label, cnt):
                widget.bind("<Button-1>", lambda _event=None, n=name: self._on_voltage_click(n))
                widget.bind("<Enter>", lambda _event=None, n=name: self._hover_filter(n, True))
                widget.bind("<Leave>", lambda _event=None, n=name: self._hover_filter(n, False))
            self.filter_rows[name] = (row, dot, label, cnt, color)
        self._style_filter_rows()

    def _hover_filter(self, name: str, entering: bool) -> None:
        if name == self.voltage or name not in self.filter_rows:
            return
        row, dot, label, cnt, color = self.filter_rows[name]
        bg = "#F1E8DB" if entering else "#F8F2E9"
        row.configure(bg=bg)
        dot.configure(bg=bg)
        label.configure(bg=bg)
        cnt.configure(bg=bg)

    def _style_filter_rows(self) -> None:
        for name, (row, dot, label, cnt, color) in self.filter_rows.items():
            if name == self.voltage:
                row.configure(bg=INK)
                dot.configure(bg=INK, fg="#F2B98D")
                label.configure(bg=INK, fg="#FFFDF9", font=self.f_small_bold)
                cnt.configure(bg=INK, fg="#CBBBA8")
            else:
                row.configure(bg="#F8F2E9")
                dot.configure(bg="#F8F2E9", fg=color)
                label.configure(bg="#F8F2E9", fg=INK_SOFT, font=self.f_small)
                cnt.configure(bg="#F8F2E9", fg=MUTED)

    def _style_sort_buttons(self) -> None:
        active = dict(bg=CARD, fg=INK, font=self.f_small_bold)
        inactive = dict(bg="#EDE4D7", fg=MUTED, font=self.f_small)
        self.sort_copper_btn.configure(**(active if self.quote_order == "copper" else inactive))
        self.sort_date_btn.configure(**(active if self.quote_order == "date" else inactive))

    def _update_busy_state(self) -> None:
        busy = self.importing or self.exporting
        has_data = bool(self.summary and self.summary["totals"]["files_all"] > 0)
        has_quotes = bool(self.summary and self.summary.get("quotes"))
        for button in (self.file_btn, self.folder_btn):
            button.configure(state=tk.DISABLED if busy else tk.NORMAL)
        self.clear_btn.configure(state=tk.DISABLED if (busy or not has_data) else tk.NORMAL)
        self.export_btn.configure(state=tk.DISABLED if (busy or not has_quotes) else tk.NORMAL)
        self.export_btn.configure(text="正在生成…" if self.exporting else "导出 Excel")

    # ------------------------------------------------------------------ matrix / filters / pager
    def _render_matrix(self) -> None:
        summary = self.summary
        quotes = order_quotes(summary.get("quotes", []), self.quote_order) if summary else []
        items = filter_items(summary.get("items", []), self.voltage, self.query) if summary else []
        self.filtered_items = items
        total = len(items)
        pages = max(1, math.ceil(total / self.page_size))
        self.page = min(max(1, self.page), pages)
        start = (self.page - 1) * self.page_size if total else 0
        page_items = items[start : start + self.page_size]
        page_ids = {item["id"] for item in page_items}
        if page_items and self.selected_id not in page_ids:
            self.selected_id = page_items[0]["id"]
        if not page_items:
            self.selected_id = None
        columns = ["voltage", "model", "spec"] + [f"q{index}" for index in range(len(quotes))]
        self._refreshing_tree = True
        try:
            self.tree.configure(columns=columns)
            self.tree.heading("voltage", text="电压等级", anchor="center")
            self.tree.heading("model", text="型号", anchor="center")
            self.tree.heading("spec", text="规格", anchor="center")
            self.tree.column("voltage", width=96, minwidth=84, stretch=False, anchor="w")
            self.tree.column("model", width=124, minwidth=100, stretch=False, anchor="w")
            self.tree.column("spec", width=118, minwidth=92, stretch=False, anchor="w")
            for index, quote in enumerate(quotes):
                copper = _to_num(quote.get("copper_price"))
                header = f"{quote.get('date_label') or '—'}  {fmt_int(quote.get('copper_price'))}" if copper is not None else "铜价未识别"
                self.tree.heading(f"q{index}", text=header, anchor="center")
                self.tree.column(f"q{index}", width=110, minwidth=96, stretch=False, anchor="e")
            self.tree.delete(*self.tree.get_children())
            if page_items:
                for item in page_items:
                    values = [item["voltage"], item["model"], item["spec"]]
                    for quote in quotes:
                        value = item.get("prices", {}).get(quote["name"])
                        if value is None:
                            values.append("—")
                        elif _to_num(value) == 0:
                            values.append("0")
                        else:
                            values.append(fmt_int(value))
                    self.tree.insert("", "end", iid=item["id"], values=values)
            else:
                has_quotes = bool(summary and summary.get("quotes"))
                message = "没有匹配的型号规格" if has_quotes else "尚未导入报价表"
                detail = "试试清空搜索词，或切换电压等级。" if has_quotes else "请从左侧导入江南红本报价表。"
                values = [""] * len(columns)
                values[0], values[1], values[2] = "—", message, detail
                self.tree.insert("", "end", iid="__empty__", values=values)
            if self.selected_id and self.selected_id in self.tree.get_children():
                self.tree.selection_set(self.selected_id)
                self.tree.focus(self.selected_id)
                self.tree.see(self.selected_id)
        finally:
            self._refreshing_tree = False
        self._update_pager(total, start, len(page_items), pages)
        self._render_inspector()

    def _update_pager(self, total: int, start: int, count: int, pages: int) -> None:
        all_count = len(self.summary.get("items", [])) if self.summary else 0
        if total:
            text = f"显示第 {start + 1}–{start + count} 项，共 {total:,} 项"
        else:
            text = "共 0 项"
        if total != all_count:
            text += f" · 已从 {all_count:,} 项中筛选"
        text += f" · 列按{'铜价' if self.quote_order == 'copper' else '日期'}排序 · 铜价单位：元/吨"
        self.matrix_summary.configure(text=text)
        self.page_label.configure(text=f"{self.page} / {pages}")
        state = tk.DISABLED if self.page <= 1 else tk.NORMAL
        self.first_btn.configure(state=state)
        self.prev_btn.configure(state=state)
        state = tk.DISABLED if self.page >= pages else tk.NORMAL
        self.next_btn.configure(state=state)
        self.last_btn.configure(state=state)

    def _on_voltage_click(self, name: str) -> None:
        if name == self.voltage:
            return
        self.voltage = name
        self.page = 1
        self.selected_id = None
        self._style_filter_rows()
        self._render_matrix()

    def _set_quote_order(self, order: str) -> None:
        if order == self.quote_order:
            return
        self.quote_order = order
        self._style_sort_buttons()
        self._render_matrix()

    def _go_page(self, page: int) -> None:
        total = len(self.filtered_items)
        pages = max(1, math.ceil(total / self.page_size))
        target = min(max(1, page), pages)
        if target == self.page:
            return
        self.page = target
        self.selected_id = None
        self._render_matrix()

    def _on_tree_select(self, _event=None) -> None:
        if self._refreshing_tree:
            return
        selection = self.tree.selection()
        if not selection or selection[0] == "__empty__":
            return
        self.selected_id = selection[0]
        self._render_inspector()

    # ------------------------------------------------------------------ search
    def _on_search_focus_in(self, _event=None) -> None:
        if self._search_placeholder_active:
            self.search_entry.delete(0, "end")
            self.search_entry.configure(fg=INK)
            self._search_placeholder_active = False

    def _on_search_focus_out(self, _event=None) -> None:
        if not self.search_entry.get().strip():
            self.search_entry.delete(0, "end")
            self.search_entry.insert(0, self._placeholder)
            self.search_entry.configure(fg="#9F9181")
            self._search_placeholder_active = True
            if self.query:
                self.query = ""
                self.page = 1
                self.selected_id = None
                self._render_matrix()

    def _on_search_key(self, _event=None) -> None:
        if self._search_placeholder_active:
            return
        if self._search_after:
            try:
                self.root.after_cancel(self._search_after)
            except tk.TclError:
                pass
        self._search_after = self.root.after(180, self._apply_search)

    def _on_search_enter(self, _event=None):
        if self._search_after:
            try:
                self.root.after_cancel(self._search_after)
            except tk.TclError:
                pass
            self._search_after = None
        self._apply_search()
        return "break"

    def _apply_search(self) -> None:
        self._search_after = None
        if self._search_placeholder_active:
            return
        value = self.search_entry.get().strip()
        if value == self.query:
            return
        self.query = value
        self.page = 1
        self.selected_id = None
        self._render_matrix()

    def _reset_search(self) -> None:
        if self._search_after:
            try:
                self.root.after_cancel(self._search_after)
            except tk.TclError:
                pass
            self._search_after = None
        self.query = ""
        self.search_entry.configure(fg="#9F9181")
        self.search_entry.delete(0, "end")
        self.search_entry.insert(0, self._placeholder)
        self._search_placeholder_active = True

    def _on_sidebar_configure(self, _event=None) -> None:
        self._sync_sidebar_scroll()

    def _on_sidebar_canvas_configure(self, event) -> None:
        if event.width != self._sidebar_last_width:
            self._sidebar_last_width = event.width
            try:
                self.sidebar_canvas.itemconfigure(self._sidebar_window, width=event.width)
            except tk.TclError:
                pass
        self._sync_sidebar_scroll()

    def _sync_sidebar_scroll(self) -> None:
        # Only publish the scrollable extent; never write geometry back from a Configure callback.
        try:
            self.sidebar_canvas.configure(scrollregion=self.sidebar_canvas.bbox("all"))
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ inspector / chart
    def _on_inspector_configure(self, _event=None) -> None:
        self._sync_inspector_scrollbar()

    def _on_inspector_canvas_configure(self, event) -> None:
        if event.width != self._inspector_last_width:
            self._inspector_last_width = event.width
            try:
                self.inspector_canvas.itemconfigure(self._inspector_window, width=event.width)
            except tk.TclError:
                pass
        self._sync_inspector_scrollbar()

    def _sync_inspector_scrollbar(self) -> None:
        # Only publish the scrollable extent; visibility and geometry stay fixed to avoid relayout loops.
        try:
            self.inspector_canvas.configure(scrollregion=self.inspector_canvas.bbox("all"))
        except tk.TclError:
            pass

    def _on_mousewheel(self, event) -> None:
        try:
            widget = self.root.winfo_containing(self.root.winfo_pointerx(), self.root.winfo_pointery())
        except (KeyError, tk.TclError):
            return
        while widget is not None:
            target = None
            if widget == self.inspector_outer:
                target = self.inspector_canvas
            elif widget == self.sidebar_outer:
                target = self.sidebar_canvas
            if target is not None:
                try:
                    target.yview_scroll(int(-event.delta / 120), "units")
                except tk.TclError:
                    pass
                return
            widget = getattr(widget, "master", None)

    def _reset_inspector_scroll(self) -> None:
        try:
            self.inspector_canvas.yview_moveto(0)
        except tk.TclError:
            pass

    def _render_inspector(self) -> None:
        for child in self.inspector.winfo_children():
            child.destroy()
        item = next((entry for entry in self.filtered_items if entry["id"] == self.selected_id), None)
        if item is None:
            wrap = tk.Frame(self.inspector, bg="#FBF7F0")
            wrap.pack(fill="both", expand=True, padx=18, pady=18)
            title = "暂无选中的规格" if self.summary and self.summary.get("quotes") else "尚未导入报价表"
            body = "点击矩阵中的任意一行，这里会展示该项的铜价斜率、拟合曲线与同铜价价差。" if self.summary and self.summary.get("quotes") else "从左侧选择报价文件或整个文件夹，自动生成电压等级 × 型号规格对照矩阵。"
            tk.Label(wrap, text="◌", font=tkfont.Font(family=self.serif_family, size=30), bg="#FBF7F0", fg=COPPER).pack(pady=(28, 4))
            tk.Label(wrap, text=title, font=self.f_bold, bg="#FBF7F0", fg=INK).pack(pady=(0, 6))
            tk.Label(wrap, text=body, font=self.f_small, bg="#FBF7F0", fg=MUTED, justify="center", wraplength=230).pack()
            self._reset_inspector_scroll()
            return
        inner = tk.Frame(self.inspector, bg="#FBF7F0")
        inner.pack(fill="both", expand=True, padx=13, pady=10)
        stats = item.get("stats", {})
        slope = _to_num(stats.get("slope_per_1000"))
        r2 = _to_num(stats.get("r2"))
        quality = "na"
        if slope is not None and r2 is not None:
            quality = "great" if r2 >= 0.99 else ("good" if r2 >= 0.95 else "low")
        color = self._level_color(item.get("voltage", ""))
        tk.Label(inner, text=f"● {item.get('voltage', '')}", font=self.f_tiny_bold, bg="#FBF7F0", fg=color, anchor="w").pack(anchor="w")
        tk.Label(inner, text=item.get("spec_text", ""), font=self.f_inspector_title, bg="#FBF7F0", fg=INK, justify="left", anchor="w", wraplength=292).pack(fill="x", pady=(5, 1))
        tk.Label(inner, text=f"{item.get('sheet', '')} · {item.get('voltage_basis', '')}", font=self.f_tiny, bg="#FBF7F0", fg=MUTED, anchor="w").pack(anchor="w", pady=(0, 8))

        slope_card = tk.Frame(inner, bg=COPPER_WASH, highlightbackground="#E3CBB3", highlightthickness=1)
        slope_card.pack(fill="x", pady=(0, 6))
        slope_body = tk.Frame(slope_card, bg=COPPER_WASH)
        slope_body.pack(fill="x", padx=11, pady=7)
        tk.Label(slope_body, text="铜价每上涨 1,000 元/吨，单价约变化", font=self.f_tiny, bg=COPPER_WASH, fg="#7C5C45", anchor="w").pack(anchor="w")
        slope_text = f"{fmt_signed_slope(slope)} 元" if slope is not None else "无法拟合"
        tk.Label(slope_body, text=slope_text, font=self.f_slope, bg=COPPER_WASH, fg=COPPER_DARK if slope is not None else MUTED, anchor="w").pack(anchor="w", pady=(1, 3))
        meta_row = tk.Frame(slope_body, bg=COPPER_WASH)
        meta_row.pack(fill="x")
        r2_colors = {"great": (SAGE, "#ECF5EF"), "good": ("#7A5A1F", "#FBF2DD"), "low": ("#863528", "#FAE8E2"), "na": (MUTED, "#F2EDE5")}
        r2_fg, r2_bg = r2_colors[quality]
        tk.Label(meta_row, text=f"R² {r2:.4f}" if r2 is not None else "R² —", font=self.f_num_small, bg=r2_bg, fg=r2_fg, padx=7, pady=2).pack(side="left")
        tk.Label(meta_row, text=f"{fmt_int(stats.get('valid_count'))} 个有效点", font=self.f_tiny, bg=COPPER_WASH, fg="#7C5C45").pack(side="right")

        chart_wrap = tk.Frame(inner, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        chart_wrap.pack(fill="x", pady=(0, 6))
        self.chart_canvas = tk.Canvas(chart_wrap, bg=CARD, height=146, highlightthickness=0, bd=0)
        self.chart_canvas.pack(fill="x", padx=2, pady=(2, 0))
        self._chart_points = item.get("points", [])
        self._chart_stats = stats
        canvas = self.chart_canvas
        canvas.bind("<Configure>", lambda _event=None, c=canvas: self._draw_chart(c))
        canvas.after(30, lambda c=canvas: self._draw_chart(c))
        tk.Label(chart_wrap, text="横轴铜价（元/吨） · 纵轴单价（元） · 虚线为线性拟合", font=self.f_tiny, bg=CARD, fg="#978775", anchor="center").pack(fill="x", pady=(0, 3))

        stats_grid = tk.Frame(inner, bg="#FBF7F0")
        stats_grid.pack(fill="x", pady=(0, 6))
        for column in range(2):
            stats_grid.grid_columnconfigure(column, weight=1, uniform="stat")
        spread = _to_num(stats.get("same_copper_spread"))
        cells = [
            ("有效报价 / 总报价", f"{fmt_int(stats.get('valid_count'))} / {fmt_int(stats.get('quote_count'))}"),
            ("同铜价最大价差", f"{fmt_int(spread)} 元" if spread is not None else "—"),
            ("单价区间（元）", fmt_range(stats.get("min_price"), stats.get("max_price"))),
            ("铜价跨度（元/吨）", fmt_range(stats.get("copper_min"), stats.get("copper_max"))),
        ]
        for index, (label_text, value_text) in enumerate(cells):
            cell = tk.Frame(stats_grid, bg=CARD, highlightbackground=LINE, highlightthickness=1)
            cell.grid(row=index // 2, column=index % 2, sticky="nsew", padx=(0 if index % 2 == 0 else 3, 3 if index % 2 == 0 else 0), pady=(0 if index < 2 else 3, 3 if index < 2 else 0))
            tk.Label(cell, text=label_text, font=self.f_tiny, bg=CARD, fg=MUTED, anchor="w").pack(fill="x", padx=8, pady=(4, 0))
            tk.Label(cell, text=value_text, font=self.f_num_bold, bg=CARD, fg=INK, anchor="w").pack(fill="x", padx=8, pady=(0, 4))

        note = stats.get("trend_note", "") or "暂无足够数据形成判断。"
        zero_count = _to_num(stats.get("zero_count")) or 0
        if zero_count > 0:
            note += f" 已剔除 {fmt_int(zero_count)} 条原表 0 值。"
        if (_to_num(stats.get("absent_count")) or 0) > 0:
            note += f" 另有 {fmt_int(stats.get('absent_count'))} 份报价未包含该规格。"
        if (_to_num(stats.get("missing_count")) or 0) > 0:
            note += f" 有 {fmt_int(stats.get('missing_count'))} 条单价为空。"
        warn = any(word in note for word in ("明显", "一般", "无法", "不足")) or zero_count > 0
        note_bg, note_fg, note_bar = (AMBER_SOFT, "#6D4C1C", "#BE8834") if warn else (SAGE_SOFT, "#365448", SAGE)
        note_frame = tk.Frame(inner, bg=note_bg)
        note_frame.pack(fill="x")
        tk.Frame(note_frame, bg=note_bar, width=3).pack(side="left", fill="y")
        tk.Label(note_frame, text=note, font=self.f_tiny, bg=note_bg, fg=note_fg, justify="left", anchor="w", wraplength=274).pack(side="left", fill="x", padx=8, pady=5)
        self._reset_inspector_scroll()

    def _level_color(self, level: str) -> str:
        if not self.summary:
            return COPPER
        for index, entry in enumerate(self.summary.get("voltage_levels", [])):
            if entry["name"] == level:
                return PALETTE[index % len(PALETTE)]
        return "#94877A"

    def _draw_chart(self, canvas: tk.Canvas) -> None:
        try:
            canvas.delete("all")
            width = max(120, canvas.winfo_width())
            height = max(90, canvas.winfo_height())
        except tk.TclError:
            return
        points = self._chart_points or []
        stats = self._chart_stats or {}
        pts: list[tuple[float, float, str]] = []
        for point in points:
            copper, price = _to_num(point.get("copper")), _to_num(point.get("price"))
            if copper is not None and price is not None:
                pts.append((copper, price, str(point.get("date", "—"))))
        if not pts:
            canvas.create_text(width / 2, height / 2, text="没有有效报价点，无法绘制拟合图", fill=MUTED, font=self.f_tiny)
            return
        left, right, top, bottom = 52, 10, 17, 20
        plot_w = max(20, width - left - right)
        plot_h = max(20, height - top - bottom)
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        x_min, x_max = min(xs), max(xs)
        y_min, y_max = min(ys), max(ys)
        slope = _to_num(stats.get("slope_per_1000"))
        intercept = _to_num(stats.get("intercept"))
        if slope is not None and intercept is not None:
            y_a = intercept + slope / 1000 * x_min
            y_b = intercept + slope / 1000 * x_max
            y_min, y_max = min(y_min, y_a, y_b), max(y_max, y_a, y_b)
        x_pad = (x_max - x_min) * 0.06
        y_pad = (y_max - y_min) * 0.12
        if x_pad <= 0:
            x_pad = max(100.0, abs(x_min) * 0.01)
        if y_pad <= 0:
            y_pad = max(1.0, abs(y_min) * 0.02)
        x_min, x_max = x_min - x_pad, x_max + x_pad
        y_min, y_max = y_min - y_pad, y_max + y_pad

        def sx(value: float) -> float:
            return left + (value - x_min) / (x_max - x_min) * plot_w

        def sy(value: float) -> float:
            return top + plot_h - (value - y_min) / (y_max - y_min) * plot_h

        for tick in nice_ticks(y_min, y_max, 4):
            y = sy(tick)
            canvas.create_line(left, y, left + plot_w, y, fill="#E9DFD1")
            canvas.create_text(left - 6, y, text=fmt_axis(tick), anchor="e", fill="#927F6B", font=self.f_chart)
        base_y = top + plot_h
        for tick in nice_ticks(x_min, x_max, 3):
            x = sx(tick)
            canvas.create_line(x, base_y, x, base_y + 4, fill="#CFC1B0")
            canvas.create_text(x, base_y + 7, text=fmt_axis(tick), anchor="n", fill="#927F6B", font=self.f_chart)
        canvas.create_text(width - 8, 3, text="单价（元）", anchor="ne", fill="#8E7E6C", font=self.f_chart_label)
        if slope is not None and intercept is not None:
            y_a = intercept + slope / 1000 * x_min
            y_b = intercept + slope / 1000 * x_max
            canvas.create_line(sx(x_min), sy(y_a), sx(x_max), sy(y_b), fill=SAGE, width=2, dash=(5, 4))
        for copper, price, date_text in pts:
            x, y = sx(copper), sy(price)
            canvas.create_oval(x - 3, y - 3, x + 3, y + 3, fill=COPPER, outline=CARD, width=1)
        # Subtle axis base line
        canvas.create_line(left, base_y, left + plot_w, base_y, fill="#D8C9B6")
        canvas.create_line(left, top, left, base_y, fill="#D8C9B6")

    # ------------------------------------------------------------------ import / clear
    def _on_pick_files(self) -> None:
        if self.importing or self.exporting:
            return
        paths = filedialog.askopenfilenames(parent=self.root, title="选择江南红本报价表", filetypes=[("Excel 报价表", "*.xls *.xlsx"), ("所有文件", "*.*")])
        if paths:
            files = collect_input_paths(list(paths))
            if not files:
                messagebox.showinfo("选择报价文件", "仅支持 .xls / .xlsx 报价表，请重新选择。", parent=self.root)
                return
            self._start_import(files)

    def _on_pick_folder(self) -> None:
        if self.importing or self.exporting:
            return
        directory = filedialog.askdirectory(parent=self.root, title="选择报价表所在文件夹", mustexist=True)
        if not directory:
            return
        files = collect_excel_files(directory)
        if not files:
            messagebox.showinfo("选择整个文件夹", "该文件夹内没有 .xls / .xlsx 报价表。", parent=self.root)
            return
        self._start_import(files)

    def _show_progress(self, visible: bool, text: str = "", done: int = 0, total: int = 0) -> None:
        if not visible:
            self.progress_frame.pack_forget()
            return
        if not self.progress_frame.winfo_ismapped():
            self.progress_frame.pack(fill="x", pady=(6, 0))
        self.progress_label.configure(text=text)
        self.progress_bar["value"] = (done / total * 100) if total else 0

    def _update_progress(self, name: str, done: int, total: int) -> None:
        self.progress_bar["value"] = (done / total * 100) if total else 0
        if done >= total:
            self.progress_label.configure(text=f"正在归并对照数据…  {done} / {total}")
        else:
            self.progress_label.configure(text=f"{done} / {total} · 正在读取：{_shorten(name, 22)}")

    def _start_import(self, paths: Iterable[str | Path]) -> None:
        if self.importing or self.exporting:
            return
        files = collect_input_paths(paths)
        if not files:
            messagebox.showinfo("导入报价表", "所选内容里没有 .xls / .xlsx 报价表。", parent=self.root)
            return
        self.importing = True
        self._update_busy_state()
        self._show_progress(True, f"准备读取 0 / {len(files)}", 0, len(files))
        self.status_var.set(f"正在读取 {len(files)} 份报价表…")
        threading.Thread(target=self._import_worker, args=(files,), daemon=True).start()

    def _import_worker(self, files: list[Path]) -> None:
        results: list[dict[str, Any]] = []
        total = len(files)
        for index, path in enumerate(files, start=1):
            try:
                stat = path.stat()
                data = path.read_bytes()
                info = parse_workbook(data, path.name, stat.st_mtime, self.rules, stat.st_size)
            except Exception as exc:
                info = make_error_info(path, str(exc))
            results.append(info)
            self._ui(self._update_progress, path.name, index, total)
        with self._files_lock:
            merged = dict(self.files)
        for info in results:
            merged[info["name"].lower()] = info
        summary = None
        error = None
        try:
            summary = build_summary(list(merged.values()), self.rules)
        except Exception as exc:
            error = str(exc)
        self._ui(self._import_done, results, summary, error)

    def _import_done(self, results: list[dict[str, Any]], summary: dict[str, Any] | None, error: str | None) -> None:
        with self._files_lock:
            for info in results:
                self.files[info["name"].lower()] = info
        self.importing = False
        self._show_progress(False)
        if error:
            messagebox.showerror("汇总失败", f"文件已读取，但汇总时出错：{error}", parent=self.root)
        if summary is not None:
            self.summary = summary
            levels = {entry["name"] for entry in summary.get("voltage_levels", [])}
            if self.voltage != "全部" and self.voltage not in levels:
                self.voltage = "全部"
            valid_ids = {item["id"] for item in summary.get("items", [])}
            if self.selected_id not in valid_ids:
                self.selected_id = None
            self.page = 1
        self._refresh_all()
        ok_count = sum(1 for info in results if info.get("status") == "ok")
        issues = len(results) - ok_count
        if summary is not None:
            self.status_var.set(f"已读取 {len(results)} 份报价表 · 当前累计 {summary['totals']['files_valid']} 份有效文件、{fmt_int(summary['totals']['items'])} 项规格")
        if issues > 0:
            messagebox.showwarning("导入完成，有提示", f"本次读取 {len(results)} 份：{ok_count} 份正常，{issues} 份需关注或失败。\n\n单击左侧“文件识别”或“导入提示”查看详情。", parent=self.root)

    def _on_clear(self) -> None:
        if self.importing or self.exporting:
            return
        if not self.files:
            messagebox.showinfo("清空当前导入", "当前还没有导入任何报价表。", parent=self.root)
            return
        if not messagebox.askyesno("清空当前导入", "清空当前已导入的所有报价表？\n这不会删除原始文件。", parent=self.root):
            return
        with self._files_lock:
            self.files.clear()
        self.summary = None
        self.voltage = "全部"
        self.page = 1
        self.selected_id = None
        self._reset_search()
        self._refresh_all()
        self.status_var.set("已清空本次导入的报价表")

    # ------------------------------------------------------------------ detail windows
    def _on_show_files(self) -> None:
        if not self.summary or not self.summary.get("files"):
            messagebox.showinfo("文件识别", "尚未导入报价表。", parent=self.root)
            return
        window = tk.Toplevel(self.root)
        window.title("文件识别")
        window.geometry("1040x500")
        window.configure(bg=PAPER)
        window.transient(self.root)
        tk.Label(window, text="文件识别", font=self.f_workspace_title, bg=PAPER, fg=INK).pack(anchor="w", padx=16, pady=(12, 4))
        tk.Label(window, text="显示每份报价表的铜价、识别来源、记录数与提示；绿色=正常，橙色=需关注，红色=失败。", font=self.f_small, bg=PAPER, fg=MUTED).pack(anchor="w", padx=16, pady=(0, 8))
        frame = tk.Frame(window, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        frame.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        columns = ("name", "status", "date", "copper", "source", "records", "valid", "zero", "sheets")
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        headings = [("文件名", "name", 360), ("状态", "status", 70), ("日期", "date", 58), ("铜价(元/吨)", "copper", 96), ("识别来源", "source", 90), ("原始记录", "records", 76), ("有效报价", "valid", 76), ("原表0值", "zero", 64), ("工作表页签", "sheets", 100)]
        for text, key, width in headings:
            tree.heading(key, text=text, anchor="center")
            tree.column(key, width=width, minwidth=width, stretch=False, anchor="w" if key in ("name", "sheets") else "center")
        tree.grid(row=0, column=0, sticky="nsew")
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        vbar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        vbar.grid(row=0, column=1, sticky="ns")
        tree.configure(yscrollcommand=vbar.set)
        tree.tag_configure("ok", foreground=SAGE)
        tree.tag_configure("warning", foreground=AMBER)
        tree.tag_configure("error", foreground=RED)
        status_text = {"ok": "正常", "warning": "需关注", "error": "失败"}
        for file_info in self.summary["files"]:
            status = file_info.get("status", "error")
            tree.insert("", "end", values=(file_info.get("name", ""), status_text.get(status, status), file_info.get("date_label") or "—", fmt_int(file_info.get("copper_price")), file_info.get("copper_source") or "—", file_info.get("record_count", 0), file_info.get("valid_count", 0), file_info.get("zero_count", 0), "、".join(file_info.get("sheet_names", [])) or "—"), tags=(status,))
        self._secondary_button(window, "关闭", window.destroy).pack(pady=(0, 14), padx=16, anchor="e")

    def _on_show_alerts(self) -> None:
        alerts = self.summary.get("alerts", []) if self.summary else []
        if not alerts:
            messagebox.showinfo("导入提示", "没有识别提示，当前导入的文件均正常。", parent=self.root)
            return
        window = tk.Toplevel(self.root)
        window.title("导入提示")
        window.geometry("760x420")
        window.configure(bg=PAPER)
        window.transient(self.root)
        tk.Label(window, text="导入提示", font=self.f_workspace_title, bg=PAPER, fg=INK).pack(anchor="w", padx=16, pady=(12, 4))
        tk.Label(window, text="以下文件需要关注；失败文件不会进入价格对照，缺铜价文件保留规格报价但不参与规律拟合。", font=self.f_small, bg=PAPER, fg=MUTED).pack(anchor="w", padx=16, pady=(0, 8))
        frame = tk.Frame(window, bg=PAPER)
        frame.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        text = tk.Text(frame, bg=CARD, fg=INK, font=self.f_base, wrap="word", relief="flat", highlightbackground=LINE, highlightthickness=1, padx=12, pady=10)
        text.pack(side="left", fill="both", expand=True)
        vbar = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        vbar.pack(side="right", fill="y")
        text.configure(yscrollcommand=vbar.set)
        for alert in alerts:
            tag = "失败" if alert.get("level") == "error" else "提示"
            text.insert("end", f"[{tag}] {alert.get('file', '')}\n    {alert.get('message', '')}\n\n")
        text.configure(state="disabled")
        self._secondary_button(window, "关闭", window.destroy).pack(pady=(0, 14), padx=16, anchor="e")

    # ------------------------------------------------------------------ export
    def export_to_path(self, path: str | Path) -> int:
        if not self.summary or not self.summary.get("quotes"):
            raise RuntimeError("当前没有可导出的有效报价。")
        data = build_export_bytes(self.summary)
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
        return len(data)

    def _on_export(self) -> None:
        if self.importing or self.exporting:
            return
        if not self.summary or not self.summary.get("quotes"):
            messagebox.showinfo("导出 Excel", "当前没有可导出的有效报价，请先导入报价表。", parent=self.root)
            return
        default_name = f"江南红本铜价对照矩阵_{len(self.summary['quotes'])}份_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        path = filedialog.asksaveasfilename(parent=self.root, title="保存铜价对照 Excel", defaultextension=".xlsx", initialfile=default_name, filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")])
        if not path:
            return
        target = Path(path)
        if target.suffix.lower() != ".xlsx":
            target = target.with_suffix(".xlsx")
        self._start_export(target)

    def _start_export(self, target: Path) -> None:
        self.exporting = True
        self._update_busy_state()
        self.status_var.set("正在生成 Excel 工作簿…")
        summary = self.summary
        threading.Thread(target=self._export_worker, args=(summary, target), daemon=True).start()

    def _export_worker(self, summary: dict[str, Any], target: Path) -> None:
        error = None
        size = 0
        try:
            data = build_export_bytes(summary)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
            size = len(data)
        except Exception as exc:
            error = str(exc)
        self._ui(self._export_done, target, size, error)

    def _export_done(self, target: Path, size: int, error: str | None) -> None:
        self.exporting = False
        self._update_busy_state()
        if error:
            self.status_var.set("导出失败")
            messagebox.showerror("导出失败", f"无法生成 Excel：{error}", parent=self.root)
            return
        self.status_var.set(f"已导出 Excel：{target.name}（{size / 1024 / 1024:.2f} MB）")
        messagebox.showinfo("导出完成", f"已保存 Excel 工作簿：\n{target}\n\n文件大小：{size / 1024 / 1024:.2f} MB，共 {len(self.summary['quotes']) if self.summary else 0} 份报价。", parent=self.root)

    # ------------------------------------------------------------------ close
    def _on_close(self) -> None:
        if (self.importing or self.exporting) and not messagebox.askyesno("退出工具", "后台仍在读取或导出文件，确定退出吗？", parent=self.root):
            return
        self._closing = True
        self.root.destroy()


def run_self_test(app: PricingApp, root: tk.Tk, source: str, export_path: Path) -> None:
    """Hidden diagnostics mode: exercise the real Tk app pipeline inside a packaged exe."""
    started = time.time()

    def finish(result: dict[str, Any]) -> None:
        try:
            print("SELFTEST " + json.dumps(result, ensure_ascii=False), flush=True)
        except Exception:
            pass
        app._closing = True
        try:
            root.destroy()
        except Exception:
            pass

    try:
        files = collect_excel_files(source)
        if not files:
            finish({"ok": False, "error": "no .xls / .xlsx files in source"})
            return
        app._start_import(files)

        def poll() -> None:
            if app.importing or app.summary is None:
                if time.time() - started > 90:
                    finish({"ok": False, "error": "import timeout"})
                    return
                root.after(100, poll)
                return
            try:
                totals = app.summary["totals"]
                checks: dict[str, Any] = {
                    "files_valid": totals["files_valid"], "items": totals["items"],
                    "records": totals["records"], "valid_quotes": totals["valid_quotes"], "zero_quotes": totals["zero_quotes"],
                }
                app._on_voltage_click("0.5kV")
                checks["filter_0_5_count"] = len(app.filtered_items)
                app._on_search_focus_in()
                app.search_entry.delete(0, "end")
                app.search_entry.insert(0, "JXN-0.5KV 0.75")
                app._apply_search()
                checks["search_count"] = len(app.filtered_items)
                checks["search_spec"] = app.filtered_items[0]["spec_text"] if app.filtered_items else None
                checks["tree_rows"] = len([iid for iid in app.tree.get_children() if iid != "__empty__"])
                app._on_search_focus_in()
                app.search_entry.delete(0, "end")
                app._apply_search()
                app._on_voltage_click("全部")
                app._go_page(2)
                checks["page2_first"] = app.tree.get_children()[0] if app.tree.get_children() else None
                app._go_page(1)
                app._set_quote_order("date")
                checks["first_header_date"] = app.tree.heading("q0")["text"]
                app._set_quote_order("copper")
                checks["export_bytes"] = app.export_to_path(export_path)
                checks["export_path"] = str(export_path)
                finish({"ok": True, "checks": checks})
            except Exception as exc:
                finish({"ok": False, "error": repr(exc)})

        root.after(80, poll)
    except Exception as exc:
        finish({"ok": False, "error": repr(exc)})


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=f"{APP_NAME}（纯桌面版）")
    parser.add_argument("paths", nargs="*", help="可选：启动时导入的报价表文件或文件夹")
    parser.add_argument("--open", dest="open_paths", action="append", default=[], help="启动时导入的报价表文件或文件夹，可重复")
    parser.add_argument("--version", action="store_true", help="显示版本")
    parser.add_argument("--self-test", nargs=2, metavar=("SOURCE", "EXPORT"), help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    if args.version:
        try:
            print(f"{APP_NAME} v{APP_VERSION}（纯桌面版）")
        except Exception:
            pass
        return 0
    try:
        rules = load_rules(external_rules_path())
    except Exception as exc:
        message = f"电压规则文件读取失败：{exc}\n请检查 exe 同目录 voltage_rules.json 的 JSON 格式，或删除该文件后重新启动。"
        try:
            temp = tk.Tk()
            temp.withdraw()
            messagebox.showerror(APP_NAME, message, parent=temp)
            temp.destroy()
        except Exception:
            pass
        return 1
    root = tk.Tk()
    app = PricingApp(root, rules)
    if args.self_test:
        root.withdraw()
        run_self_test(app, root, args.self_test[0], Path(args.self_test[1]))
        root.mainloop()
        return 0
    initial = collect_input_paths([*args.paths, *args.open_paths])
    if initial:
        root.after(350, lambda: app._start_import(initial))
    try:
        root.mainloop()
    except KeyboardInterrupt:
        app._closing = True
        try:
            root.destroy()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())