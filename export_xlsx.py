"""Excel export for 江南红本 price comparison workbooks. Uses XlsxWriter."""
from __future__ import annotations

import io
import math
import re
from typing import Any, Iterable

from pricing_core import APP_VERSION

INK = "#203332"
MUTED = "#7B6A58"
COPPER = "#B56535"
COPPER_DARK = "#824323"
COPPER_LIGHT = "#F3E6D8"
PAPER = "#FBF7F0"
LINE = "#DCCDB8"
WHITE = "#FFFFFF"
GREEN = "#356356"
RED = "#A43E2C"
AMBER = "#8A5A16"


def _sanitize_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "-", str(name)).strip() or "Sheet"
    return cleaned[:31]


def _quote_label(quote: dict[str, Any]) -> str:
    date = quote.get("date_label") or "—"
    copper = quote.get("copper_price")
    copper_text = f"{float(copper):,.0f}" if copper is not None else "铜价未识别"
    return f"{date}\n{copper_text}"


def _quote_sort_copper(quote: dict[str, Any]):
    copper = quote.get("copper_price")
    return (0 if copper is not None else 1, float(copper) if copper is not None else 0.0, quote.get("date_sort") or 999999, quote.get("name", ""))


def _quote_sort_date(quote: dict[str, Any]):
    copper = quote.get("copper_price")
    return (quote.get("date_sort") or 999999, float(copper) if copper is not None else 9e18, quote.get("name", ""))


def _blend(color_a: str, color_b: str, t: float) -> str:
    t = max(0.0, min(1.0, t))
    a = [int(color_a[i : i + 2], 16) for i in (1, 3, 5)]
    b = [int(color_b[i : i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


def _make_formats(wb):
    def f(**kw):
        base = {"font_name": "Microsoft YaHei", "font_size": 10, "valign": "vcenter", "border": 1, "border_color": LINE}
        base.update(kw)
        return wb.add_format(base)

    fmts: dict[str, Any] = {}
    fmts["title"] = f(font_size=15, bold=True, font_color=WHITE, bg_color=INK, border=0, align="left", indent=1)
    fmts["subtitle"] = f(font_size=9, font_color=MUTED, bg_color="#F5EFE6", border=0, align="left", indent=1, text_wrap=True)
    fmts["section"] = f(bold=True, font_color=WHITE, bg_color=COPPER, align="center", text_wrap=True)
    fmts["section_dark"] = f(bold=True, font_color=WHITE, bg_color=COPPER_DARK, align="center", text_wrap=True)
    fmts["header"] = f(bold=True, font_color=WHITE, bg_color=COPPER_DARK, align="left", text_wrap=True, indent=1)
    fmts["header_center"] = f(bold=True, font_color=WHITE, bg_color=COPPER_DARK, align="center", text_wrap=True)
    fmts["subheader"] = f(bold=True, font_color=INK, bg_color=COPPER_LIGHT, align="center", text_wrap=True)
    fmts["note"] = f(font_size=9, font_color=MUTED, bg_color=PAPER, border=0, align="left", indent=1, text_wrap=True)
    fmts["label"] = f(bold=True, font_color="#5B4B3C", bg_color="#F3E9DC", align="left", indent=1)
    fmts["value"] = f(font_color=INK, bg_color="#FFFDF9", align="left", indent=1)
    fmts["value_num"] = f(num_format="#,##0", font_color=INK, bg_color="#FFFDF9", align="right")
    for key, bg in (("white", WHITE), ("paper", PAPER)):
        fmts[f"text_{key}"] = f(font_color=INK, bg_color=bg, align="left", indent=1)
        fmts[f"textc_{key}"] = f(font_color=INK, bg_color=bg, align="center")
        fmts[f"textb_{key}"] = f(font_color=INK, bg_color=bg, align="left", indent=1, bold=True)
        fmts[f"int_{key}"] = f(num_format="#,##0", font_color=INK, bg_color=bg, align="right")
        fmts[f"zero_{key}"] = f(num_format="#,##0", font_color="#9B9690", bg_color=bg, align="right", italic=True)
    fmts["status_ok"] = f(font_color=GREEN, bg_color="#E6F0E9", align="center", bold=True)
    fmts["status_warn"] = f(font_color=AMBER, bg_color="#FCF0D8", align="center", bold=True)
    fmts["status_error"] = f(font_color=RED, bg_color="#FBE4DF", align="center", bold=True)
    fmts["warn_text"] = f(font_color=AMBER, bg_color="#FFFDF9", align="left", text_wrap=True, indent=1)
    fmts["error_text"] = f(font_color=RED, bg_color="#FFFDF9", align="left", text_wrap=True, indent=1)
    fmts["error_cell"] = f(font_color=RED, bg_color="#FBE4DF", align="left", text_wrap=True, indent=1)
    fmts["num"] = f(num_format="#,##0", font_color=INK, align="right")
    fmts["num_slope"] = f(num_format="#,##0.000", font_color=INK, align="right")
    fmts["num_r2"] = f(num_format="0.0000", font_color=INK, align="right")
    fmts["num_dec1"] = f(num_format="#,##0.0", font_color=INK, align="right")
    fmts["percent"] = f(num_format="0.00%", font_color=INK, align="right")
    fmts["center"] = f(font_color=INK, align="center")
    return fmts


def _write_text(ws, row: int, col: int, text: Any, fmt) -> None:
    ws.write_string(row, col, "" if text is None else str(text), fmt)


def _write_int(ws, row: int, col: int, value: Any, fmt_normal, fmt_zero=None) -> None:
    if value is None:
        ws.write_blank(row, col, None, fmt_normal)
        return
    try:
        number = float(value)
    except (TypeError, ValueError):
        ws.write_blank(row, col, None, fmt_normal)
        return
    if not math.isfinite(number):
        ws.write_blank(row, col, None, fmt_normal)
        return
    if fmt_zero is not None and abs(number) < 1e-12:
        ws.write_number(row, col, 0, fmt_zero)
    elif abs(number - round(number)) < 1e-9:
        ws.write_number(row, col, int(round(number)), fmt_normal)
    else:
        ws.write_number(row, col, number, fmt_normal)


def _finish_title(ws, wb, fmts, ncols: int, title: str, subtitle: str | None = None) -> int:
    # Write merged title after workbook has formats; separated for clarity.
    ws.set_row(0, 26)
    ws.merge_range(0, 0, 0, max(0, ncols - 1), title, fmts["title"])
    if subtitle:
        ws.set_row(1, 24)
        ws.merge_range(1, 0, 1, max(0, ncols - 1), subtitle, fmts["subtitle"])
        return 2
    return 1


def _render_overview(wb, fmts, summary: dict[str, Any]) -> None:
    ws = wb.add_worksheet("文件识别")
    headers = ["序号", "文件名", "报价日期", "铜价(元/吨)", "铜价识别来源", "工作表页签", "原始记录", "有效报价", "原表0值", "状态", "提示"]
    ncols = len(headers)
    ws.set_column(0, 0, 6)
    ws.set_column(1, 1, 46)
    ws.set_column(2, 2, 10)
    ws.set_column(3, 3, 14)
    ws.set_column(4, 4, 13)
    ws.set_column(5, 5, 16)
    ws.set_column(6, 8, 10)
    ws.set_column(9, 9, 10)
    ws.set_column(10, 10, 64)
    totals = summary["totals"]
    cmin, cmax = totals.get("copper_min"), totals.get("copper_max")
    copper_range = f"{float(cmin):,.0f} – {float(cmax):,.0f} 元/吨" if cmin is not None and cmax is not None else "未识别"
    _finish_title(ws, wb, fmts, ncols, "江南红本 · 铜价单价对照", f"生成时间 {summary.get('generated_at', '')}　|　离线工具 v{summary.get('version', APP_VERSION)}　|　数值单位与口径详见页尾说明")
    ws.set_row(2, 22)
    # Compact two-column metric pairs across the first ten columns.
    pairs = [("报价文件", f"{totals['files_valid']} 份"), ("规格项目", f"{totals['items']:,} 项"), ("有效报价", f"{totals['valid_quotes']:,} 条"), ("原表 0 值", f"{totals['zero_quotes']:,} 条"), ("铜价档数", f"{totals['copper_levels']} 档")]
    row = 3
    for idx, (label, value) in enumerate(pairs):
        col = idx * 2
        _write_text(ws, row, col, label, fmts["label"])
        _write_text(ws, row, col + 1, value, fmts["value"])
    ws.set_row(row, 22)
    row = 4
    _write_text(ws, row, 0, "铜价区间", fmts["label"])
    ws.merge_range(row, 1, row, 2, copper_range, fmts["value"])
    _write_text(ws, row, 3, "电压等级", fmts["label"])
    ws.merge_range(row, 4, row, 5, " / ".join(v["name"] for v in summary.get("voltage_levels", [])), fmts["value"])
    _write_text(ws, row, 6, "状态", fmts["label"])
    msg = f"正常 {totals['files_ok']}　·　需关注 {totals['files_warning']}　·　失败 {totals['files_error']}"
    ws.merge_range(row, 7, row, 10, msg, fmts["value"])
    ws.set_row(row, 22)
    header_row = 6
    ws.set_row(header_row, 32)
    for col, title in enumerate(headers):
        ws.write_string(header_row, col, title, fmts["header"] if col in (1, 5, 10) else fmts["header_center"])
    r = header_row + 1
    for idx, file_info in enumerate(summary.get("files", []), start=1):
        band = "white" if idx % 2 else "paper"
        text_fmt = fmts[f"text_{band}"]
        _write_int(ws, r, 0, idx, fmts[f"int_{band}"])
        _write_text(ws, r, 1, file_info.get("name", ""), text_fmt)
        _write_text(ws, r, 2, file_info.get("date_label") or "—", fmts[f"textc_{band}"])
        _write_int(ws, r, 3, file_info.get("copper_price"), fmts[f"int_{band}"])
        _write_text(ws, r, 4, file_info.get("copper_source") or "—", fmts[f"textc_{band}"])
        _write_text(ws, r, 5, "、".join(file_info.get("sheet_names", [])) or "—", text_fmt)
        _write_int(ws, r, 6, file_info.get("record_count", 0), fmts[f"int_{band}"])
        _write_int(ws, r, 7, file_info.get("valid_count", 0), fmts[f"int_{band}"])
        _write_int(ws, r, 8, file_info.get("zero_count", 0), fmts[f"int_{band}"])
        status = file_info.get("status", "error")
        status_text = {"ok": "正常", "warning": "需关注", "error": "失败"}.get(status, status)
        _write_text(ws, r, 9, status_text, fmts[{"ok": "status_ok", "warning": "status_warn", "error": "status_error"}.get(status, "status_error")])
        problem = file_info.get("error") or "；".join(file_info.get("warnings", []))
        if problem:
            ws.write_string(r, 10, problem, fmts["error_text"] if status == "error" else fmts["warn_text"])
        else:
            ws.write_blank(r, 10, None, text_fmt)
        ws.set_row(r, 20 if not problem or len(problem) < 30 else 32)
        r += 1
    ws.freeze_panes(header_row + 1, 2)
    ws.autofilter(header_row, 0, max(header_row, r - 1), ncols - 1)

    r += 1
    notes = [
        "识别口径：① 铜价优先取文件名中的“铜价 + 数字”，其次工作表名、表内“铜价”字段；多个来源不一致时在“提示”中标注。",
        "电压等级：型号中带 KV 的取明示值；未明示的按 voltage_rules.json 的型号映射推定（如 BV/BYJ/KVV 归 0.45/0.75kV，YJV/YJY 归 0.6/1kV），实际投标请以厂家技术参数为准。",
        "数据口径：原表单价为 0 的记录在“明细数据”中保留，但在斜率、R²、同铜价价差和报价次数统计中按未报价剔除；有效报价仅统计大于 0 的数值。",
        "规律口径：斜率为最小二乘线性拟合（铜价每上涨 1,000 元/吨，单价变化多少元）；R² 越接近 1，铜价解释力越强；同铜价价差反映除铜价外的调价因素。",
        "使用建议：先用“铜价对照矩阵”确认同一规格随铜价变动的方向与幅度，再用“规律分析”筛选 R² 低或同铜价价差大的规格，回到原始报价核实交期、税率、版本或材质变化。",
    ]
    for note in notes:
        ws.set_row(r, 34)
        ws.merge_range(r, 0, r, ncols - 1, note, fmts["note"])
        r += 1


def _render_matrix(wb, fmts, summary: dict[str, Any]) -> None:
    quotes = sorted(summary.get("quotes", []), key=_quote_sort_copper)
    items = summary.get("items", [])
    if not items:
        return
    ws = wb.add_worksheet("铜价对照矩阵")
    ncols = 3 + len(quotes)
    ws.set_column(0, 0, 12)
    ws.set_column(1, 1, 18)
    ws.set_column(2, 2, 16)
    if quotes:
        ws.set_column(3, ncols - 1, 11.8)
    _finish_title(ws, wb, fmts, ncols, "铜价对照矩阵 · 规格 × 报价", "列按铜价从低到高排序；同一铜价可能对应多个日期版本。灰字 0 为原表未报价，分析时剔除。点击“规律分析”可看每项斜率、R² 与同铜价价差。")
    header_row = 2
    ws.set_row(header_row, 38)
    ws.write_string(header_row, 0, "电压等级", fmts["header_center"])
    ws.write_string(header_row, 1, "型号", fmts["header_center"])
    ws.write_string(header_row, 2, "规格", fmts["header_center"])
    copper_values = [q.get("copper_price") for q in quotes if q.get("copper_price") is not None]
    lo, hi = (min(copper_values), max(copper_values)) if copper_values else (0, 1)
    for idx, quote in enumerate(quotes):
        copper = quote.get("copper_price")
        t = ((float(copper) - lo) / (hi - lo)) if copper is not None and hi > lo else 0.5
        color = _blend("#CD8B55", "#7C3F20", t) if copper is not None else "#777777"
        fmt = wb.add_format({
            "font_name": "Microsoft YaHei", "font_size": 9, "bold": True, "font_color": WHITE, "bg_color": color,
            "border": 1, "border_color": "#E8D8C5", "align": "center", "valign": "vcenter", "text_wrap": True,
        })
        ws.write_string(header_row, 3 + idx, _quote_label(quote), fmt)
    ws.set_column(0, 0, 12)
    level_order = [v["name"] for v in summary.get("voltage_levels", [])]
    level_band = {name: ("white" if i % 2 == 0 else "paper") for i, name in enumerate(level_order)}
    r = header_row + 1
    for item in items:
        band = level_band.get(item.get("voltage"), "white")
        _write_text(ws, r, 0, item.get("voltage", ""), fmts[f"textc_{band}"])
        _write_text(ws, r, 1, item.get("model", ""), fmts[f"textb_{band}"])
        _write_text(ws, r, 2, item.get("spec", ""), fmts[f"text_{band}"])
        prices = item.get("prices", {})
        for idx, quote in enumerate(quotes):
            _write_int(ws, r, 3 + idx, prices.get(quote["name"]), fmts[f"int_{band}"], fmts[f"zero_{band}"])
        r += 1
    ws.freeze_panes(header_row + 1, 3)
    ws.autofilter(header_row, 0, max(header_row, r - 1), ncols - 1)


def _render_voltage_sheets(wb, fmts, summary: dict[str, Any]) -> None:
    quotes = sorted(summary.get("quotes", []), key=_quote_sort_date)
    items = summary.get("items", [])
    for level_entry in summary.get("voltage_levels", []):
        level = level_entry["name"]
        level_items = [it for it in items if it.get("voltage") == level]
        if not level_items:
            continue
        ws = wb.add_worksheet(_sanitize_sheet_name(f"分列_{level}"))
        models: dict[str, list[dict[str, Any]]] = {}
        for item in level_items:
            models.setdefault(item.get("model", ""), []).append(item)
        ncols = 3 + len(level_items)
        ws.set_column(0, 0, 10)
        ws.set_column(1, 1, 12)
        ws.set_column(2, 2, 36)
        ws.set_column(3, ncols - 1, 11.5)
        ws.set_row(0, 26)
        ws.merge_range(0, 0, 0, ncols - 1, f"{level} 电压等级 · 型号规格分列对照", fmts["title"])
        # Header rows 1-2 (Excel rows 2-3)
        ws.set_row(1, 30)
        ws.set_row(2, 24)
        ws.merge_range(1, 0, 2, 0, "报价日期", fmts["header_center"])
        ws.merge_range(1, 1, 2, 1, "铜价(元/吨)", fmts["header_center"])
        ws.merge_range(1, 2, 2, 2, "源文件", fmts["header_center"])
        col = 3
        for model, model_items in models.items():
            end = col + len(model_items) - 1
            if end > col:
                ws.merge_range(1, col, 1, end, model, fmts["section_dark"])
            else:
                ws.write_string(1, col, model, fmts["section_dark"])
            for item in model_items:
                ws.write_string(2, col, item.get("spec", ""), fmts["subheader"])
                col += 1
        r = 3
        for q_idx, quote in enumerate(quotes):
            band = "white" if q_idx % 2 == 0 else "paper"
            _write_text(ws, r, 0, quote.get("date_label") or "—", fmts[f"textc_{band}"])
            _write_int(ws, r, 1, quote.get("copper_price"), fmts[f"int_{band}"])
            _write_text(ws, r, 2, quote.get("name", ""), fmts[f"text_{band}"])
            col = 3
            for item in level_items:
                _write_int(ws, r, col, item.get("prices", {}).get(quote["name"]), fmts[f"int_{band}"], fmts[f"zero_{band}"])
                col += 1
            r += 1
        ws.freeze_panes(3, 3)
        ws.autofilter(2, 0, max(2, r - 1), ncols - 1)


def _render_details(wb, fmts, summary: dict[str, Any]) -> None:
    ws = wb.add_worksheet("明细数据")
    headers = ["序号", "文件名", "报价日期", "铜价(元/吨)", "页签", "电压等级", "电压依据", "型号", "规格", "型号规格(原文)", "单价(元)", "是否原表0值", "原表位置"]
    ncols = len(headers)
    widths = [7, 46, 10, 14, 9, 12, 17, 18, 15, 18, 12, 13, 12]
    for c, width in enumerate(widths):
        ws.set_column(c, c, width)
    _finish_title(ws, wb, fmts, ncols, "明细数据 · 一条报价一行", "可直接用于数据透视表、VLOOKUP 或二次分析。总计口径与原始单元格位置均可追溯。")
    header_row = 2
    ws.set_row(header_row, 30)
    for c, title in enumerate(headers):
        ws.write_string(header_row, c, title, fmts["header_center"])
    r = header_row + 1
    seq = 0
    sorted_quotes = sorted(summary.get("quotes", []), key=_quote_sort_date)
    # Build rows grouped by quote, using item prices/meta. This keeps memory bounded per row.
    for quote in sorted_quotes:
        file_name = quote["name"]
        for item in summary.get("items", []):
            prices = item.get("prices", {})
            if file_name not in prices:
                continue
            price = prices[file_name]
            meta = item.get("meta", {}).get(file_name, {})
            seq += 1
            _write_int(ws, r, 0, seq, fmts["num"])
            _write_text(ws, r, 1, file_name, fmts["text_white"])
            _write_text(ws, r, 2, quote.get("date_label") or "—", fmts["textc_white"])
            _write_int(ws, r, 3, quote.get("copper_price"), fmts["num"])
            _write_text(ws, r, 4, item.get("sheet", ""), fmts["textc_white"])
            _write_text(ws, r, 5, item.get("voltage", ""), fmts["text_white"])
            _write_text(ws, r, 6, item.get("voltage_basis", ""), fmts["text_white"])
            _write_text(ws, r, 7, item.get("model", ""), fmts["textb_white"])
            _write_text(ws, r, 8, item.get("spec", ""), fmts["text_white"])
            _write_text(ws, r, 9, item.get("spec_text", ""), fmts["text_white"])
            _write_int(ws, r, 10, price, fmts["num"], fmts["zero_white"])
            _write_text(ws, r, 11, "是" if price == 0 else "否", fmts["textc_white"])
            location = f"{meta.get('sheet', item.get('sheet', ''))}!{meta.get('col', '')}{meta.get('row', '')}"
            _write_text(ws, r, 12, location, fmts["textc_white"])
            r += 1
    ws.freeze_panes(header_row + 1, 4)
    ws.autofilter(header_row, 0, max(header_row, r - 1), ncols - 1)
    if r > header_row + 1:
        ws.conditional_format(header_row + 1, 0, r - 1, ncols - 1, {"type": "formula", "criteria": "=MOD(ROW(),2)=0", "format": wb.add_format({"bg_color": PAPER})})


def _render_stats(wb, fmts, summary: dict[str, Any]) -> None:
    ws = wb.add_worksheet("规律分析")
    headers = ["序号", "页签", "电压等级", "型号", "规格", "型号规格", "电压依据", "报价次数", "有效报价", "零值条数", "最低铜价", "最高铜价", "最低铜价单价", "最高铜价单价", "同铜价最大价差", "同铜价最大波动", "每千元铜价斜率", "拟合R²", "拟合截距", "规律提示"]
    ncols = len(headers)
    widths = [7, 9, 12, 18, 15, 18, 17, 10, 10, 10, 12, 12, 14, 14, 16, 15, 16, 10, 13, 40]
    for c, width in enumerate(widths):
        ws.set_column(c, c, width)
    _finish_title(ws, wb, fmts, ncols, "规律分析 · 铜价斜率、拟合度与同铜价价差", "斜率 = 铜价每上涨 1,000 元/吨，单价约变化多少元；R² 越接近 1，铜价解释力越强；同铜价最大价差越大，越要关注非铜价调价。")
    header_row = 2
    ws.set_row(header_row, 36)
    for c, title in enumerate(headers):
        ws.write_string(header_row, c, title, fmts["header_center"])
    r = header_row + 1
    for idx, item in enumerate(summary.get("items", []), start=1):
        stats = item.get("stats", {})
        _write_int(ws, r, 0, idx, fmts["num"])
        _write_text(ws, r, 1, item.get("sheet", ""), fmts["center"])
        _write_text(ws, r, 2, item.get("voltage", ""), fmts["center"])
        _write_text(ws, r, 3, item.get("model", ""), fmts["text_white"])
        _write_text(ws, r, 4, item.get("spec", ""), fmts["text_white"])
        _write_text(ws, r, 5, item.get("spec_text", ""), fmts["text_white"])
        _write_text(ws, r, 6, item.get("voltage_basis", ""), fmts["text_white"])
        _write_int(ws, r, 7, stats.get("quote_count"), fmts["num"])
        _write_int(ws, r, 8, stats.get("valid_count"), fmts["num"])
        _write_int(ws, r, 9, stats.get("zero_count"), fmts["num"])
        _write_int(ws, r, 10, stats.get("copper_min"), fmts["num"])
        _write_int(ws, r, 11, stats.get("copper_max"), fmts["num"])
        _write_int(ws, r, 12, stats.get("price_at_min_copper"), fmts["num"])
        _write_int(ws, r, 13, stats.get("price_at_max_copper"), fmts["num"])
        _write_int(ws, r, 14, stats.get("same_copper_spread"), fmts["num"])
        pct = stats.get("same_copper_spread_pct")
        if pct is None:
            ws.write_blank(r, 15, None, fmts["percent"])
        else:
            ws.write_number(r, 15, float(pct), fmts["percent"])
        slope = stats.get("slope_per_1000")
        if slope is None:
            ws.write_blank(r, 16, None, fmts["num_slope"])
        else:
            ws.write_number(r, 16, float(slope), fmts["num_slope"])
        r2 = stats.get("r2")
        if r2 is None:
            ws.write_blank(r, 17, None, fmts["num_r2"])
        else:
            ws.write_number(r, 17, float(r2), fmts["num_r2"])
        intercept = stats.get("intercept")
        if intercept is None:
            ws.write_blank(r, 18, None, fmts["num_dec1"])
        else:
            ws.write_number(r, 18, float(intercept), fmts["num_dec1"])
        note = stats.get("trend_note", "")
        ws.write_string(r, 19, note, fmts["warn_text"] if any(k in note for k in ("明显", "一般", "无法", "不足")) else fmts["text_white"])
        r += 1
    ws.freeze_panes(header_row + 1, 4)
    ws.autofilter(header_row, 0, max(header_row, r - 1), ncols - 1)
    if r > header_row + 1:
        ws.conditional_format(header_row + 1, 17, r - 1, 17, {"type": "3_color_scale", "min_color": "#F2C4B2", "mid_color": "#F8E7C1", "max_color": "#BEDFC9"})
        ws.conditional_format(header_row + 1, 14, r - 1, 14, {"type": "data_bar", "bar_color": "#D79A6C", "bar_solid": True})


def build_export_bytes(summary: dict[str, Any]) -> bytes:
    import xlsxwriter
    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True, "strings_to_numbers": False, "strings_to_formulas": False, "strings_to_urls": False})
    try:
        wb.set_properties({"title": "江南红本铜价单价对照", "subject": "铜价、电压等级、型号规格对照与分析", "author": "江南红本单价小工具", "comments": f"Generated by v{APP_VERSION}"})
        fmts = _make_formats(wb)
        _render_overview(wb, fmts, summary)
        _render_matrix(wb, fmts, summary)
        _render_voltage_sheets(wb, fmts, summary)
        _render_details(wb, fmts, summary)
        _render_stats(wb, fmts, summary)
    finally:
        wb.close()
    return out.getvalue()


if __name__ == "__main__":
    import argparse
    from pathlib import Path
    import sys
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    from pricing_core import collect_directory
    parser = argparse.ArgumentParser(description="导出江南红本铜价对照 Excel")
    parser.add_argument("directory")
    parser.add_argument("output")
    parser.add_argument("--recursive", action="store_true")
    args = parser.parse_args()
    summary = collect_directory(args.directory, recursive=args.recursive)
    Path(args.output).write_bytes(build_export_bytes(summary))
    print(f"written {args.output} ({Path(args.output).stat().st_size:,} bytes)")