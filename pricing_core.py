"""Core parsing, classification, summarisation and analysis for 江南红本 price sheets."""
from __future__ import annotations

import io
import json
import math
import re
import time
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

APP_VERSION = "1.1.0"
EXCEL_EXTENSIONS = {".xls", ".xlsx"}
PLACEHOLDERS = {"", "-", "—", "–", "－", "/", "\\", "无", "暂无", "缺货", "待定", "不报价", "n/a", "na"}


def load_rules(override_path: str | Path | None = None) -> dict[str, Any]:
    path = Path(__file__).with_name("voltage_rules.json")
    with open(path, "r", encoding="utf-8") as fh:
        rules = json.load(fh)
    if override_path:
        p = Path(override_path)
        if p.is_file():
            with open(p, "r", encoding="utf-8") as fh:
                override = json.load(fh)
            if isinstance(override.get("model_levels"), dict):
                rules.setdefault("model_levels", {}).update(override["model_levels"])
            if isinstance(override.get("level_order"), list):
                rules["level_order"] = override["level_order"]
            if isinstance(override.get("level_notes"), dict):
                rules.setdefault("level_notes", {}).update(override["level_notes"])
    return rules


def _trim_num(value: float | int | None) -> str:
    if value is None:
        return ""
    n = float(value)
    if abs(n - round(n)) < 1e-9:
        return str(int(round(n)))
    return (f"{n:.6f}").rstrip("0").rstrip(".")


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return ""
        if value == int(value):
            return str(int(value))
    return str(value).strip()


def _clean_number(value: float) -> int | float:
    if abs(value - round(value)) < 1e-9:
        return int(round(value))
    return round(float(value), 6)


def parse_price(raw: Any) -> float | None:
    if raw is None:
        return None
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        value = float(raw)
        if not math.isfinite(value):
            return None
        return value
    text = unicodedata.normalize("NFKC", str(raw)).strip()
    text = text.lower()
    if text in PLACEHOLDERS:
        return None
    text = text.replace(",", "").replace("，", "")
    text = re.sub(r"[¥￥]|元(?:/米|/件|/吨)?|人民币|含税", "", text).strip()
    text = re.sub(r"\s+", "", text)
    if not text or text in PLACEHOLDERS:
        return None
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", text):
        return None
    value = float(text)
    return value if math.isfinite(value) else None


def normalize_spec_text(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value)).strip()
    text = text.replace("×", "*").replace("✕", "*").replace("✖", "*")
    text = re.sub(r"(?<=\d)\s*[xX]\s*(?=\d)", "*", text)
    text = re.sub(r"\s+", " ", text)
    return text.upper().strip()


def split_model_spec(text: str) -> tuple[str, str] | None:
    if len(text) > 100:
        return None
    match = re.match(r"^([^\s]+)\s+(.+)$", text)
    if not match:
        return None
    model = match.group(1).strip()
    size = re.sub(r"\s+", "", match.group(2))
    if not re.search(r"[A-Z]", model) or not size:
        return None
    return model, size


def _looks_like_header(text: str) -> bool:
    keywords = ("型号", "规格", "单价", "价格", "铜价", "报价", "单位", "备注", "序号", "名称")
    return any(k in text for k in keywords) and not re.search(r"\d", text)


def classify_voltage(spec_text: str, rules: dict[str, Any]) -> tuple[str, str]:
    up = spec_text.upper()
    match = re.search(r"(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)\s*KV", up)
    if match:
        return f"{_trim_num(float(match.group(1)))}/{_trim_num(float(match.group(2)))}kV", "型号明示"
    match = re.search(r"(?<![A-Z0-9.])(\d+(?:\.\d+)?)\s*KV", up)
    if match:
        return f"{_trim_num(float(match.group(1)))}kV", "型号明示"
    model = up.split(None, 1)[0]
    mapping = {str(k).upper(): str(v) for k, v in rules.get("model_levels", {}).items()}
    if model in mapping:
        return mapping[model], "按型号标准推定"
    return "未分类", "无法识别，请在 voltage_rules.json 补充"


_COPPER_PATTERNS = (
    re.compile(r"铜价\s*[:：=＝_\-—~～]?\s*(?:约|为|是)?\s*[¥￥]?\s*([0-9][0-9,]*(?:\.[0-9]+)?)"),
    re.compile(r"(?:^|[^A-Za-z])CU\s*[:：=＝_\-—~～]?\s*([0-9][0-9,]*(?:\.[0-9]+)?)", re.IGNORECASE),
)


def detect_copper_in_text(text: str) -> tuple[float, str] | None:
    normalized = unicodedata.normalize("NFKC", str(text))
    for pattern in _COPPER_PATTERNS:
        match = pattern.search(normalized)
        if match:
            raw = match.group(1)
            try:
                value = float(raw.replace(",", ""))
            except ValueError:
                continue
            if 1000 <= value <= 1000000:
                return _clean_number(value), raw
    return None


def detect_copper_price(filename: str, sheet_names: Iterable[str], cell_texts: Iterable[str]):
    sources: list[tuple[str, float | int, str]] = []
    for source, texts in (("文件名", [Path(filename).stem]), ("工作表名", list(sheet_names)), ("表内文字", list(cell_texts))):
        for text in texts:
            if not isinstance(text, str):
                text = _cell_text(text)
            if not text:
                continue
            if source == "表内文字" and "铜价" not in text and "CU" not in text.upper():
                continue
            hit = detect_copper_in_text(text)
            if hit:
                sources.append((source, hit[0], hit[1]))
                break
    if not sources:
        return None, None, None, []
    chosen_source, chosen_value, chosen_raw = sources[0]
    warnings = []
    for source, value, _raw in sources[1:]:
        if abs(float(value) - float(chosen_value)) > 0.001:
            warnings.append(f"{source}识别到铜价 {value:g}，与{chosen_source}的 {chosen_value:g} 不一致，采用{chosen_source}的数值。")
    return chosen_value, chosen_source, chosen_raw, warnings


def detect_date_label(filename: str) -> tuple[str | None, int]:
    stem = Path(filename).stem
    for match in re.finditer(r"(?<!\d)(\d{1,2})[.．](\d{1,2})(?!\d)", stem):
        month, day = int(match.group(1)), int(match.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}", month * 100 + day
    return None, 999999


def _col_letter(index: int) -> str:
    result = ""
    n = index + 1
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def _load_xls_matrices(data: bytes) -> list[tuple[str, list[list[Any]]]]:
    import xlrd
    book = xlrd.open_workbook(file_contents=data, formatting_info=False, on_demand=True)
    output: list[tuple[str, list[list[Any]]]] = []
    try:
        for name in book.sheet_names():
            sheet = book.sheet_by_name(name)
            max_row = -1
            for r in range(sheet.nrows - 1, -1, -1):
                if any(_cell_text(v) for v in sheet.row_values(r)):
                    max_row = r
                    break
            if max_row < 0:
                output.append((name, []))
                continue
            max_col = -1
            for c in range(sheet.ncols - 1, -1, -1):
                if any(_cell_text(v) for v in sheet.col_values(c, 0, max_row + 1)):
                    max_col = c
                    break
            if max_col < 0:
                output.append((name, []))
                continue
            matrix = [[sheet.cell_value(r, c) for c in range(max_col + 1)] for r in range(max_row + 1)]
            output.append((name, matrix))
    finally:
        book.release_resources()
    return output


def _load_xlsx_matrices(data: bytes) -> list[tuple[str, list[list[Any]]]]:
    from openpyxl import load_workbook
    book = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    output: list[tuple[str, list[list[Any]]]] = []
    try:
        for sheet in book.worksheets:
            rows = [list(row) for row in sheet.iter_rows(values_only=True)]
            while rows and not any(_cell_text(v) for v in rows[-1]):
                rows.pop()
            max_col = -1
            for row in rows:
                for c in range(len(row) - 1, -1, -1):
                    if _cell_text(row[c]):
                        if c > max_col:
                            max_col = c
                        break
            if max_col >= 0:
                rows = [list(row[: max_col + 1]) + [None] * max(0, max_col + 1 - len(row)) for row in rows]
            output.append((sheet.title, rows))
    finally:
        book.close()
    return output


def _extract_records(matrix: list[list[Any]], sheet_name: str, rules: dict[str, Any]):
    warnings: list[str] = []
    if not matrix:
        return [], warnings
    max_row = len(matrix) - 1
    max_col = max(len(row) for row in matrix) - 1
    if max_col < 1:
        return [], warnings

    def cell(r: int, c: int):
        row = matrix[r]
        return row[c] if c < len(row) else None

    pair_starts: list[int] = []
    c = 0
    while c < max_col:
        spec_total = 0
        priced = 0
        for r in range(max_row + 1):
            raw = cell(r, c)
            if not isinstance(raw, str) or not raw.strip():
                continue
            norm = normalize_spec_text(raw)
            if _looks_like_header(norm) or split_model_spec(norm) is None:
                continue
            spec_total += 1
            if parse_price(cell(r, c + 1)) is not None:
                priced += 1
        if spec_total >= 2 and priced >= max(2, math.ceil(spec_total * 0.5)):
            pair_starts.append(c)
            c += 2
        else:
            c += 1
    if not pair_starts:
        return [], warnings

    records: list[dict[str, Any]] = []
    unreadable = 0
    for c in pair_starts:
        for r in range(max_row + 1):
            raw_spec = cell(r, c)
            if not isinstance(raw_spec, str) or not raw_spec.strip():
                continue
            spec_text = normalize_spec_text(raw_spec)
            if _looks_like_header(spec_text):
                continue
            split = split_model_spec(spec_text)
            if split is None:
                continue
            raw_price = cell(r, c + 1)
            price = parse_price(raw_price)
            price_text = _cell_text(raw_price)
            if price is None and price_text and price_text.lower() not in PLACEHOLDERS:
                unreadable += 1
                if unreadable <= 3:
                    warnings.append(f"{sheet_name}!{_col_letter(c + 1)}{r + 1} 单价格式无法识别：{price_text[:30]}")
                continue
            model, size = split
            voltage, basis = classify_voltage(spec_text, rules)
            records.append({
                "sheet": sheet_name,
                "voltage": voltage,
                "voltage_basis": basis,
                "model": model,
                "spec": size,
                "spec_text": f"{model} {size}",
                "unit_price": None if price is None else _clean_number(price),
                "is_zero": price is not None and abs(price) < 1e-12,
                "source_row": r + 1,
                "source_col": _col_letter(c),
                "source_price_col": _col_letter(c + 1),
                "pair_index": c // 2,
            })
    if unreadable > 3:
        warnings.append(f"{sheet_name} 共有 {unreadable} 个单价格式无法识别，已跳过。")
    return records, warnings


def _friendly_error(exc: Exception) -> str:
    message = str(exc)
    lower = message.lower()
    if "unsupported format" in lower or "corrupt" in lower or "not a zip" in lower or "badzip" in lower:
        return "无法解析工作簿：文件可能损坏、加密，或并非有效的 .xls / .xlsx 文件。"
    if "password" in lower or "encrypt" in lower:
        return "工作簿已加密，请先解除密码后再导入。"
    return f"解析失败：{message[:160]}"


def _public_file(info: dict[str, Any]) -> dict[str, Any]:
    return {k: v for k, v in info.items() if k not in {"records", "sheet_stats"}} | {"sheet_names": [s["name"] for s in info.get("sheet_stats", [])]}


def parse_workbook(data: bytes, filename: str, mtime: float | None = None, rules: dict[str, Any] | None = None, size: int | None = None):
    started = time.perf_counter()
    rules = rules or load_rules()
    name = Path(filename).name
    date_label, date_sort = detect_date_label(name)
    info: dict[str, Any] = {
        "name": name, "size": int(size if size is not None else len(data)), "mtime": mtime,
        "date_label": date_label, "date_sort": date_sort,
        "copper_price": None, "copper_source": None, "copper_raw": None,
        "status": "error", "error": None, "warnings": [],
        "records": [], "sheet_stats": [], "valid_count": 0, "zero_count": 0, "missing_count": 0, "record_count": 0,
        "duration_ms": 0,
    }
    try:
        ext = Path(name).suffix.lower()
        if ext not in EXCEL_EXTENSIONS:
            raise ValueError(f"不支持的文件类型：{ext or '无扩展名'}，仅支持 .xls / .xlsx")
        if not data:
            raise ValueError("文件内容为空")
        matrices = _load_xls_matrices(data) if ext == ".xls" else _load_xlsx_matrices(data)
        cell_texts = [v for _sheet, matrix in matrices for row in matrix for v in row if isinstance(v, str) and v.strip()]
        copper, copper_source, copper_raw, copper_warnings = detect_copper_price(name, [s for s, _m in matrices], cell_texts)
        info["copper_price"] = copper
        info["copper_source"] = copper_source
        info["copper_raw"] = copper_raw
        warnings = list(copper_warnings)
        records: list[dict[str, Any]] = []
        sheet_stats: list[dict[str, Any]] = []
        for sheet_name, matrix in matrices:
            sheet_records, sheet_warnings = _extract_records(matrix, sheet_name, rules)
            warnings.extend(sheet_warnings)
            sheet_stats.append({"name": sheet_name, "rows": len(matrix), "cols": max((len(r) for r in matrix), default=0), "records": len(sheet_records)})
            records.extend(sheet_records)
        seen: set[tuple[str, str]] = set()
        deduped: list[dict[str, Any]] = []
        duplicates = 0
        for record in records:
            key = (record["sheet"], record["spec_text"])
            if key in seen:
                duplicates += 1
                continue
            seen.add(key)
            deduped.append(record)
        if duplicates:
            warnings.append(f"表内出现 {duplicates} 个重复的“页签 + 规格”，分析时保留首次出现的一条。")
        records = deduped
        info["records"] = records
        info["sheet_stats"] = sheet_stats
        info["record_count"] = len(records)
        info["valid_count"] = sum(1 for r in records if r["unit_price"] is not None and r["unit_price"] > 0)
        info["zero_count"] = sum(1 for r in records if r["is_zero"])
        info["missing_count"] = sum(1 for r in records if r["unit_price"] is None)
        if copper is None:
            warnings.append("未识别到铜价：文件名、工作表名或表内“铜价”字段均未找到；规格报价仍会保留，但不参与铜价规律拟合。")
        if not records:
            warnings.append("未识别到任何“规格 + 单价”成对数据。")
        if not records:
            info["status"] = "error"
            info["error"] = "未识别到任何“规格 + 单价”成对数据。"
        elif warnings:
            info["status"] = "warning"
        else:
            info["status"] = "ok"
        info["warnings"] = warnings
    except Exception as exc:
        info["error"] = _friendly_error(exc)
        info["status"] = "error"
    info["duration_ms"] = round((time.perf_counter() - started) * 1000, 1)
    return info


def _safe_round(value: float | None, digits: int = 6) -> float | None:
    if value is None or not math.isfinite(float(value)):
        return None
    return round(float(value), digits)


def _ols(points: list[dict[str, Any]]) -> tuple[float | None, float | None, float | None, float | None]:
    n = len(points)
    if n < 2:
        return None, None, None, None
    mean_x = sum(p["copper"] for p in points) / n
    mean_y = sum(p["price"] for p in points) / n
    sxx = sum((p["copper"] - mean_x) ** 2 for p in points)
    if sxx <= 0:
        return None, None, None, None
    sxy = sum((p["copper"] - mean_x) * (p["price"] - mean_y) for p in points)
    slope = sxy / sxx
    intercept = mean_y - slope * mean_x
    ss_tot = sum((p["price"] - mean_y) ** 2 for p in points)
    ss_res = sum((p["price"] - (intercept + slope * p["copper"])) ** 2 for p in points)
    r2 = None if ss_tot <= 1e-18 else max(0.0, min(1.0, 1.0 - ss_res / ss_tot))
    return slope, intercept, r2, mean_y


def _compute_stats(points: list[dict[str, Any]], zero_count: int, missing_count: int, absent_count: int, quote_count: int) -> dict[str, Any]:
    points = sorted(points, key=lambda p: (p["copper"], p["date_sort"], p["file"]))
    slope, intercept, r2, mean_price = _ols(points)
    slope_per_1000 = slope * 1000.0 if slope is not None else None
    groups: dict[float, list[dict[str, Any]]] = defaultdict(list)
    for p in points:
        groups[p["copper"]].append(p)
    max_abs, abs_copper = 0.0, None
    max_pct, pct_copper = 0.0, None
    for copper, group in groups.items():
        prices = [p["price"] for p in group]
        spread = max(prices) - min(prices)
        if len(prices) > 1 and spread > max_abs + 1e-9:
            max_abs, abs_copper = spread, copper
        base = min(prices)
        pct = spread / base if len(prices) > 1 and base > 0 else 0.0
        if pct > max_pct + 1e-12:
            max_pct, pct_copper = pct, copper
    low_x = min(groups) if groups else None
    high_x = max(groups) if groups else None
    low_group = sorted(groups[low_x], key=lambda p: (p["date_sort"], p["file"])) if low_x is not None else []
    high_group = sorted(groups[high_x], key=lambda p: (p["date_sort"], p["file"])) if high_x is not None else []
    low_point = low_group[-1] if low_group else None
    high_point = high_group[-1] if high_group else None
    prices = [p["price"] for p in points]
    same_spread = max_abs
    if not points:
        note = "缺少铜价或有效报价，无法拟合"
    elif slope_per_1000 is None:
        note = "有效报价不足或铜价无变化，无法拟合"
    elif same_spread > 1e-9 and (r2 is None or r2 < 0.95):
        note = "同铜价价差明显，除铜价外还有调价因素"
    elif same_spread > 1e-9:
        note = "整体随铜价线性变化，同铜价偶有调价"
    elif r2 is not None and r2 >= 0.99:
        note = "与铜价高度线性，同铜价无价差"
    elif r2 is not None and r2 >= 0.9:
        note = "与铜价强线性，存在少量非铜价调整"
    else:
        note = "铜价解释力一般，建议结合同铜价价差判断"
    return {
        "quote_count": quote_count,
        "valid_count": len(points),
        "zero_count": zero_count,
        "missing_count": missing_count,
        "absent_count": absent_count,
        "mean_price": _safe_round(mean_price, 4),
        "min_price": min(prices) if prices else None,
        "max_price": max(prices) if prices else None,
        "copper_min": low_x,
        "copper_max": high_x,
        "copper_span": (high_x - low_x) if low_x is not None and high_x is not None else None,
        "price_at_min_copper": low_point["price"] if low_point else None,
        "price_at_max_copper": high_point["price"] if high_point else None,
        "copper_for_min_price": low_point["copper"] if low_point else None,
        "copper_for_max_price": high_point["copper"] if high_point else None,
        "price_change": (high_point["price"] - low_point["price"]) if low_point and high_point else None,
        "price_change_pct": ((high_point["price"] - low_point["price"]) / low_point["price"]) if low_point and high_point and low_point["price"] > 0 else None,
        "same_copper_spread": _safe_round(max_abs, 4),
        "same_copper_spread_copper": abs_copper,
        "same_copper_spread_pct": _safe_round(max_pct, 8),
        "same_copper_spread_pct_copper": pct_copper,
        "slope_per_1000": _safe_round(slope_per_1000, 6),
        "intercept": _safe_round(intercept, 6),
        "r2": _safe_round(r2, 8),
        "trend_note": note,
    }


def build_summary(files: Iterable[dict[str, Any]], rules: dict[str, Any] | None = None) -> dict[str, Any]:
    rules = rules or load_rules()
    file_list = list(files.values()) if isinstance(files, dict) else list(files)
    valid_files = sorted(
        [f for f in file_list if f.get("records")],
        key=lambda f: (f.get("date_sort") or 999999, float(f.get("copper_price") or 9e18), f.get("name", "")),
    )
    error_files = sorted([f for f in file_list if not f.get("records")], key=lambda f: f.get("name", ""))
    all_files = valid_files + error_files
    quotes = [_public_file(f) for f in valid_files]
    quote_names = [f["name"] for f in valid_files]
    items_by_key: dict[str, dict[str, Any]] = {}
    order = 0
    for f in valid_files:
        for record in f["records"]:
            key = f"{record['sheet']}\x1f{record['spec_text']}"
            item = items_by_key.get(key)
            if item is None:
                item = {
                    "id": f"i{len(items_by_key) + 1:05d}", "key": key, "sheet": record["sheet"],
                    "voltage": record["voltage"], "voltage_basis": record["voltage_basis"],
                    "model": record["model"], "spec": record["spec"], "spec_text": record["spec_text"],
                    "order_hint": order, "prices": {}, "meta": {}, "_points": [],
                }
                order += 1
                items_by_key[key] = item
            price = record["unit_price"]
            item["prices"][f["name"]] = price
            item["meta"][f["name"]] = {"row": record["source_row"], "col": record["source_price_col"], "sheet": record["sheet"]}
            if price is not None and price > 0 and f.get("copper_price") is not None:
                item["_points"].append({"copper": float(f["copper_price"]), "price": float(price), "file": f["name"], "date": f.get("date_label") or "—", "date_sort": f.get("date_sort") or 999999})

    level_order = list(rules.get("level_order", []))
    level_rank = {name: i for i, name in enumerate(level_order)}

    def level_key(level: str):
        if level in level_rank:
            return (0, level_rank[level], level)
        if level == "未分类":
            return (3, 0, level)
        match = re.search(r"\d+(?:\.\d+)?", level)
        return (1, float(match.group(0)) if match else 0.0, level)

    items = sorted(items_by_key.values(), key=lambda it: (level_key(it["voltage"]), it["order_hint"]))
    rendered_items: list[dict[str, Any]] = []
    level_counts: dict[str, int] = defaultdict(int)
    for idx, item in enumerate(items):
        point_count = len(item["_points"])
        zero_count = sum(1 for v in item["prices"].values() if v == 0)
        missing_count = sum(1 for v in item["prices"].values() if v is None)
        absent_count = max(0, len(quote_names) - len(item["prices"]))
        stats = _compute_stats(item["_points"], zero_count, missing_count, absent_count, len(item["prices"]))
        item["order"] = idx
        item["stats"] = stats
        item["points"] = sorted(item["_points"], key=lambda p: (p["copper"], p["date_sort"], p["file"]))
        del item["_points"]
        rendered_items.append(item)
        level_counts[item["voltage"]] += 1

    copper_levels = sorted({float(f["copper_price"]) for f in valid_files if f.get("copper_price") is not None})
    alerts = []
    for f in error_files:
        alerts.append({"file": f["name"], "level": "error", "message": f.get("error") or "解析失败"})
    for f in valid_files:
        for warning in f.get("warnings", []):
            alerts.append({"file": f["name"], "level": "warning", "message": warning})
    totals = {
        "files_all": len(all_files), "files_valid": len(valid_files),
        "files_ok": sum(1 for f in all_files if f.get("status") == "ok"),
        "files_warning": sum(1 for f in all_files if f.get("status") == "warning"),
        "files_error": sum(1 for f in all_files if f.get("status") == "error"),
        "records": sum(int(f.get("record_count", len(f.get("records", [])))) for f in valid_files),
        "valid_quotes": sum(int(f.get("valid_count", 0)) for f in valid_files),
        "zero_quotes": sum(int(f.get("zero_count", 0)) for f in valid_files),
        "missing_quotes": sum(int(f.get("missing_count", 0)) for f in valid_files),
        "items": len(rendered_items), "copper_levels": len(copper_levels),
        "copper_min": copper_levels[0] if copper_levels else None,
        "copper_max": copper_levels[-1] if copper_levels else None,
    }
    return {
        "version": APP_VERSION,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "files": [_public_file(f) for f in all_files],
        "quotes": quotes, "items": rendered_items, "copper_levels": copper_levels,
        "voltage_levels": [{"name": name, "count": level_counts[name]} for name in sorted(level_counts, key=level_key)],
        "alerts": alerts, "totals": totals,
        "rules": {"level_order": level_order, "level_notes": rules.get("level_notes", {}), "model_levels": rules.get("model_levels", {}), "note": rules.get("note", "")},
    }


def collect_directory(directory: str | Path, rules: dict[str, Any] | None = None, recursive: bool = False) -> dict[str, Any]:
    rules = rules or load_rules()
    root = Path(directory)
    pattern = "**/*" if recursive else "*"
    files: dict[str, dict[str, Any]] = {}
    for path in sorted(root.glob(pattern)):
        if not path.is_file() or path.suffix.lower() not in EXCEL_EXTENSIONS:
            continue
        info = parse_workbook(path.read_bytes(), path.name, path.stat().st_mtime, rules, path.stat().st_size)
        files[path.name.lower()] = info
    return build_summary(files, rules)


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="江南红本铜价单价解析核心")
    parser.add_argument("directory")
    parser.add_argument("--recursive", action="store_true")
    args = parser.parse_args()
    summary = collect_directory(args.directory, recursive=args.recursive)
    print(json.dumps(summary["totals"], ensure_ascii=False, indent=2))