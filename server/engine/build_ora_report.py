from __future__ import annotations

import json
import math
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from calendar import monthrange
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel


BASE = Path(os.environ.get("ORA_BASE", "/input"))
WORK = Path(os.environ.get("ORA_WORK", "/work"))
OUT_DIR = WORK / "outputs"

TEMPLATE = BASE / "ora外送周报模版.xlsx"
PREVIOUS = BASE / "ORA外送周报_6.8-6.14.xlsx"

START = pd.Timestamp(os.environ.get("ORA_START", "2026-06-15"))
END = pd.Timestamp(os.environ.get("ORA_END", "2026-06-21"))
PREV_START = pd.Timestamp(os.environ.get("ORA_PREV_START", START - pd.Timedelta(days=7)))
PREV_END = pd.Timestamp(os.environ.get("ORA_PREV_END", END - pd.Timedelta(days=7)))


def sheet_label(start: pd.Timestamp, end: pd.Timestamp) -> str:
    return f"{start.month}.{start.day}-{end.month}.{end.day}"


def export_label(start: pd.Timestamp, end: pd.Timestamp) -> str:
    is_full_month_range = (
        start.day == 1
        and end.day == monthrange(end.year, end.month)[1]
        and end >= start
    )
    if is_full_month_range:
        if start.year == end.year and start.month == end.month:
            return f"{start.month}月"
        if start.year == end.year:
            return f"{start.month}-{end.month}月"
        return f"{start.year}.{start.month}-{end.year}.{end.month}月"
    return sheet_label(start, end)


CURRENT_SHEET = os.environ.get("ORA_CURRENT_SHEET", sheet_label(START, END))
PREVIOUS_SHEET = os.environ.get("ORA_PREVIOUS_SHEET", sheet_label(PREV_START, PREV_END))
PROMO_COMPARISON_SHEET = "双平台推广"
PERIOD_DAYS = int((END - START).days) + 1
TEMPLATE_CURRENT_LABELS = ("6.15-6.21",)
TEMPLATE_PREVIOUS_LABELS = ("6.8-6.14",)
EXCLUDED_STORE_CODES = {"OSZ01"}  # 深圳湾文化广场，已闭店


@dataclass
class Store:
    name_full: str
    ele_id: str
    mt_id: str
    name: str
    code: str


_EXCEL_CACHE: dict[tuple[str, tuple[tuple[str, str], ...]], Any] = {}


def _excel_cache_key(name: str, kwargs: dict[str, Any]) -> tuple[str, tuple[tuple[str, str], ...]]:
    return name, tuple(sorted((key, repr(value)) for key, value in kwargs.items()))


def _copy_excel_data(value: Any) -> Any:
    if isinstance(value, pd.DataFrame):
        return value.copy()
    if isinstance(value, dict):
        return {key: df.copy() if isinstance(df, pd.DataFrame) else df for key, df in value.items()}
    return value


def read_excel(name: str, **kwargs) -> pd.DataFrame:
    key = _excel_cache_key(name, kwargs)
    if key not in _EXCEL_CACHE:
        _EXCEL_CACHE[key] = pd.read_excel(BASE / name, **kwargs)
    return _copy_excel_data(_EXCEL_CACHE[key])


def read_excel_columns(
    name: str,
    columns: dict[str, list[str]],
    sheet_name: str | int = 0,
    header_rows: int = 30,
    optional_columns: dict[str, list[str]] | None = None,
) -> pd.DataFrame:
    """Read selected columns from an xlsx sheet by matching business header text."""
    optional_columns = optional_columns or {}
    all_columns = {**columns, **optional_columns}
    key = _excel_cache_key(
        f"columns:{name}",
        {
            "sheet_name": sheet_name,
            "columns": tuple((target, tuple(aliases)) for target, aliases in columns.items()),
            "optional_columns": tuple((target, tuple(aliases)) for target, aliases in optional_columns.items()),
        },
    )
    if key in _EXCEL_CACHE:
        return _copy_excel_data(_EXCEL_CACHE[key])

    wb = load_workbook(BASE / name, read_only=True, data_only=True)
    try:
        ws = wb[sheet_name] if isinstance(sheet_name, str) else wb.worksheets[int(sheet_name)]
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        header_row: int | None = None
        selected: dict[str, int] = {}
        normalized_aliases = {
            target: [norm_header(alias) for alias in aliases]
            for target, aliases in all_columns.items()
        }
        best_candidate: dict[str, int] = {}
        best_headers: list[str] = []
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=header_rows, values_only=True), start=1):
            header_map = {
                norm_header(value): idx
                for idx, value in enumerate(row)
                if norm_header(value)
            }
            candidate: dict[str, int] = {}
            for target, aliases in normalized_aliases.items():
                for alias in aliases:
                    if alias in header_map:
                        candidate[target] = header_map[alias]
                        break
            if len(candidate) > len(best_candidate):
                best_candidate = candidate
                best_headers = [cell_text(value) for value in row if cell_text(value)]
            if all(target in candidate for target in columns):
                header_row = row_idx
                selected = candidate
                break
        if header_row is None:
            missing = ", ".join(target for target in columns if target not in best_candidate)
            actual = ", ".join(best_headers[:40]) or "未识别到表头"
            raise KeyError(f"{name} 缺少必要表头：{missing}；实际识别到：{actual}")

        rows: list[dict[str, Any]] = []
        min_idx = min(selected.values())
        max_idx = max(selected.values())
        empty_tail = 0
        for row in ws.iter_rows(min_row=header_row + 1, min_col=min_idx + 1, max_col=max_idx + 1, values_only=True):
            record: dict[str, Any] = {}
            non_empty = False
            for target, idx in selected.items():
                local_idx = idx - min_idx
                value = row[local_idx] if local_idx < len(row) else None
                record[target] = value
                if value not in (None, ""):
                    non_empty = True
            if non_empty:
                empty_tail = 0
                rows.append(record)
            else:
                empty_tail += 1
                if empty_tail >= 2000:
                    break
    finally:
        wb.close()

    result = pd.DataFrame(rows, columns=[target for target in all_columns if target in selected])
    _EXCEL_CACHE[key] = result
    return result.copy()


@dataclass(frozen=True)
class CachedCell:
    value: Any = None


class CachedWorksheet:
    def __init__(self, worksheet) -> None:
        self.title = worksheet.title
        values: list[tuple[Any, ...]] = []
        last_row = 0
        last_col = 0
        for row_idx, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            row_values = tuple(row)
            values.append(row_values)
            for col_idx, value in enumerate(row_values, start=1):
                if value not in (None, ""):
                    last_row = row_idx
                    last_col = max(last_col, col_idx)
        self._values = [tuple(row[:last_col]) for row in values[:last_row]] if last_row else []
        self.max_row = max(len(self._values), 1)
        self.max_column = max(last_col, 1)

    def cell(self, row: int, column: int) -> CachedCell:
        row_idx = row - 1
        col_idx = column - 1
        if 0 <= row_idx < len(self._values):
            row_values = self._values[row_idx]
            if 0 <= col_idx < len(row_values):
                return CachedCell(row_values[col_idx])
        return CachedCell()

    def iter_rows(
        self,
        min_row: int | None = None,
        max_row: int | None = None,
        min_col: int | None = None,
        max_col: int | None = None,
        values_only: bool = False,
    ):
        start_row = min_row or 1
        end_row = max_row or self.max_row
        start_col = min_col or 1
        end_col = max_col or self.max_column
        for row_idx in range(start_row, end_row + 1):
            cells = [self.cell(row_idx, col_idx) for col_idx in range(start_col, end_col + 1)]
            if values_only:
                yield tuple(cell.value for cell in cells)
            else:
                yield tuple(cells)


class CachedWorkbook:
    def __init__(self, workbook) -> None:
        self._workbook = workbook
        self.sheetnames = list(workbook.sheetnames)
        self._states = {ws.title: getattr(ws, "sheet_state", "visible") for ws in workbook.worksheets}
        self._cache: dict[str, CachedWorksheet] = {}

    def __getitem__(self, sheet_name: str) -> CachedWorksheet:
        if sheet_name not in self._cache:
            self._cache[sheet_name] = CachedWorksheet(self._workbook[sheet_name])
        return self._cache[sheet_name]

    @property
    def worksheets(self) -> list[CachedWorksheet]:
        return [self[name] for name in self.sheetnames]

    def sheet_state_for(self, sheet_name: str) -> str:
        return self._states.get(sheet_name, "visible")

    def close(self) -> None:
        self._workbook.close()


def norm_id(value: Any) -> str:
    if pd.isna(value):
        return ""
    try:
        return str(int(float(value)))
    except Exception:
        return str(value).strip()


def norm_store_name(value: Any) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip().lower()
    text = text.replace("（", "(").replace("）", ")")
    text = re.sub(r"ora\s*coffee", "", text, flags=re.IGNORECASE)
    text = text.replace("咖啡", "").replace("店", "")
    return re.sub(r"[\s·•\.\-_/\\()（）【】\[\]{}]+", "", text)


def to_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.replace("--", 0), errors="coerce").fillna(0)


def parse_date_series(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_datetime(series.astype("Int64").astype(str), format="%Y%m%d", errors="coerce")
    return pd.to_datetime(series, errors="coerce")


def period_rows(df: pd.DataFrame, date_col: str, start: pd.Timestamp, end: pd.Timestamp) -> pd.DataFrame:
    dates = parse_date_series(df[date_col])
    mask = (dates >= start) & (dates <= end)
    out = df.loc[mask].copy()
    out["_date"] = dates.loc[mask].to_numpy()
    return out


def current_rows(df: pd.DataFrame, date_col: str) -> pd.DataFrame:
    return period_rows(df, date_col, START, END)


def safe_div(num: Any, den: Any) -> float | None:
    try:
        n = float(num)
        d = float(den)
    except Exception:
        return None
    if not math.isfinite(n) or not math.isfinite(d) or abs(d) < 1e-12:
        return None
    return n / d


def scalar_num(value: Any) -> float:
    try:
        result = float(pd.to_numeric(value, errors="coerce"))
    except Exception:
        return 0.0
    return result if math.isfinite(result) else 0.0


def growth(cur: Any, prev: Any) -> float | None:
    div = safe_div(cur, prev)
    return None if div is None else div - 1


def diff(cur: Any, prev: Any) -> float | None:
    try:
        if cur is None or prev is None:
            return None
        return float(cur) - float(prev)
    except Exception:
        return None


def pct(value: Any) -> float:
    if pd.isna(value) or value in ("", "-"):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value) if abs(float(value)) <= 1 else float(value) / 100
    text = str(value).strip().replace("+", "")
    if text in ("", "-"):
        return 0.0
    if text.endswith("%"):
        return float(text[:-1]) / 100
    try:
        number = float(text)
        return number if abs(number) <= 1 else number / 100
    except Exception:
        return 0.0


def write(cell, value: Any) -> None:
    if isinstance(value, float) and not math.isfinite(value):
        value = None
    cell.value = value


def clean_error_value(value: Any) -> Any:
    if isinstance(value, str) and value.startswith("#"):
        return None
    return value


def get_prev(ws, row: int, col: int) -> Any:
    return ws.cell(row, col).value


def parse_open_date_value(value: Any) -> date | None:
    if value is None:
        return None
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and math.isfinite(float(value)):
        try:
            return from_excel(value).date()
        except Exception:
            return None
    text = str(value).strip()
    if not text or text.startswith("#"):
        return None
    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return None
    return pd.Timestamp(parsed).date()


SECTION_TITLES = ("营业数据", "流量数据", "推广数据", "门店评分", "业绩", "客单折扣")


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def sheet_store_row_maps(sheet, start: int, end: int, code_col: int, name_col: int) -> tuple[dict[str, int], dict[str, int]]:
    by_code: dict[str, int] = {}
    by_name: dict[str, int] = {}
    for row in range(start, end + 1):
        code = str(sheet.cell(row, code_col).value or "").strip()
        name = norm_store_name(sheet.cell(row, name_col).value)
        if code:
            by_code.setdefault(code, row)
        if name:
            by_name.setdefault(name, row)
    return by_code, by_name


def find_text_row(sheet, candidates: list[str], start_row: int = 1, end_row: int | None = None, max_col: int | None = None) -> int | None:
    last_row = min(end_row or sheet.max_row or 1, sheet.max_row or 1)
    last_col = min(max_col or sheet.max_column or 1, sheet.max_column or 1)
    normalized = [norm_header(candidate) for candidate in candidates]
    for row in range(start_row, last_row + 1):
        for col in range(1, last_col + 1):
            text = norm_header(sheet.cell(row, col).value)
            if text and any(candidate in text for candidate in normalized):
                return row
    return None


def titled_store_row_maps(
    sheet,
    title_candidates: list[str],
    fallback_start: int,
    fallback_end: int,
    code_col: int,
    name_col: int,
) -> tuple[dict[str, int], dict[str, int]]:
    title_row = find_text_row(sheet, title_candidates, max_col=8)
    if not title_row:
        return sheet_store_row_maps(sheet, fallback_start, fallback_end, code_col, name_col)

    header_row = None
    for row in range(title_row + 1, min(title_row + 8, sheet.max_row or title_row) + 1):
        if cell_text(sheet.cell(row, code_col).value) in {"店号", "门店"}:
            header_row = row
            break
    if not header_row:
        return sheet_store_row_maps(sheet, fallback_start, fallback_end, code_col, name_col)

    start = header_row + 1
    end = start - 1
    seen = False
    for row in range(start, min(start + 80, sheet.max_row or start) + 1):
        code = cell_text(sheet.cell(row, code_col).value)
        name = norm_store_name(sheet.cell(row, name_col).value)
        if not code and not name:
            if seen:
                break
            continue
        seen = True
        end = row
    if end < start:
        return sheet_store_row_maps(sheet, fallback_start, fallback_end, code_col, name_col)
    return sheet_store_row_maps(sheet, start, end, code_col, name_col)


def find_section_title_row(sheet, title: str) -> int | None:
    max_col = min(sheet.max_column or 1, 8)
    for row in range(1, (sheet.max_row or 1) + 1):
        for col in range(1, max_col + 1):
            if cell_text(sheet.cell(row, col).value) == title:
                return row
    return None


def find_next_section_title_row(sheet, section_row: int) -> int | None:
    max_col = min(sheet.max_column or 1, 8)
    for row in range(section_row + 1, (sheet.max_row or 1) + 1):
        for col in range(1, max_col + 1):
            if cell_text(sheet.cell(row, col).value) in SECTION_TITLES:
                return row
    return None


def find_section_header_row(sheet, title: str, fallback: int, code_col: int = 2, name_col: int = 3) -> int:
    section_row = find_section_title_row(sheet, title)
    if not section_row:
        return max(fallback - 1, 1)
    next_section = find_next_section_title_row(sheet, section_row) or ((sheet.max_row or section_row) + 1)
    for row in range(section_row + 1, next_section):
        if cell_text(sheet.cell(row, code_col).value) == "店号" and cell_text(sheet.cell(row, name_col).value) == "店名":
            return row
    return max(fallback - 1, section_row + 1)


def find_section_total_row(sheet, title: str, fallback: int) -> int:
    return find_section_total_row_or_none(sheet, title) or fallback


def find_section_total_row_or_none(sheet, title: str) -> int | None:
    section_row = find_section_title_row(sheet, title)
    if not section_row:
        return None
    next_section = find_next_section_title_row(sheet, section_row) or ((sheet.max_row or section_row) + 1)
    for row in range(section_row + 1, next_section):
        for col in range(1, 5):
            if cell_text(sheet.cell(row, col).value) == "总计":
                return row
    return None


def contiguous_store_end(sheet, start: int, limit: int, code_col: int, name_col: int) -> int:
    end = start - 1
    seen = False
    for row in range(start, max(start, limit) + 1):
        code = cell_text(sheet.cell(row, code_col).value)
        name = norm_store_name(sheet.cell(row, name_col).value)
        label_values = {cell_text(sheet.cell(row, col).value) for col in range(1, min(sheet.max_column, 5) + 1)}
        if "总计" in label_values or "合计" in label_values:
            break
        if code and code != "店号" or name and name != "店名":
            seen = True
            end = row
            continue
        if seen:
            break
    return end


def section_store_row_maps(
    sheet,
    title: str,
    fallback_start: int,
    fallback_end: int,
    code_col: int = 2,
    name_col: int = 3,
) -> tuple[dict[str, int], dict[str, int]]:
    section_row = find_section_title_row(sheet, title)
    if not section_row:
        return sheet_store_row_maps(sheet, fallback_start, fallback_end, code_col, name_col)
    header_row = find_section_header_row(sheet, title, fallback_start, code_col, name_col)
    total_row = find_section_total_row_or_none(sheet, title)
    next_section = find_next_section_title_row(sheet, section_row) or ((sheet.max_row or section_row) + 1)
    start = header_row + 1
    if total_row:
        end = min(total_row - 1, next_section - 1)
    else:
        end = contiguous_store_end(sheet, start, next_section - 1, code_col, name_col)
    if end < start:
        return sheet_store_row_maps(sheet, fallback_start, fallback_end, code_col, name_col)
    return sheet_store_row_maps(sheet, start, end, code_col, name_col)


def matched_row_by_store(store: Store, by_code: dict[str, int], by_name: dict[str, int]) -> int | None:
    return (
        by_code.get(store.code)
        or by_name.get(norm_store_name(store.name))
        or by_name.get(norm_store_name(store.name_full))
    )


def matched_row_by_code_name(code: Any, name: Any, by_code: dict[str, int], by_name: dict[str, int]) -> int | None:
    code_key = str(code or "").strip()
    name_key = norm_store_name(name)
    return by_code.get(code_key) or by_name.get(name_key)


def store_code_by_sheet_row(sheet, row: int, stores: list[Store], code_col: int, name_col: int) -> str:
    known_codes = {store.code for store in stores}
    code = str(sheet.cell(row, code_col).value or "").strip()
    if code in known_codes:
        return code
    name = norm_store_name(sheet.cell(row, name_col).value)
    by_name: dict[str, str] = {}
    for store in stores:
        by_name[norm_store_name(store.name)] = store.code
        by_name[norm_store_name(store.name_full)] = store.code
    return by_name.get(name, code)


def delivery_row_maps(sheet, start: int = 3, end: int = 18) -> tuple[dict[str, int], dict[str, int], dict[str, int]]:
    by_mt_id: dict[str, int] = {}
    by_ele_id: dict[str, int] = {}
    by_name: dict[str, int] = {}
    for row in range(start, end + 1):
        mt_id = norm_id(sheet.cell(row, 4).value)
        ele_id = norm_id(sheet.cell(row, 3).value)
        name = norm_store_name(sheet.cell(row, 2).value)
        if mt_id:
            by_mt_id.setdefault(mt_id, row)
        if ele_id:
            by_ele_id.setdefault(ele_id, row)
        if name:
            by_name.setdefault(name, row)
    return by_mt_id, by_ele_id, by_name


def matched_delivery_row(sheet, row: int, maps: tuple[dict[str, int], dict[str, int], dict[str, int]]) -> int | None:
    by_mt_id, by_ele_id, by_name = maps
    mt_id = norm_id(sheet.cell(row, 4).value)
    ele_id = norm_id(sheet.cell(row, 3).value)
    name = norm_store_name(sheet.cell(row, 2).value)
    return by_mt_id.get(mt_id) or by_ele_id.get(ele_id) or by_name.get(name)


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int) -> None:
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for col in range(1, max_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.font:
            dst.font = copy(src.font)
        if src.fill:
            dst.fill = copy(src.fill)
        if src.border:
            dst.border = copy(src.border)
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)


def copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst._style = copy(src._style)
    if src.number_format:
        dst.number_format = src.number_format
    if src.font:
        dst.font = copy(src.font)
    if src.fill:
        dst.fill = copy(src.fill)
    if src.border:
        dst.border = copy(src.border)
    if src.alignment:
        dst.alignment = copy(src.alignment)
    if src.protection:
        dst.protection = copy(src.protection)


def copy_row_template(ws, src_row: int, dst_row: int, max_col: int) -> None:
    copy_row_style(ws, src_row, dst_row, max_col)
    for col in range(1, max_col + 1):
        src = ws.cell(src_row, col)
        dst = ws.cell(dst_row, col)
        value = src.value
        if isinstance(value, str) and value.startswith("="):
            try:
                value = Translator(value, origin=src.coordinate).translate_formula(dst.coordinate)
            except Exception:
                pass
        dst.value = value


def infer_store_city(store: Store) -> str:
    for city in ["北京", "成都", "合肥", "南京", "武汉", "西安", "上海", "深圳", "杭州"]:
        if city in store.name or city in store.name_full:
            return city
    return ""


def set_store_identity(
    ws,
    row: int,
    store: Store,
    code_col: int,
    name_col: int,
    *,
    full_name_col: int | None = None,
    mt_id_col: int | None = None,
    ele_id_col: int | None = None,
    city_col: int | None = None,
    clear_open_col: int | None = None,
) -> None:
    if clear_open_col:
        ws.cell(row, clear_open_col).value = None
    ws.cell(row, code_col).value = store.code
    ws.cell(row, name_col).value = store.name
    if full_name_col:
        ws.cell(row, full_name_col).value = store.name_full
    if mt_id_col:
        ws.cell(row, mt_id_col).value = store.mt_id
    if ele_id_col:
        ws.cell(row, ele_id_col).value = store.ele_id
    if city_col:
        ws.cell(row, city_col).value = infer_store_city(store)


def ordered_store_rows(sheet, by_code: dict[str, int], by_name: dict[str, int], stores: list[Store]) -> list[int]:
    known_codes = {store.code for store in stores}
    known_names = {norm_store_name(store.name) for store in stores} | {norm_store_name(store.name_full) for store in stores}
    rows = set()
    for code, row in by_code.items():
        if code in known_codes:
            rows.add(row)
    for name, row in by_name.items():
        if name in known_names:
            rows.add(row)
    return sorted(rows)


def append_missing_store_rows(
    ws,
    stores: list[Store],
    by_code: dict[str, int],
    by_name: dict[str, int],
    insert_at: int,
    code_col: int,
    name_col: int,
    **identity_kwargs,
) -> int:
    inserted = 0
    existing_rows = sorted(set(by_code.values()) | set(by_name.values()))
    # Use an interior store row as the style source. The final template row may
    # carry a closing bottom border, which must not be repeated on every newly
    # appended store.
    template_row = existing_rows[len(existing_rows) // 2] if existing_rows else max(insert_at - 1, 1)
    for store in stores:
        if matched_row_by_store(store, by_code, by_name):
            continue
        for merged in list(ws.merged_cells.ranges):
            if merged.min_row <= insert_at <= merged.max_row:
                ws.unmerge_cells(str(merged))
        ws.insert_rows(insert_at)
        copy_row_template(ws, template_row, insert_at, ws.max_column)
        set_store_identity(ws, insert_at, store, code_col, name_col, **identity_kwargs)
        by_code[store.code] = insert_at
        by_name[norm_store_name(store.name)] = insert_at
        by_name[norm_store_name(store.name_full)] = insert_at
        insert_at += 1
        inserted += 1
    return inserted


def ensure_section_store_rows(
    ws,
    title: str,
    stores: list[Store],
    fallback_start: int,
    fallback_end: int,
    code_col: int,
    name_col: int,
    **identity_kwargs,
) -> None:
    section_row = find_section_title_row(ws, title)
    if section_row:
        header_row = find_section_header_row(ws, title, fallback_start, code_col, name_col)
        total_row = find_section_total_row_or_none(ws, title)
        next_section = find_next_section_title_row(ws, section_row) or ((ws.max_row or section_row) + 1)
        data_start = header_row + 1
        data_end = (total_row - 1) if total_row else contiguous_store_end(ws, data_start, next_section - 1, code_col, name_col)
    else:
        data_start = fallback_start
        data_end = fallback_end

    active_codes = {store.code for store in stores}
    active_names = {
        norm_store_name(name): store.code
        for store in stores
        for name in (store.name, store.name_full)
    }
    seen_codes: set[str] = set()
    rows_to_delete: list[int] = []
    for row in range(data_start, data_end + 1):
        code = cell_text(ws.cell(row, code_col).value)
        name = norm_store_name(ws.cell(row, name_col).value)
        if not code and not name:
            continue
        matched_code = code if code in active_codes else active_names.get(name)
        if not matched_code or matched_code in seen_codes:
            rows_to_delete.append(row)
            continue
        seen_codes.add(matched_code)
    for row in reversed(rows_to_delete):
        ws.delete_rows(row)

    by_code, by_name = section_store_row_maps(ws, title, fallback_start, fallback_end, code_col, name_col)
    missing = [store for store in stores if not matched_row_by_store(store, by_code, by_name)]
    if not missing:
        return

    section_row = find_section_title_row(ws, title)
    if section_row:
        header_row = find_section_header_row(ws, title, fallback_start, code_col, name_col)
        total_row = find_section_total_row_or_none(ws, title)
        next_section = find_next_section_title_row(ws, section_row) or ((ws.max_row or section_row) + 1)
        if total_row:
            insert_at = total_row
        else:
            end = contiguous_store_end(ws, header_row + 1, next_section - 1, code_col, name_col)
            insert_at = max(end + 1, header_row + 1)
    else:
        insert_at = fallback_end + 1
    append_missing_store_rows(ws, stores, by_code, by_name, insert_at, code_col, name_col, **identity_kwargs)


def ensure_titled_store_rows(
    ws,
    title_candidates: list[str],
    stores: list[Store],
    fallback_start: int,
    fallback_end: int,
    code_col: int,
    name_col: int,
    **identity_kwargs,
) -> None:
    title_row = find_text_row(ws, title_candidates, max_col=8)
    data_start = fallback_start
    data_end = fallback_end
    if title_row:
        header_row = None
        for row in range(title_row + 1, min(title_row + 8, ws.max_row or title_row) + 1):
            if cell_text(ws.cell(row, code_col).value) in {"店号", "门店"}:
                header_row = row
                break
        if header_row:
            data_start = header_row + 1
            data_end = contiguous_store_end(ws, data_start, min(header_row + 100, ws.max_row or header_row), code_col, name_col)

    active_codes = {store.code for store in stores}
    active_names = {
        norm_store_name(name): store.code
        for store in stores
        for name in (store.name, store.name_full)
    }
    seen_codes: set[str] = set()
    rows_to_delete: list[int] = []
    for row in range(data_start, data_end + 1):
        code = cell_text(ws.cell(row, code_col).value)
        name = norm_store_name(ws.cell(row, name_col).value)
        if not code and not name:
            continue
        matched_code = code if code in active_codes else active_names.get(name)
        if not matched_code or matched_code in seen_codes:
            rows_to_delete.append(row)
            continue
        seen_codes.add(matched_code)
    for row in reversed(rows_to_delete):
        ws.delete_rows(row)

    by_code, by_name = titled_store_row_maps(ws, title_candidates, fallback_start, fallback_end, code_col, name_col)
    missing = [store for store in stores if not matched_row_by_store(store, by_code, by_name)]
    if not missing:
        return

    title_row = find_text_row(ws, title_candidates, max_col=8)
    insert_at = fallback_end + 1
    if title_row:
        header_row = None
        for row in range(title_row + 1, min(title_row + 8, ws.max_row or title_row) + 1):
            if cell_text(ws.cell(row, code_col).value) in {"店号", "门店"}:
                header_row = row
                break
        if header_row:
            end = contiguous_store_end(ws, header_row + 1, min(header_row + 100, ws.max_row or header_row), code_col, name_col)
            insert_at = max(end + 1, header_row + 1)
    closing_borders = [copy(ws.cell(insert_at - 1, col).border.bottom) for col in range(1, (ws.max_column or 1) + 1)]
    inserted = append_missing_store_rows(ws, stores, by_code, by_name, insert_at, code_col, name_col, **identity_kwargs)
    if inserted:
        last_row = insert_at + inserted - 1
        for col, bottom in enumerate(closing_borders, start=1):
            if not bottom or not bottom.style:
                continue
            old_border = copy(ws.cell(insert_at - 1, col).border)
            old_border.bottom = None
            ws.cell(insert_at - 1, col).border = old_border
            last_border = copy(ws.cell(last_row, col).border)
            last_border.bottom = bottom
            ws.cell(last_row, col).border = last_border


def ensure_titled_total_row(ws, title: str) -> None:
    title_row = find_text_row(ws, [title], max_col=8)
    if not title_row:
        return
    for row in range(title_row + 1, (ws.max_row or title_row) + 1):
        if cell_text(ws.cell(row, 1).value) == "总计":
            return
        if row > title_row + 1 and any(
            cell_text(ws.cell(row, col).value) == "实付区间订单占比" for col in range(1, 9)
        ):
            break

    header_row = next(
        (row for row in range(title_row + 1, min(title_row + 8, ws.max_row or title_row) + 1)
         if cell_text(ws.cell(row, 2).value) in {"店号", "门店"}),
        None,
    )
    if header_row is None:
        return
    last_store_row = contiguous_store_end(ws, header_row + 1, ws.max_row or header_row, 2, 1)
    total_row = last_store_row + 1
    if any(ws.cell(total_row, col).value is not None for col in range(1, 34)):
        ws.insert_rows(total_row)
    copy_row_style(ws, last_store_row, total_row, 33)
    for col in (1, 13, 24):
        ws.cell(total_row, col).value = "总计"


def ensure_fixed_block_store_rows(
    ws,
    stores: list[Store],
    fallback_start: int,
    fallback_end: int,
    code_col: int,
    name_col: int,
    **identity_kwargs,
) -> None:
    end = contiguous_store_end(ws, fallback_start, max(fallback_end, fallback_start), code_col, name_col)
    if end < fallback_start:
        end = fallback_end

    active_codes = {store.code for store in stores}
    active_names: dict[str, str] = {}
    for store in stores:
        active_names[norm_store_name(store.name)] = store.code
        active_names[norm_store_name(store.name_full)] = store.code

    seen_codes: set[str] = set()
    rows_to_delete: list[int] = []
    for row in range(fallback_start, end + 1):
        code = cell_text(ws.cell(row, code_col).value)
        name = norm_store_name(ws.cell(row, name_col).value)
        matched_code = code if code in active_codes else active_names.get(name)
        if not matched_code or matched_code in seen_codes:
            rows_to_delete.append(row)
            continue
        seen_codes.add(matched_code)

    # Fixed blocks have no total row beneath them. Remove retired or duplicate
    # template rows before appending new stores so the visible block stays exact.
    for row in reversed(rows_to_delete):
        ws.delete_rows(row)

    end = contiguous_store_end(ws, fallback_start, max(fallback_start, end - len(rows_to_delete)), code_col, name_col)
    by_code, by_name = sheet_store_row_maps(ws, fallback_start, end, code_col, name_col)
    insert_at = end + 1
    append_missing_store_rows(ws, stores, by_code, by_name, insert_at, code_col, name_col, **identity_kwargs)


def find_v2_score_header(ws) -> int | None:
    for row in range(1, (ws.max_row or 1) + 1):
        if cell_text(ws.cell(row, 1).value) != "店号" or cell_text(ws.cell(row, 2).value) != "店名":
            continue
        row_text = "|".join(cell_text(ws.cell(row, col).value) for col in range(1, min(ws.max_column, 10) + 1))
        if "美团评分" in row_text and "饿了么评分" in row_text:
            return row
    return None


def delivery_row_bounds(ws) -> tuple[int, int]:
    start = 3
    end = contiguous_store_end(ws, start, max(ws.max_row or start, start), 4, 2)
    return start, max(end, start - 1)


def ensure_delivery_store_rows(ws, stores: list[Store]) -> None:
    start, end = delivery_row_bounds(ws)
    active_mt = {store.mt_id: store.code for store in stores}
    active_ele = {store.ele_id: store.code for store in stores}
    active_names = {
        norm_store_name(name): store.code
        for store in stores
        for name in (store.name, store.name_full)
    }
    seen_codes: set[str] = set()
    rows_to_delete: list[int] = []
    for row in range(start, end + 1):
        mt_id = norm_id(ws.cell(row, 4).value)
        ele_id = norm_id(ws.cell(row, 3).value)
        name = norm_store_name(ws.cell(row, 2).value)
        matched_code = active_mt.get(mt_id) or active_ele.get(ele_id) or active_names.get(name)
        if not matched_code or matched_code in seen_codes:
            rows_to_delete.append(row)
            continue
        seen_codes.add(matched_code)
    for row in reversed(rows_to_delete):
        ws.delete_rows(row)

    start, end = delivery_row_bounds(ws)
    by_mt, by_ele, by_name = delivery_row_maps(ws, start, max(end, start - 1))
    by_code = {store.code: row for store in stores for row in [by_mt.get(store.mt_id) or by_ele.get(store.ele_id) or by_name.get(norm_store_name(store.name_full)) or by_name.get(norm_store_name(store.name))] if row}
    by_name_rows = {norm_store_name(store.name): row for store in stores for row in [by_code.get(store.code)] if row}
    missing = [store for store in stores if store.code not in by_code]
    insert_at = max(end + 1, start)
    for store in missing:
        src_row = max(insert_at - 1, start)
        ws.insert_rows(insert_at)
        copy_row_template(ws, src_row, insert_at, ws.max_column)
        set_store_identity(
            ws,
            insert_at,
            store,
            4,
            2,
            full_name_col=2,
            ele_id_col=3,
            mt_id_col=4,
            city_col=1,
        )
        by_code[store.code] = insert_at
        by_name_rows[norm_store_name(store.name)] = insert_at
        insert_at += 1


def ensure_delivery_total_row(ws) -> None:
    _, last_store_row = delivery_row_bounds(ws)
    total_row = last_store_row + 1
    if cell_text(ws.cell(total_row, 2).value) == "总计":
        return
    if any(ws.cell(total_row, col).value is not None for col in range(1, 18)):
        ws.insert_rows(total_row)
    copy_row_style(ws, last_store_row, total_row, 17)
    ws.cell(total_row, 2).value = "总计"


def ensure_report_store_rows(wb, stores: list[Store]) -> None:
    cur = wb[CURRENT_SHEET]
    ensure_section_store_rows(cur, "营业数据", stores, 3, 18, 2, 3, clear_open_col=1)
    ensure_section_store_rows(cur, "流量数据", stores, 23, 38, 2, 3)
    ensure_section_store_rows(cur, "推广数据", stores, 43, 58, 2, 3)
    ensure_section_store_rows(cur, "门店评分", stores, 63, 78, 2, 3)

    v2 = wb["V2"]
    for merged in list(v2.merged_cells.ranges):
        v2.unmerge_cells(str(merged))
    ensure_section_store_rows(v2, "业绩", stores, 3, 18, 1, 2)
    ensure_section_store_rows(v2, "客单折扣", stores, 23, 38, 1, 2)
    ensure_section_store_rows(v2, "流量数据", stores, 43, 58, 1, 2)
    ensure_section_store_rows(v2, "推广数据", stores, 64, 79, 1, 2)
    # These total labels are merged across the store identity columns in the
    # template. Row insertion requires temporarily removing merges, so restore
    # them at their new dynamic positions after all store rows are expanded.
    for title in ("业绩", "客单折扣", "推广数据"):
        total_row = find_section_total_row_or_none(v2, title)
        if total_row:
            v2.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=2)
    score_header = find_v2_score_header(v2)
    if score_header:
        template_score_start = score_header + 1
        template_score_end = contiguous_store_end(
            v2,
            template_score_start,
            max(v2.max_row or template_score_start, template_score_start),
            1,
            2,
        )
        closing_bottoms = [copy(v2.cell(template_score_end, col).border.bottom) for col in range(1, 9)]
        ensure_fixed_block_store_rows(v2, stores, score_header + 1, score_header + 16, 1, 2)
        score_start = score_header + 1
        score_end = contiguous_store_end(v2, score_start, max(v2.max_row or score_start, score_start), 1, 2)
        regular_row = score_start + 1 if score_start + 1 <= score_end else score_start
        for row in range(score_start + 1, score_end + 1):
            copy_row_style(v2, regular_row, row, v2.max_column)
        for col, bottom in enumerate(closing_bottoms, start=1):
            border = copy(v2.cell(score_end, col).border)
            border.bottom = bottom
            v2.cell(score_end, col).border = border

    dist = wb["订单距离及实付区间"]
    ensure_titled_store_rows(dist, ["订单距离分布"], stores, 5, 20, 2, 1)
    ensure_titled_total_row(dist, "订单距离分布")
    ensure_titled_store_rows(dist, ["实付区间订单占比"], stores, 24, 39, 2, 1)
    ensure_titled_total_row(dist, "实付区间订单占比")

    delivery = wb["用户体验-配送"]
    ensure_delivery_store_rows(delivery, stores)
    ensure_delivery_total_row(delivery)


def build_store_list() -> tuple[list[Store], dict[str, str], dict[str, str]]:
    df = rename_columns_by_alias(
        read_excel("ORA门店信息表.xlsx").dropna(how="all"),
        STORE_INFO_COLUMNS,
        source_name="ORA门店信息表.xlsx",
        required=["店号", "门店名称", "饿了么门店ID", "美团门店ID"],
    )
    stores: list[Store] = []
    mt_to_code: dict[str, str] = {}
    ele_to_code: dict[str, str] = {}
    for _, row in df.iterrows():
        if pd.isna(row.get("店号")):
            continue
        code = str(row["店号"]).strip()
        if code in EXCLUDED_STORE_CODES:
            continue
        store = Store(
            name_full=str(row["门店名称"]).strip(),
            ele_id=norm_id(row["饿了么门店ID"]),
            mt_id=norm_id(row["美团门店ID"]),
            name=str(row.get("店名") or row["门店名称"]).strip(),
            code=code,
        )
        stores.append(store)
        mt_to_code[store.mt_id] = store.code
        ele_to_code[store.ele_id] = store.code
    return stores, mt_to_code, ele_to_code


def sum_by_store(df: pd.DataFrame, store_col: str, cols: list[str]) -> dict[str, dict[str, float]]:
    result: dict[str, dict[str, float]] = {}
    for code, group in df.groupby(store_col):
        result[str(code)] = {col: float(to_num(group[col]).sum()) if col in group else 0.0 for col in cols}
    return result


def sum_existing_columns(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    total = pd.Series(0.0, index=df.index)
    for col in cols:
        if col in df.columns:
            total = total + to_num(df[col])
    return total


PROMO_SALES_ALIASES = ["订单交易额(元)", "订单交易额", "订单原价交易额(元)", "订单原价交易额", "推广营业额"]
PROMO_ORDER_ALIASES = ["订单提升数(单)", "订单提升数", "推广订单数", "订单数", "下单数"]
PROMO_ROI_ALIASES = ["实付ROI", "营业额ROI"]
PROMO_DEAL_AMOUNT_ALIASES = ["订单交易额", "订单原价交易额", "推广营业额"]
ORA_DAILY_VALUE_COLUMNS = {
    "store_id": ["store_id", "店号", "门店ID", "门店编号"],
    "sales_channel": ["sales_channel", "销售渠道", "渠道", "平台"],
    "gross_amount": ["gross_amount", "销售额", "总sales", "营业额"],
    "order_count": ["order_count", "订单数", "有效订单", "ADT"],
}
ORA_DAILY_OPTIONAL_COLUMNS = {
    "discount_amount": ["discount_amount", "优惠金额", "商户折扣金额", "折扣金额"],
}
ORA_DAILY_COLUMNS = {"date_id": ["date_id", "日期"], **ORA_DAILY_VALUE_COLUMNS}

STORE_INFO_COLUMNS = {
    "店号": ["店号", "门店编码", "门店代码"],
    "门店名称": ["门店名称", "店铺名称"],
    "店名": ["店名", "门店简称"],
    "饿了么门店ID": ["饿了么门店ID", "饿了么门店id", "饿了么店铺ID", "饿了么店铺id"],
    "美团门店ID": ["美团门店ID", "美团门店id", "美团店铺ID", "美团店铺id"],
}
MT_STORE_COLUMNS = {
    "日期": ["date", "date_id", "统计日期"],
    "门店id": ["门店id", "门店ID", "平台门店ID", "门店编号"],
    "营业收入": ["营业收入", "订单收入", "销售额", "营业额"],
    "平台服务费(含佣金和配送服务费)": ["平台服务费(含佣金和配送服务费)", "平台服务费", "佣金和配送服务费"],
    "有效订单": ["有效订单", "订单数"],
    "曝光人数": ["曝光人数"],
    "入店人数": ["入店人数", "进店人数"],
    "下单人数": ["下单人数"],
    "曝光次数": ["曝光次数"],
    "曝光提升数(次)": ["曝光提升数(次)", "曝光提升数"],
    "优惠前总额": ["优惠前总额"],
    "商家活动支出": ["商家活动支出", "商家活动成本"],
    "顾客实付": ["顾客实付", "顾客实付总额"],
    "平台活动补贴": ["平台活动补贴"],
    "综合体验分": ["综合体验分", "门店评分", "店铺评分"],
    "复购率": ["复购率", "复购率(%)", "复购率（%）"],
}
ELE_STORE_COLUMNS = {
    "日期": ["date", "date_id", "统计日期"],
    "门店编号": ["门店编号", "门店ID", "门店id", "平台门店ID"],
    "收入": ["收入", "营业收入", "销售额"],
    "平台技术服务费": ["平台技术服务费"],
    "履约技术服务费": ["履约技术服务费"],
    "有效订单": ["有效订单", "订单数"],
    "曝光人数": ["曝光人数"],
    "进店人数": ["进店人数", "入店人数"],
    "下单人数": ["下单人数"],
    "曝光次数": ["曝光次数"],
    "曝光提升数": ["曝光提升数", "曝光提升数(次)"],
    "营业额": ["营业额", "优惠前总额"],
    "商家活动成本（含满减活动）": ["商家活动成本（含满减活动）", "商家活动成本", "商家活动支出"],
    "顾客实付总额": ["顾客实付总额", "顾客实付"],
    "饿了么补贴": ["饿了么补贴"],
    "代理商补贴": ["代理商补贴"],
    "店铺评分": ["店铺评分", "门店评分", "综合体验分"],
    "近30日复购率": ["近30日复购率", "近30天复购率", "30日复购率"],
    "近30日复购人数": ["近30日复购人数", "近30天复购人数", "30日复购人数"],
}
PROMO_COMMON_COLUMNS = {
    "日期": ["date", "date_id", "统计日期"],
    "门店ID": ["门店ID", "门店id", "门店编号", "平台门店ID"],
    "推广产品": ["推广产品"],
    "计划名称": ["计划名称", "推广计划名称"],
    "营销场景": ["营销场景"],
}
MT_PROMO_COLUMNS = {
    **PROMO_COMMON_COLUMNS,
    "推广消费实付(元)": ["推广消费实付(元)", "推广消费实付", "推广消费", "花费"],
    "曝光提升数(次)": ["曝光提升数(次)", "曝光提升数"],
    "访问提升数(次)": ["访问提升数(次)", "访问提升数", "进店提升数"],
}
ELE_PROMO_COLUMNS = {
    **PROMO_COMMON_COLUMNS,
    "推广现金消费(元)": ["推广现金消费(元)", "推广现金消费", "推广消费", "花费"],
    "曝光提升数": ["曝光提升数", "曝光提升数(次)"],
    "进店提升数": ["进店提升数", "访问提升数", "访问提升数(次)"],
}
ORDER_COMMON_COLUMNS = {
    "日期": ["date", "date_id", "下单日期"],
    "美团门店ID": ["美团门店ID", "美团门店id"],
    "饿了么门店ID": ["饿了么门店ID", "饿了么门店id"],
    "门店id": ["门店id", "门店ID"],
    "门店ID": ["门店ID", "门店id"],
    "平台门店ID": ["平台门店ID"],
    "门店编号": ["门店编号"],
    "店号": ["店号", "门店编码", "门店代码"],
    "门店名称": ["门店名称", "店铺名称"],
    "订单状态": ["订单状态", "状态"],
    "是否预订单": ["是否预订单", "预订单"],
    "接单时间": ["接单时间"],
    "完成时间": ["完成时间", "送达时间"],
}
MT_ORDER_COLUMNS = {
    **ORDER_COMMON_COLUMNS,
    "订单实付": ["订单实付", "用户实付"],
}
ELE_ORDER_COLUMNS = {
    **ORDER_COMMON_COLUMNS,
    "顾客实付": ["顾客实付", "用户实付"],
}
DISTANCE_COLUMNS = {
    "平台门店ID": ["平台门店ID", "门店ID", "门店编号"],
    "平台": ["平台", "外卖平台"],
    "[0,0.5Km)": ["[0,0.5Km)", "[0,0.5km)"],
    "[0.5,0.8Km)": ["[0.5,0.8Km)", "[0.5,0.8km)"],
    "[0.8,1.0Km)": ["[0.8,1.0Km)", "[0.8,1.0km)"],
    "[1.0,2.0Km)": ["[1.0,2.0Km)", "[1.0,2.0km)"],
    "[2.0,3.0Km)": ["[2.0,3.0Km)", "[2.0,3.0km)"],
    "[3.0,4.0Km)": ["[3.0,4.0Km)", "[3.0,4.0km)"],
    "[4.0,5.0Km)": ["[4.0,5.0Km)", "[4.0,5.0km)"],
    ">5.0Km": [">5.0Km", ">5.0km"],
    "订单数": ["订单数"],
}
REVIEW_COUNT_COLUMNS = {
    "平台门店ID": ["平台门店ID", "门店ID", "门店编号"],
    "外卖平台": ["外卖平台", "平台"],
    "好评数": ["好评数"],
    "中差评数": ["中差评数", "差评数"],
}
REVIEW_SOURCE_COLUMNS = {
    "外卖通门店名称": ["外卖通门店名称", "门店名称", "店铺名称", "店名"],
}
DELIVERY_COLUMNS = {
    "平台门店ID": ["平台门店ID", "门店ID", "门店编号"],
    "平均配送时长": ["平均配送时长", "平均配送时长(分钟)", "平均配送时长（分钟）"],
}


def rename_columns_by_alias(
    df: pd.DataFrame,
    aliases_by_target: dict[str, list[str]],
    *,
    source_name: str,
    required: list[str] | None = None,
) -> pd.DataFrame:
    df = df.copy()
    normalized_columns: dict[str, Any] = {}
    for col in df.columns:
        normalized_columns.setdefault(norm_header(col), col)

    rename_map: dict[Any, str] = {}
    for target, aliases in aliases_by_target.items():
        if target in df.columns:
            continue
        for alias in [target, *aliases]:
            col = normalized_columns.get(norm_header(alias))
            if col is not None and col not in rename_map:
                rename_map[col] = target
                break
    if rename_map:
        df = df.rename(columns=rename_map)

    missing = [col for col in required or [] if col not in df.columns]
    if missing:
        actual = ", ".join(cell_text(col) for col in df.columns[:40]) or "未识别到表头"
        raise KeyError(f"{source_name} 缺少必要表头：{', '.join(missing)}；实际识别到：{actual}")
    return df


def normalize_numeric_column(df: pd.DataFrame, target: str, aliases: list[str], source_name: str) -> pd.DataFrame:
    exact_columns = {str(col): col for col in df.columns}
    for alias in aliases:
        if alias in exact_columns:
            df[target] = to_num(df[exact_columns[alias]])
            return df

    normalized_columns = {norm_header(col): col for col in df.columns}
    for alias in aliases:
        col = normalized_columns.get(norm_header(alias))
        if col is not None:
            df[target] = to_num(df[col])
            return df

    actual = ", ".join(cell_text(col) for col in df.columns[:40]) or "未识别到表头"
    raise KeyError(f"{source_name} 缺少必要表头：{' / '.join(aliases)}；实际识别到：{actual}")


def ora_daily_scope(value: Any) -> str | None:
    text = str(value or "").strip()
    if "美团" in text:
        return "mt"
    if "饿了么" in text or "淘宝" in text or "蜂鸟" in text:
        return "ele"
    if "京东" in text:
        return "jd"
    if "小程序" in text or "自营" in text:
        return "mini"
    return None


def ora_store_lookup_maps(
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
) -> tuple[dict[str, str], dict[str, str]]:
    code_map = {store.code: store.code for store in stores}
    name_map = {norm_store_name(store.name): store.code for store in stores}
    name_map.update({norm_store_name(store.name_full): store.code for store in stores})
    code_map.update({key: value for key, value in mt_to_code.items() if key})
    code_map.update({key: value for key, value in ele_to_code.items() if key})
    return code_map, name_map


def assign_store_codes_from_source(
    df: pd.DataFrame,
    stores: list[Store],
    primary_id_map: dict[str, str],
    fallback_id_map: dict[str, str],
    *,
    id_col: str = "_id",
    name_cols: list[str] | None = None,
) -> pd.Series:
    code = df[id_col].map(primary_id_map) if id_col in df.columns else pd.Series([None] * len(df), index=df.index, dtype="object")
    if id_col in df.columns:
        fallback = df[id_col].map(fallback_id_map)
        code = code.where(code.notna(), fallback)

    name_map: dict[str, str] = {}
    for store in stores:
        for name in (store.name, store.name_full):
            key = norm_store_name(name)
            if key:
                name_map.setdefault(key, store.code)
    for col in name_cols or []:
        if col not in df.columns:
            continue
        matched = df[col].map(lambda value: name_map.get(norm_store_name(value)))
        code = code.where(code.notna(), matched)
    return code


def load_ora_daily_table() -> pd.DataFrame:
    return read_excel_columns("Ora外送日报.xlsx", ORA_DAILY_COLUMNS, optional_columns=ORA_DAILY_OPTIONAL_COLUMNS)


def compute_ora_daily_operating(
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
) -> dict[str, dict[str, dict[str, float]]]:
    try:
        df = load_ora_daily_table()
        df = period_rows(df, "date_id", START, END)
    except KeyError:
        df = read_excel_columns("Ora外送日报.xlsx", ORA_DAILY_VALUE_COLUMNS, optional_columns=ORA_DAILY_OPTIONAL_COLUMNS)
    code_map, name_map = ora_store_lookup_maps(stores, mt_to_code, ele_to_code)

    result: dict[str, dict[str, dict[str, float]]] = defaultdict(
        lambda: defaultdict(lambda: {"sales": 0.0, "orders": 0.0, "discount": 0.0})
    )
    for _, row in df.iterrows():
        raw_id = cell_text(row.get("store_id"))
        code = code_map.get(raw_id) or code_map.get(norm_id(raw_id)) or name_map.get(norm_store_name(raw_id))
        if not code:
            continue
        sales = scalar_num(row.get("gross_amount"))
        orders = scalar_num(row.get("order_count"))
        discount = scalar_num(row.get("discount_amount"))
        scope = ora_daily_scope(row.get("sales_channel"))
        for target in ["total", scope]:
            if not target:
                continue
            result[code][target]["sales"] += sales
            result[code][target]["orders"] += orders
            result[code][target]["discount"] += discount
    return {code: dict(scopes) for code, scopes in result.items()}


def compute_ora_business_days(
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
) -> dict[str, int]:
    try:
        df = load_ora_daily_table()
    except KeyError:
        return {}
    df = period_rows(df, "date_id", START, END)
    if df.empty:
        return {}

    code_map, name_map = ora_store_lookup_maps(stores, mt_to_code, ele_to_code)
    daily_orders: dict[tuple[str, date], float] = defaultdict(float)
    for _, row in df.iterrows():
        scope = ora_daily_scope(row.get("sales_channel"))
        if scope not in {"mt", "ele"}:
            continue
        raw_id = cell_text(row.get("store_id"))
        code = code_map.get(raw_id) or code_map.get(norm_id(raw_id)) or name_map.get(norm_store_name(raw_id))
        row_date = row.get("_date")
        if not code or pd.isna(row_date):
            continue
        daily_orders[(code, pd.Timestamp(row_date).date())] += scalar_num(row.get("order_count"))

    biz_days = {s.code: 0 for s in stores}
    for (code, _row_date), orders in daily_orders.items():
        if orders > 0:
            biz_days[code] = biz_days.get(code, 0) + 1
    return biz_days


def compute_ora_first_order_dates(
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
) -> dict[str, date]:
    try:
        df = load_ora_daily_table()
    except KeyError:
        return {}
    df = period_rows(df, "date_id", START, END)
    if df.empty:
        return {}
    code_map, name_map = ora_store_lookup_maps(stores, mt_to_code, ele_to_code)
    daily_orders: dict[tuple[str, date], float] = defaultdict(float)
    for _, row in df.iterrows():
        scope = ora_daily_scope(row.get("sales_channel"))
        if scope not in {"mt", "ele"}:
            continue
        raw_id = cell_text(row.get("store_id"))
        code = code_map.get(raw_id) or code_map.get(norm_id(raw_id)) or name_map.get(norm_store_name(raw_id))
        row_date = row.get("_date")
        if not code or pd.isna(row_date):
            continue
        daily_orders[(code, pd.Timestamp(row_date).date())] += scalar_num(row.get("order_count"))

    first_dates: dict[str, date] = {}
    for (code, row_date), orders in sorted(daily_orders.items(), key=lambda item: item[0][1]):
        if orders > 0 and code not in first_dates:
            first_dates[code] = row_date
    return first_dates


def ensure_current_sheet(wb) -> None:
    if CURRENT_SHEET in wb.sheetnames:
        return
    preferred = ["当周页", "当周", "本期", "6.15-6.21", "6.8-6.14"]
    for name in preferred:
        if name in wb.sheetnames:
            wb[name].title = CURRENT_SHEET
            return
    visible = [ws for ws in wb.worksheets if ws.sheet_state == "visible"]
    if len(visible) > 1:
        visible[1].title = CURRENT_SHEET


def _legacy_previous_period_sheet(prev_wb):
    if PREVIOUS_SHEET in prev_wb.sheetnames:
        return prev_wb[PREVIOUS_SHEET]
    excluded = {"V2", "上期"}
    visible = [
        ws
        for ws in prev_wb.worksheets
        if getattr(ws, "sheet_state", "visible") == "visible" and ws.title not in excluded
    ]
    for ws in visible:
        if re.search(r"\d{1,2}\.\d{1,2}\s*[-~]\s*\d{1,2}\.\d{1,2}", ws.title):
            return ws
    if visible:
        return visible[0]
    return prev_wb[prev_wb.sheetnames[0]]


def previous_period_sheet(prev_wb):
    if PREVIOUS_SHEET in prev_wb.sheetnames:
        return prev_wb[PREVIOUS_SHEET]
    # A current-period report can be supplied as the comparison workbook when
    # only its template layout changed. In that case its dated page is the same
    # period as the report being generated and the requested comparison data is
    # stored in the workbook's 上期 sheet.
    if CURRENT_SHEET in prev_wb.sheetnames:
        for previous_title in ("上期", "涓婃湡"):
            if previous_title in prev_wb.sheetnames:
                return prev_wb[previous_title]
    excluded = {"V2", "上期", "涓婃湡"}
    state_for = getattr(prev_wb, "sheet_state_for", None)
    visible_names = [
        name
        for name in prev_wb.sheetnames
        if (state_for(name) if state_for else getattr(prev_wb[name], "sheet_state", "visible")) == "visible"
        and name not in excluded
    ]
    for name in visible_names:
        if re.search(r"\d{1,2}\.\d{1,2}\s*[-~]\s*\d{1,2}\.\d{1,2}", name):
            return prev_wb[name]
    if visible_names:
        return prev_wb[visible_names[0]]
    return prev_wb[prev_wb.sheetnames[0]]


def sheet_layout_from_xlsx(path: Path, sheet_title: str) -> dict[str, Any]:
    ns_main = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    ns_rel = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
    with zipfile.ZipFile(path) as zf:
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_targets = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels.findall("r:Relationship", ns_rel)
        }
        sheet_path = None
        for sheet in workbook.findall("m:sheets/m:sheet", ns_main):
            if sheet.attrib.get("name") == sheet_title:
                rel_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                target = rel_targets.get(rel_id or "")
                if target:
                    target = target.lstrip("/")
                    if target.startswith("xl/"):
                        sheet_path = target
                    elif target.startswith("../"):
                        sheet_path = target[3:]
                    else:
                        sheet_path = "xl/" + target
                break
        if not sheet_path:
            return {"cols": [], "rows": {}, "merges": [], "freeze": None}
        root = ET.fromstring(zf.read(sheet_path))

    cols = []
    for col in root.findall("m:cols/m:col", ns_main):
        cols.append(dict(col.attrib))

    rows = {}
    for row in root.findall("m:sheetData/m:row", ns_main):
        idx = row.attrib.get("r")
        if idx:
            rows[int(idx)] = dict(row.attrib)

    merges = [
        merge.attrib.get("ref")
        for merge in root.findall("m:mergeCells/m:mergeCell", ns_main)
        if merge.attrib.get("ref")
    ]

    pane = root.find("m:sheetViews/m:sheetView/m:pane", ns_main)
    freeze = None
    if pane is not None and pane.attrib.get("state") == "frozen":
        freeze = pane.attrib.get("topLeftCell")
    return {"cols": cols, "rows": rows, "merges": merges, "freeze": freeze}


def refresh_period_labels(wb) -> None:
    """Update visible template period captions to the selected comparison periods."""
    range_pattern = re.compile(r"\d{1,2}[./]\d{1,2}\s*[-~]\s*\d{1,2}[./]\d{1,2}")

    def replace_text(text: str, sheet_title: str) -> str:
        updated = text
        if "本期" in updated and "上期" in updated:
            matches = list(range_pattern.finditer(updated))
            if matches:
                labels = [CURRENT_SHEET] + [PREVIOUS_SHEET] * (len(matches) - 1)
                parts: list[str] = []
                cursor = 0
                for match, label in zip(matches, labels):
                    parts.append(updated[cursor:match.start()])
                    parts.append(label)
                    cursor = match.end()
                parts.append(updated[cursor:])
                return "".join(parts)
        if "本期" in updated:
            return range_pattern.sub(CURRENT_SHEET, updated)
        if "上期" in updated:
            return range_pattern.sub(PREVIOUS_SHEET, updated)
        if sheet_title == "上期":
            return updated
        for label in TEMPLATE_CURRENT_LABELS:
            updated = updated.replace(label, CURRENT_SHEET)
        for label in TEMPLATE_PREVIOUS_LABELS:
            updated = updated.replace(label, PREVIOUS_SHEET)
        return updated

    for ws in wb.worksheets:
        if getattr(ws, "sheet_state", "visible") != "visible":
            continue
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and not value.startswith("="):
                    refreshed = replace_text(value, ws.title)
                    if refreshed != value:
                        cell.value = refreshed


def normalize_generated_metric_labels(wb) -> None:
    """Keep output labels aligned while accepting older source/template headers."""
    replacements = {
        "订单原价交易额": "订单交易额",
        "营业额ROI": "实付ROI",
    }
    for ws in wb.worksheets:
        if ws.title == PROMO_COMPARISON_SHEET:
            continue
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or value.startswith("="):
                    continue
                updated = value
                for old, new in replacements.items():
                    updated = updated.replace(old, new)
                if updated != value:
                    cell.value = updated


def apply_total_row_bold(wb) -> None:
    """Keep total rows visually distinct without changing other formatting."""
    def bold_row(ws, row: int) -> None:
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            font = copy(cell.font)
            font.bold = True
            cell.font = font

    for ws in wb.worksheets:
        if getattr(ws, "sheet_state", "visible") != "visible":
            continue
        if ws.title == "上期":
            continue
        rows_to_bold = set()
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.strip() in {"总计", "合计"}:
                    rows_to_bold.add(cell.row)
        for row in rows_to_bold:
            if 1 <= row <= ws.max_row:
                bold_row(ws, row)


def apply_negative_growth_red(wb) -> None:
    """Show only negative growth/comparison values in red without touching layout."""
    red_font = Font(color="FF0000")
    keywords = ("增长", "同比", "环比")

    for ws in wb.worksheets:
        if getattr(ws, "sheet_state", "visible") != "visible" or ws.max_row < 2:
            continue
        formatted_ranges: set[str] = set()
        max_col = ws.max_column or 1
        max_row = ws.max_row or 1
        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                header = cell_text(ws.cell(row, col).value)
                if not header or not any(keyword in header for keyword in keywords):
                    continue
                col_letter = get_column_letter(col)
                cell_range = f"{col_letter}{row + 1}:{col_letter}{max_row}"
                if cell_range in formatted_ranges:
                    continue
                ws.conditional_formatting.add(
                    cell_range,
                    CellIsRule(operator="lessThan", formula=["0"], font=red_font),
                )
                formatted_ranges.add(cell_range)
                for data_row in range(row + 1, max_row + 1):
                    data_cell = ws.cell(data_row, col)
                    value = data_cell.value
                    if not isinstance(value, (int, float)) and not (isinstance(value, str) and value.startswith("=")):
                        continue
                    font = copy(data_cell.font)
                    # Template rows may already carry a red font from a previous
                    # store. Reset the base color so positive and zero values do
                    # not inherit that stale style; conditional formatting will
                    # still turn recalculated negative formulas red.
                    font.color = "FF0000" if isinstance(value, (int, float)) and value < 0 else "000000"
                    data_cell.font = font


def apply_score_formatting(wb) -> None:
    """Keep generated score cells to one decimal and mark scores below 4.5 in red."""
    red_font = Font(color="FF0000")

    def format_score_cells(ws, rows: list[int], cols: list[int]) -> None:
        if not rows:
            return
        min_row = min(rows)
        max_row = max(rows)
        for col in cols:
            col_letter = get_column_letter(col)
            ws.conditional_formatting.add(
                f"{col_letter}{min_row}:{col_letter}{max_row}",
                CellIsRule(operator="lessThan", formula=["4.5"], font=red_font),
            )
            for row in rows:
                cell = ws.cell(row, col)
                cell.number_format = "0.0"
                value = cell.value
                if isinstance(value, (int, float)) or (isinstance(value, str) and value.startswith("=")):
                    font = copy(cell.font)
                    font.color = "FF0000" if isinstance(value, (int, float)) and round(value, 1) < 4.5 else "000000"
                    cell.font = font

    def score_rows(ws) -> list[int]:
        header_row = section_header(ws, "门店评分")
        rows: list[int] = []
        blank_run = 0
        for row in range(header_row + 1, min(ws.max_row or header_row, header_row + 100) + 1):
            if cell_text(ws.cell(row, 2).value) and cell_text(ws.cell(row, 3).value):
                rows.append(row)
                blank_run = 0
            else:
                blank_run += 1
                if blank_run >= 2:
                    break
        return rows

    for sheet_name in (CURRENT_SHEET, "上期"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        header_row = section_header(ws, "门店评分")
        score_cols = header_cols(ws, header_row, ["总评分", "美团评分", "饿了么评分"], exact=True)
        format_score_cells(ws, score_rows(ws), score_cols or [4, 14, 24])

    if "V2" in wb.sheetnames:
        ws = wb["V2"]
        score_header = find_v2_score_header(ws)
        if score_header:
            score_start = score_header + 1
            score_end = contiguous_store_end(ws, score_start, max(ws.max_row or score_start, score_start), 1, 2)
            by_code, by_name = sheet_store_row_maps(ws, score_start, max(score_end, score_start - 1), 1, 2)
        else:
            score_end = contiguous_store_end(ws, 85, max(ws.max_row or 85, 85), 1, 2)
            by_code, by_name = sheet_store_row_maps(ws, 85, max(score_end, 84), 1, 2)
        rows = sorted(set(by_code.values()) | set(by_name.values()))
        format_score_cells(ws, rows, [3, 6])


def has_value(value: Any) -> bool:
    if value in (None, ""):
        return False
    try:
        return not bool(pd.isna(value))
    except Exception:
        return True


def promotion_raw_metrics_for_period(
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
    start: pd.Timestamp,
    end: pd.Timestamp,
) -> tuple[dict[str, dict[str, dict[str, Any]]], dict[str, dict[str, Any]]]:
    """Calculate 双平台推广 metrics from source files for a specific date range."""

    def clean_mt_promo(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df["_id"] = df["门店ID"].map(norm_id)
        df["code"] = assign_store_codes_from_source(df, stores, mt_to_code, ele_to_code, name_cols=["门店名称", "店铺名称"])
        mt_exclude = ["津贴联盟", "赏金联盟", "流量助手", "金字招牌", "袋鼠店长", "品牌装修", "应用市场", "短信通", "拼好饭"]
        text_cols = [c for c in ["推广产品", "计划名称", "营销场景"] if c in df.columns]
        if text_cols:
            mask = pd.Series(False, index=df.index)
            for col in text_cols:
                mask |= df[col].astype(str).apply(lambda x: any(term in x for term in mt_exclude))
            df = df[~mask].copy()
        df = df[df["code"].notna()].copy()
        df = normalize_numeric_column(df, "推广营业额", PROMO_SALES_ALIASES, "美团推广.xlsx")
        df = normalize_numeric_column(df, "推广订单数", PROMO_ORDER_ALIASES, "美团推广.xlsx")
        return df

    def clean_ele_promo(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df["_id"] = df["门店ID"].map(norm_id)
        df["code"] = assign_store_codes_from_source(df, stores, ele_to_code, mt_to_code, name_cols=["门店名称", "店铺名称"])
        text_cols = [c for c in ["推广产品", "计划名称"] if c in df.columns]
        if text_cols:
            mask = pd.Series(False, index=df.index)
            for col in text_cols:
                mask |= df[col].astype(str).str.contains("增量助手", na=False)
            df = df[~mask].copy()
        df = df[df["code"].notna()].copy()
        df = normalize_numeric_column(df, "推广营业额", PROMO_SALES_ALIASES, "饿了么推广.xlsx")
        df = normalize_numeric_column(df, "推广订单数", PROMO_ORDER_ALIASES, "饿了么推广.xlsx")
        return df

    def source_value(grouped: dict[str, dict[str, float]], code: str, col: str, source_has_period_rows: bool) -> float | None:
        if not source_has_period_rows:
            return None
        return grouped.get(code, {}).get(col, 0.0)

    def build_scope_values(
        code: str,
        store_ag: dict[str, dict[str, float]],
        promo_ag: dict[str, dict[str, float]],
        *,
        exp_col: str,
        paid_exp_col: str,
        spend_col: str,
        visit_col: str,
        paid_exp_from_store: bool,
        store_has_period_rows: bool,
        promo_has_period_rows: bool,
    ) -> dict[str, Any]:
        exp_count = source_value(store_ag, code, exp_col, store_has_period_rows)
        paid_exp = (
            source_value(store_ag, code, paid_exp_col, store_has_period_rows)
            if paid_exp_from_store
            else source_value(promo_ag, code, paid_exp_col, promo_has_period_rows)
        )
        ad_spend = source_value(promo_ag, code, spend_col, promo_has_period_rows)
        days = biz_days.get(code, 0)
        ad_visits = source_value(promo_ag, code, visit_col, promo_has_period_rows)
        ad_orig = source_value(promo_ag, code, "推广营业额", promo_has_period_rows)
        ad_orders = source_value(promo_ag, code, "推广订单数", promo_has_period_rows)
        ad_roi = safe_div(ad_orig, ad_spend) if has_value(ad_orig) and has_value(ad_spend) else None
        if ad_roi is None and promo_has_period_rows and scalar_num(ad_orig) == 0 and scalar_num(ad_spend) == 0:
            ad_roi = 0.0
        ad_bid = safe_div(ad_spend, ad_visits) if has_value(ad_spend) and has_value(ad_visits) else None
        if ad_bid is None and promo_has_period_rows and scalar_num(ad_spend) == 0 and scalar_num(ad_visits) == 0:
            ad_bid = 0.0
        return {
            "ad_spend": ad_spend,
            "avg_ad_spend": safe_div(ad_spend, days),
            "business_days": days,
            "ad_orig": ad_orig,
            "ad_orders": ad_orders,
            "ad_roi": ad_roi,
            "ad_bid": ad_bid,
            "ad_visits": ad_visits,
            "exp_count": exp_count,
            "ad_share": safe_div(paid_exp, exp_count) if has_value(paid_exp) and has_value(exp_count) else None,
            "paid_exp": paid_exp,
            "natural_exp": max(float(exp_count) - float(paid_exp), 0.0) if has_value(exp_count) and has_value(paid_exp) else None,
        }

    def total_scope(rows: list[dict[str, Any]]) -> dict[str, Any]:
        total: dict[str, Any] = {}
        for key in ["ad_spend", "ad_orig", "ad_orders", "ad_visits", "exp_count", "paid_exp"]:
            present = [float(row[key]) for row in rows if has_value(row.get(key))]
            total[key] = sum(present) if present else None
        business_days = sum(int(row.get("business_days") or 0) for row in rows)
        total["business_days"] = business_days
        total["avg_ad_spend"] = safe_div(total.get("ad_spend"), business_days)
        total["ad_roi"] = safe_div(total.get("ad_orig"), total.get("ad_spend")) if has_value(total.get("ad_orig")) and has_value(total.get("ad_spend")) else None
        total["ad_bid"] = safe_div(total.get("ad_spend"), total.get("ad_visits")) if has_value(total.get("ad_spend")) and has_value(total.get("ad_visits")) else None
        total["ad_share"] = safe_div(total.get("paid_exp"), total.get("exp_count")) if has_value(total.get("paid_exp")) and has_value(total.get("exp_count")) else None
        total["natural_exp"] = (
            max(float(total["exp_count"]) - float(total["paid_exp"]), 0.0)
            if has_value(total.get("exp_count")) and has_value(total.get("paid_exp"))
            else None
        )
        return total

    mt_store = period_rows(
        rename_columns_by_alias(read_excel("美团门店数据.xlsx"), MT_STORE_COLUMNS, source_name="美团门店数据.xlsx", required=["日期", "门店id"]),
        "日期",
        start,
        end,
    )
    mt_store["_id"] = mt_store["门店id"].map(norm_id)
    mt_store["code"] = assign_store_codes_from_source(
        mt_store,
        stores,
        mt_to_code,
        ele_to_code,
        name_cols=["门店名称", "店铺名称"],
    )
    mt_store = mt_store[mt_store["code"].notna()].copy()
    mt_store_has_period_rows = not mt_store.empty
    mt_paid_exp_from_store = "曝光提升数(次)" in mt_store.columns
    mt_ag = sum_by_store(mt_store, "code", ["曝光次数", "曝光提升数(次)"])

    ele_store = period_rows(
        rename_columns_by_alias(read_excel("饿了么门店数据.xlsx"), ELE_STORE_COLUMNS, source_name="饿了么门店数据.xlsx", required=["日期", "门店编号"]),
        "日期",
        start,
        end,
    )
    ele_store["_id"] = ele_store["门店编号"].map(norm_id)
    ele_store["code"] = assign_store_codes_from_source(
        ele_store,
        stores,
        ele_to_code,
        mt_to_code,
        name_cols=["门店名称", "店铺名称"],
    )
    ele_store = ele_store[ele_store["code"].notna()].copy()
    ele_store_has_period_rows = not ele_store.empty
    ele_paid_exp_from_store = "曝光提升数" in ele_store.columns
    ele_ag = sum_by_store(ele_store, "code", ["曝光次数", "曝光提升数"])

    days_orders: dict[tuple[str, pd.Timestamp], float] = defaultdict(float)
    for _, row in mt_store.iterrows():
        days_orders[(row["code"], row["_date"].normalize())] += scalar_num(row.get("有效订单", 0))
    for _, row in ele_store.iterrows():
        days_orders[(row["code"], row["_date"].normalize())] += scalar_num(row.get("有效订单", 0))
    biz_days = {s.code: 0 for s in stores}
    for (code, _dt), orders in days_orders.items():
        if orders > 0:
            biz_days[code] = biz_days.get(code, 0) + 1

    mt_promo = clean_mt_promo(
        period_rows(
            rename_columns_by_alias(
                read_excel("美团推广.xlsx", sheet_name="效果数据"),
                MT_PROMO_COLUMNS,
                source_name="美团推广.xlsx",
                required=["日期", "门店ID"],
            ),
            "日期",
            start,
            end,
        )
    )
    mt_promo_has_period_rows = not mt_promo.empty
    mt_pr = sum_by_store(mt_promo, "code", ["推广消费实付(元)", "曝光提升数(次)", "访问提升数(次)", "推广营业额", "推广订单数"])

    ele_promo = clean_ele_promo(
        period_rows(
            rename_columns_by_alias(
                read_excel("饿了么推广.xlsx"),
                ELE_PROMO_COLUMNS,
                source_name="饿了么推广.xlsx",
                required=["日期", "门店ID"],
            ),
            "日期",
            start,
            end,
        )
    )
    ele_promo_has_period_rows = not ele_promo.empty
    ele_pr = sum_by_store(ele_promo, "code", ["推广现金消费(元)", "曝光提升数", "进店提升数", "推广营业额", "推广订单数"])

    by_code: dict[str, dict[str, dict[str, Any]]] = {}
    for store in stores:
        mt_values = build_scope_values(
            store.code,
            mt_ag,
            mt_pr,
            exp_col="曝光次数",
            paid_exp_col="曝光提升数(次)",
            spend_col="推广消费实付(元)",
            visit_col="访问提升数(次)",
            paid_exp_from_store=mt_paid_exp_from_store,
            store_has_period_rows=mt_store_has_period_rows,
            promo_has_period_rows=mt_promo_has_period_rows,
        )
        ele_values = build_scope_values(
            store.code,
            ele_ag,
            ele_pr,
            exp_col="曝光次数",
            paid_exp_col="曝光提升数",
            spend_col="推广现金消费(元)",
            visit_col="进店提升数",
            paid_exp_from_store=ele_paid_exp_from_store,
            store_has_period_rows=ele_store_has_period_rows,
            promo_has_period_rows=ele_promo_has_period_rows,
        )
        by_code[store.code] = {"mt": mt_values, "ele": ele_values}

    totals = {
        "mt": total_scope([by_code[store.code]["mt"] for store in stores]),
        "ele": total_scope([by_code[store.code]["ele"] for store in stores]),
    }
    return by_code, totals


def compute_metrics(stores: list[Store], mt_to_code: dict[str, str], ele_to_code: dict[str, str]) -> tuple[dict[str, dict[str, Any]], dict[str, Any]]:
    mt_store_source = rename_columns_by_alias(
        read_excel("美团门店数据.xlsx"),
        MT_STORE_COLUMNS,
        source_name="美团门店数据.xlsx",
        required=["日期", "门店id"],
    )
    mt_store_source["_id"] = mt_store_source["门店id"].map(norm_id)
    mt_store_source["code"] = assign_store_codes_from_source(
        mt_store_source,
        stores,
        mt_to_code,
        ele_to_code,
        name_cols=["门店名称", "店铺名称"],
    )
    mt_store = current_rows(mt_store_source, "日期")
    mt_store = mt_store[mt_store["code"].notna()].copy()
    mt_store_previous = period_rows(mt_store_source, "日期", PREV_START, PREV_END)
    mt_store_previous = mt_store_previous[mt_store_previous["code"].notna()].copy()

    ele_store_source = rename_columns_by_alias(
        read_excel("饿了么门店数据.xlsx"),
        ELE_STORE_COLUMNS,
        source_name="饿了么门店数据.xlsx",
        required=["日期", "门店编号"],
    )
    ele_store_source["_id"] = ele_store_source["门店编号"].map(norm_id)
    ele_store_source["code"] = assign_store_codes_from_source(
        ele_store_source,
        stores,
        ele_to_code,
        mt_to_code,
        name_cols=["门店名称", "店铺名称"],
    )
    ele_store = current_rows(ele_store_source, "日期")
    ele_store = ele_store[ele_store["code"].notna()].copy()
    ele_store_previous = period_rows(ele_store_source, "日期", PREV_START, PREV_END)
    ele_store_previous = ele_store_previous[ele_store_previous["code"].notna()].copy()

    days_orders: dict[tuple[str, pd.Timestamp], float] = defaultdict(float)
    for _, row in mt_store.iterrows():
        days_orders[(row["code"], row["_date"].normalize())] += scalar_num(row.get("有效订单", 0))
    for _, row in ele_store.iterrows():
        days_orders[(row["code"], row["_date"].normalize())] += scalar_num(row.get("有效订单", 0))
    biz_days = {s.code: 0 for s in stores}
    for (code, _dt), orders in days_orders.items():
        if orders > 0:
            biz_days[code] = biz_days.get(code, 0) + 1
    total_biz_days = sum(biz_days.values())

    ele_store["_sales"] = to_num(ele_store["收入"]) + to_num(ele_store["平台技术服务费"]) + to_num(ele_store["履约技术服务费"])
    mt_paid_exp_from_store = "曝光提升数(次)" in mt_store.columns
    ele_paid_exp_from_store = "曝光提升数" in ele_store.columns
    mt_has_ad_gmv_base = all(col in mt_store.columns for col in ["顾客实付", "平台活动补贴"])
    ele_has_ad_gmv_base = all(col in ele_store.columns for col in ["顾客实付总额", "饿了么补贴", "代理商补贴"])
    mt_store["_ad_gmv_base"] = sum_existing_columns(mt_store, ["顾客实付", "平台活动补贴"])
    ele_store["_ad_gmv_base"] = sum_existing_columns(ele_store, ["顾客实付总额", "饿了么补贴", "代理商补贴"])

    mt_ag = sum_by_store(
        mt_store,
        "code",
        ["_ad_gmv_base", "商家活动支出", "有效订单", "曝光人数", "入店人数", "下单人数", "曝光次数", "曝光提升数(次)", "优惠前总额"],
    )
    ele_ag = sum_by_store(
        ele_store,
        "code",
        ["_sales", "_ad_gmv_base", "商家活动成本（含满减活动）", "有效订单", "曝光人数", "进店人数", "下单人数", "曝光次数", "曝光提升数", "营业额"],
    )

    mt_score = {}
    for code, group in mt_store.sort_values("_date").groupby("code"):
        mt_score[code] = float(to_num(group.tail(1)["综合体验分"]).iloc[0])
    ele_score = {}
    for code, group in ele_store.sort_values("_date").groupby("code"):
        ele_score[code] = float(to_num(group.tail(1)["店铺评分"]).iloc[0])

    def final_day_repeat_metrics(
        df: pd.DataFrame,
        rate_col: str,
        *,
        target_end: pd.Timestamp = END,
        order_people_col: str | None = None,
        repeat_people_col: str | None = None,
    ) -> dict[str, dict[str, float | None]]:
        """Use only the selected period's final calendar day for repeat rate."""
        result: dict[str, dict[str, float | None]] = {}
        if rate_col not in df.columns:
            return result
        final_day = df[df["_date"].dt.normalize().eq(target_end.normalize())].copy()
        for code, group in final_day.sort_values("_date").groupby("code"):
            row = group.tail(1).iloc[0]
            rate = pct(row.get(rate_col))
            if repeat_people_col:
                repeat_people = scalar_num(row.get(repeat_people_col))
                order_people = safe_div(repeat_people, rate)
            else:
                order_people = float(to_num(group[order_people_col]).sum()) if order_people_col in group else 0.0
                repeat_people = rate * order_people
            result[str(code)] = {
                "repeat_rate": rate,
                "repeat_people": repeat_people,
                "repeat_order_people": order_people,
            }
        return result

    mt_repeat = final_day_repeat_metrics(mt_store, "复购率", order_people_col="下单人数")
    ele_repeat = final_day_repeat_metrics(
        ele_store,
        "近30日复购率",
        repeat_people_col="近30日复购人数",
    )
    mt_previous_repeat = final_day_repeat_metrics(
        mt_store_previous,
        "复购率",
        target_end=PREV_END,
        order_people_col="下单人数",
    )
    ele_previous_repeat = final_day_repeat_metrics(
        ele_store_previous,
        "近30日复购率",
        target_end=PREV_END,
        repeat_people_col="近30日复购人数",
    )

    mt_promo = current_rows(
        rename_columns_by_alias(
            read_excel("美团推广.xlsx", sheet_name="效果数据"),
            MT_PROMO_COLUMNS,
            source_name="美团推广.xlsx",
            required=["日期", "门店ID"],
        ),
        "日期",
    )
    mt_promo["_id"] = mt_promo["门店ID"].map(norm_id)
    mt_promo["code"] = assign_store_codes_from_source(mt_promo, stores, mt_to_code, ele_to_code, name_cols=["门店名称", "店铺名称"])
    mt_exclude = ["津贴联盟", "赏金联盟", "流量助手", "金字招牌", "袋鼠店长", "品牌装修", "应用市场", "短信通", "拼好饭"]
    text_cols = [c for c in ["推广产品", "计划名称", "营销场景"] if c in mt_promo.columns]
    if text_cols:
        mask = pd.Series(False, index=mt_promo.index)
        for col in text_cols:
            mask |= mt_promo[col].astype(str).apply(lambda x: any(term in x for term in mt_exclude))
        mt_promo = mt_promo[~mask].copy()
    mt_promo = mt_promo[mt_promo["code"].notna()].copy()
    mt_promo = normalize_numeric_column(mt_promo, "推广营业额", PROMO_SALES_ALIASES, "美团推广.xlsx")
    mt_promo = normalize_numeric_column(mt_promo, "推广订单数", PROMO_ORDER_ALIASES, "美团推广.xlsx")
    mt_pr = sum_by_store(
        mt_promo,
        "code",
        ["推广消费实付(元)", "曝光提升数(次)", "访问提升数(次)", "推广营业额", "推广订单数"],
    )

    ele_promo = current_rows(
        rename_columns_by_alias(read_excel("饿了么推广.xlsx"), ELE_PROMO_COLUMNS, source_name="饿了么推广.xlsx", required=["日期", "门店ID"]),
        "日期",
    )
    ele_promo["_id"] = ele_promo["门店ID"].map(norm_id)
    ele_promo["code"] = assign_store_codes_from_source(ele_promo, stores, ele_to_code, mt_to_code, name_cols=["门店名称", "店铺名称"])
    text_cols = [c for c in ["推广产品", "计划名称"] if c in ele_promo.columns]
    if text_cols:
        mask = pd.Series(False, index=ele_promo.index)
        for col in text_cols:
            mask |= ele_promo[col].astype(str).str.contains("增量助手", na=False)
        ele_promo = ele_promo[~mask].copy()
    ele_promo = ele_promo[ele_promo["code"].notna()].copy()
    ele_promo = normalize_numeric_column(ele_promo, "推广营业额", PROMO_SALES_ALIASES, "饿了么推广.xlsx")
    ele_promo = normalize_numeric_column(ele_promo, "推广订单数", PROMO_ORDER_ALIASES, "饿了么推广.xlsx")
    ele_pr = sum_by_store(
        ele_promo,
        "code",
        ["推广现金消费(元)", "曝光提升数", "进店提升数", "推广营业额", "推广订单数"],
    )

    ora_operating = compute_ora_daily_operating(stores, mt_to_code, ele_to_code)
    ora_biz_days = compute_ora_business_days(stores, mt_to_code, ele_to_code)
    for store in stores:
        ora_days = ora_biz_days.get(store.code, 0)
        if ora_days > 0:
            biz_days[store.code] = ora_days
    total_biz_days = sum(biz_days.values())
    ora_open_dates = compute_ora_first_order_dates(stores, mt_to_code, ele_to_code)

    praise = rename_columns_by_alias(
        read_excel("好评数中差评数据.xlsx"),
        REVIEW_COUNT_COLUMNS,
        source_name="好评数中差评数据.xlsx",
        required=["平台门店ID", "外卖平台", "好评数", "中差评数"],
    )
    praise["_id"] = praise["平台门店ID"].map(norm_id)
    praise["code_mt"] = praise["_id"].map(mt_to_code)
    praise["code_ele"] = praise["_id"].map(ele_to_code)
    mt_reviews = praise[praise["外卖平台"].astype(str).str.contains("美团", na=False)].copy()
    ele_reviews = praise[praise["外卖平台"].astype(str).str.contains("饿了么", na=False)].copy()
    mt_r = {
        str(code): {"good": float(to_num(g["好评数"]).sum()), "bad": float(to_num(g["中差评数"]).sum())}
        for code, g in mt_reviews[mt_reviews["code_mt"].notna()].groupby("code_mt")
    }
    ele_r = {
        str(code): {"good": float(to_num(g["好评数"]).sum()), "bad": float(to_num(g["中差评数"]).sum())}
        for code, g in ele_reviews[ele_reviews["code_ele"].notna()].groupby("code_ele")
    }

    metrics: dict[str, dict[str, Any]] = {}
    for store in stores:
        code = store.code
        mt = mt_ag.get(code, {})
        el = ele_ag.get(code, {})
        mpr = mt_pr.get(code, {})
        epr = ele_pr.get(code, {})
        bd = biz_days.get(code, 0)
        den = bd or None
        ora = ora_operating.get(code, {})

        def ora_scope(scope: str) -> dict[str, float]:
            values = ora.get(scope, {})
            return {
                "sales": float(values.get("sales", 0.0)),
                "orders": float(values.get("orders", 0.0)),
                "discount": float(values.get("discount", 0.0)),
            }

        total_op = ora_scope("total")
        mt_op = ora_scope("mt")
        ele_op = ora_scope("ele")
        jd_op = ora_scope("jd")
        mini_op = ora_scope("mini")

        mt_sales = mt_op["sales"]
        ele_sales = ele_op["sales"]
        jd_sales = jd_op["sales"]
        mini_sales = mini_op["sales"]
        mt_discount = mt_op["discount"]
        ele_discount = ele_op["discount"]
        jd_discount = jd_op["discount"]
        mini_discount = mini_op["discount"]
        mt_orders = mt_op["orders"]
        ele_orders = ele_op["orders"]
        jd_orders = jd_op["orders"]
        mini_orders = mini_op["orders"]
        mt_exp = mt.get("曝光人数", 0.0)
        ele_exp = el.get("曝光人数", 0.0)
        mt_entry = mt.get("入店人数", 0.0)
        ele_entry = el.get("进店人数", 0.0)
        mt_buyers = mt.get("下单人数", 0.0)
        ele_buyers = el.get("下单人数", 0.0)
        mt_exp_count = mt.get("曝光次数", 0.0)
        ele_exp_count = el.get("曝光次数", 0.0)
        total_discount_base = total_op["sales"] + total_op["discount"]

        mt_paid_exp = mt.get("曝光提升数(次)", 0.0) if mt_paid_exp_from_store else mpr.get("曝光提升数(次)", 0.0)
        ele_paid_exp = el.get("曝光提升数", 0.0) if ele_paid_exp_from_store else epr.get("曝光提升数", 0.0)
        mt_spend = mpr.get("推广消费实付(元)", 0.0)
        ele_spend = epr.get("推广现金消费(元)", 0.0)
        mt_visit_lift = mpr.get("访问提升数(次)", 0.0)
        ele_visit_lift = epr.get("进店提升数", 0.0)
        mt_ad_sales = mpr.get("推广营业额", 0.0)
        ele_ad_sales = epr.get("推广营业额", 0.0)
        mt_ad_orders = mpr.get("推广订单数", 0.0)
        ele_ad_orders = epr.get("推广订单数", 0.0)
        mt_ad_gmv_base = mt.get("_ad_gmv_base", 0.0) if mt_has_ad_gmv_base else mt_sales
        ele_ad_gmv_base = el.get("_ad_gmv_base", 0.0) if ele_has_ad_gmv_base else ele_sales
        mt_repeat_values = mt_repeat.get(code, {})
        ele_repeat_values = ele_repeat.get(code, {})

        total_sales = total_op["sales"]
        total_discount = total_op["discount"]
        total_orders = total_op["orders"]
        total_exp = mt_exp + ele_exp
        total_entry = mt_entry + ele_entry
        total_buyers = mt_buyers + ele_buyers
        total_exp_count = mt_exp_count + ele_exp_count
        total_paid_exp = mt_paid_exp + ele_paid_exp
        total_spend = mt_spend + ele_spend
        total_visit_lift = mt_visit_lift + ele_visit_lift
        total_ad_sales = mt_ad_sales + ele_ad_sales
        total_ad_orders = mt_ad_orders + ele_ad_orders
        total_ad_gmv_base = mt_ad_gmv_base + ele_ad_gmv_base

        score_vals = [v for v in [mt_score.get(code), ele_score.get(code)] if v not in (None, 0)]
        metrics[code] = {
            "store": store,
            "biz_days": bd,
            "open_date": ora_open_dates.get(code),
            "total": {
                "sales": total_sales,
                "sales_daily": safe_div(total_sales, den),
                "discount": total_discount,
                "discount_base": total_discount_base,
                "discount_rate": safe_div(total_discount, total_discount_base),
                "orders": total_orders,
                "orders_daily": safe_div(total_orders, den),
                "at": safe_div(total_sales, total_orders),
                "exp_people": total_exp,
                "exp_people_daily": safe_div(total_exp, den),
                "entry_rate": safe_div(total_entry, total_exp),
                "order_rate": safe_div(total_buyers, total_entry),
                "exp_count": total_exp_count,
                "paid_exp": total_paid_exp,
                "ad_share": safe_div(total_paid_exp, total_exp_count),
                "ad_spend": total_spend,
                "avg_ad_spend": safe_div(total_spend, den),
                "ad_visits": total_visit_lift,
                "ad_roi": safe_div(total_ad_sales, total_spend),
                "ad_orig": total_ad_sales,
                "ad_orders": total_ad_orders,
                "ad_bid": safe_div(total_spend, total_visit_lift),
                "ad_activity": safe_div(total_ad_orders, total_orders),
                "ad_gmv_base": total_ad_gmv_base,
                "ad_gmv_share": safe_div(total_ad_sales, total_ad_gmv_base),
                "score": sum(score_vals) / len(score_vals) if score_vals else None,
                "good": mt_r.get(code, {}).get("good", 0.0) + ele_r.get(code, {}).get("good", 0.0),
                "bad": mt_r.get(code, {}).get("bad", 0.0) + ele_r.get(code, {}).get("bad", 0.0),
            },
            "mt": {
                "sales": mt_sales,
                "sales_daily": safe_div(mt_sales, den),
                "discount": mt_discount,
                "discount_base": mt_sales + mt_discount,
                "discount_rate": safe_div(mt_discount, mt_sales + mt_discount),
                "orders": mt_orders,
                "orders_daily": safe_div(mt_orders, den),
                "at": safe_div(mt_sales, mt_orders),
                "exp_people": mt_exp,
                "exp_people_daily": safe_div(mt_exp, den),
                "entry_rate": safe_div(mt_entry, mt_exp),
                "order_rate": safe_div(mt_buyers, mt_entry),
                "repeat_rate": mt_repeat_values.get("repeat_rate"),
                "repeat_people": mt_repeat_values.get("repeat_people", 0.0),
                "repeat_order_people": mt_repeat_values.get("repeat_order_people", 0.0),
                "previous_repeat_rate": mt_previous_repeat.get(code, {}).get("repeat_rate"),
                "exp_count": mt_exp_count,
                "paid_exp": mt_paid_exp,
                "ad_share": safe_div(mt_paid_exp, mt_exp_count),
                "ad_spend": mt_spend,
                "avg_ad_spend": safe_div(mt_spend, den),
                "ad_visits": mt_visit_lift,
                "ad_roi": safe_div(mt_ad_sales, mt_spend),
                "ad_orig": mt_ad_sales,
                "ad_orders": mt_ad_orders,
                "ad_bid": safe_div(mt_spend, mt_visit_lift),
                "ad_activity": safe_div(mt_ad_orders, mt_orders),
                "ad_gmv_base": mt_ad_gmv_base,
                "ad_gmv_share": safe_div(mt_ad_sales, mt_ad_gmv_base),
                "score": mt_score.get(code),
                "good": mt_r.get(code, {}).get("good", 0.0),
                "bad": mt_r.get(code, {}).get("bad", 0.0),
            },
            "ele": {
                "sales": ele_sales,
                "sales_daily": safe_div(ele_sales, den),
                "discount": ele_discount,
                "discount_base": ele_sales + ele_discount,
                "discount_rate": safe_div(ele_discount, ele_sales + ele_discount),
                "orders": ele_orders,
                "orders_daily": safe_div(ele_orders, den),
                "at": safe_div(ele_sales, ele_orders),
                "exp_people": ele_exp,
                "exp_people_daily": safe_div(ele_exp, den),
                "entry_rate": safe_div(ele_entry, ele_exp),
                "order_rate": safe_div(ele_buyers, ele_entry),
                "repeat_rate": ele_repeat_values.get("repeat_rate"),
                "repeat_people": ele_repeat_values.get("repeat_people", 0.0),
                "repeat_order_people": ele_repeat_values.get("repeat_order_people", 0.0),
                "previous_repeat_rate": ele_previous_repeat.get(code, {}).get("repeat_rate"),
                "exp_count": ele_exp_count,
                "paid_exp": ele_paid_exp,
                "ad_share": safe_div(ele_paid_exp, ele_exp_count),
                "ad_spend": ele_spend,
                "avg_ad_spend": safe_div(ele_spend, den),
                "ad_visits": ele_visit_lift,
                "ad_roi": safe_div(ele_ad_sales, ele_spend),
                "ad_orig": ele_ad_sales,
                "ad_orders": ele_ad_orders,
                "ad_bid": safe_div(ele_spend, ele_visit_lift),
                "ad_activity": safe_div(ele_ad_orders, ele_orders),
                "ad_gmv_base": ele_ad_gmv_base,
                "ad_gmv_share": safe_div(ele_ad_sales, ele_ad_gmv_base),
                "score": ele_score.get(code),
                "good": ele_r.get(code, {}).get("good", 0.0),
                "bad": ele_r.get(code, {}).get("bad", 0.0),
            },
            "jd": {
                "sales": jd_sales,
                "sales_daily": safe_div(jd_sales, den),
                "discount": jd_discount,
                "discount_base": jd_sales + jd_discount,
                "discount_rate": safe_div(jd_discount, jd_sales + jd_discount),
                "orders": jd_orders,
                "orders_daily": safe_div(jd_orders, den),
                "at": safe_div(jd_sales, jd_orders),
            },
            "mini": {
                "sales": mini_sales,
                "sales_daily": safe_div(mini_sales, den),
                "discount": mini_discount,
                "discount_base": mini_sales + mini_discount,
                "discount_rate": safe_div(mini_discount, mini_sales + mini_discount),
                "orders": mini_orders,
                "orders_daily": safe_div(mini_orders, den),
                "at": safe_div(mini_sales, mini_orders),
            },
        }

    totals = {
        "biz_days": total_biz_days,
        "mt_promo_codes": set(mt_promo["code"].unique()),
        "ele_promo_codes": set(ele_promo["code"].unique()),
        "mt_store_codes": set(mt_store["code"].unique()),
        "ele_store_codes": set(ele_store["code"].unique()),
        "paid_exp_source": {
            "美团": "美团门店数据.曝光提升数(次)" if mt_paid_exp_from_store else "美团推广.曝光提升数(次)（美团门店数据缺少该列）",
            "饿了么": "饿了么门店数据.曝光提升数" if ele_paid_exp_from_store else "饿了么推广.曝光提升数（饿了么门店数据缺少该列）",
        },
    }
    for scope in ["total", "mt", "ele", "jd", "mini"]:
        subtotal: dict[str, float] = defaultdict(float)
        for code in [s.code for s in stores]:
            for key, value in metrics[code][scope].items():
                if key in {"sales_daily", "discount_rate", "orders_daily", "at", "exp_people_daily", "entry_rate", "order_rate", "repeat_rate", "previous_repeat_rate", "ad_share", "ad_roi", "ad_bid", "avg_ad_spend", "ad_activity", "ad_gmv_share", "score"}:
                    continue
                if isinstance(value, (int, float)):
                    subtotal[key] += float(value)
        den = total_biz_days or None
        subtotal["sales_daily"] = safe_div(subtotal["sales"], den)
        subtotal["discount_rate"] = safe_div(subtotal["discount"], subtotal.get("discount_base", 0.0))
        subtotal["orders_daily"] = safe_div(subtotal["orders"], den)
        subtotal["at"] = safe_div(subtotal["sales"], subtotal["orders"])
        subtotal["exp_people_daily"] = safe_div(subtotal["exp_people"], den)
        subtotal["entry_rate"] = safe_div(
            sum(metrics[c][scope].get("exp_people", 0) * (metrics[c][scope].get("entry_rate") or 0) for c in [s.code for s in stores]),
            subtotal["exp_people"],
        )
        # Use actual summed numerators for conversion rates.
        if scope == "mt":
            entry_sum = sum(mt_ag.get(s.code, {}).get("入店人数", 0.0) for s in stores)
            buyer_sum = sum(mt_ag.get(s.code, {}).get("下单人数", 0.0) for s in stores)
        elif scope == "ele":
            entry_sum = sum(ele_ag.get(s.code, {}).get("进店人数", 0.0) for s in stores)
            buyer_sum = sum(ele_ag.get(s.code, {}).get("下单人数", 0.0) for s in stores)
        elif scope in {"jd", "mini"}:
            entry_sum = 0.0
            buyer_sum = 0.0
        else:
            entry_sum = sum(mt_ag.get(s.code, {}).get("入店人数", 0.0) + ele_ag.get(s.code, {}).get("进店人数", 0.0) for s in stores)
            buyer_sum = sum(mt_ag.get(s.code, {}).get("下单人数", 0.0) + ele_ag.get(s.code, {}).get("下单人数", 0.0) for s in stores)
        subtotal["entry_rate"] = safe_div(entry_sum, subtotal["exp_people"])
        subtotal["order_rate"] = safe_div(buyer_sum, entry_sum)
        subtotal["repeat_rate"] = safe_div(subtotal.get("repeat_people", 0.0), subtotal.get("repeat_order_people", 0.0))
        previous_repeat = mt_previous_repeat if scope == "mt" else ele_previous_repeat
        subtotal["previous_repeat_rate"] = safe_div(
            sum(scalar_num(item.get("repeat_people")) for item in previous_repeat.values()),
            sum(scalar_num(item.get("repeat_order_people")) for item in previous_repeat.values()),
        )
        subtotal["ad_share"] = safe_div(subtotal["paid_exp"], subtotal["exp_count"])
        subtotal["ad_roi"] = safe_div(subtotal["ad_orig"], subtotal["ad_spend"])
        subtotal["ad_bid"] = safe_div(subtotal.get("ad_spend", 0.0), subtotal.get("ad_visits", 0.0))
        subtotal["avg_ad_spend"] = safe_div(subtotal.get("ad_spend", 0.0), den)
        subtotal["ad_activity"] = safe_div(subtotal.get("ad_orders", 0.0), subtotal.get("orders", 0.0))
        ad_gmv_base = subtotal.get("ad_gmv_base", 0.0) if scope in {"total", "mt", "ele"} else subtotal.get("sales", 0.0)
        subtotal["ad_gmv_share"] = safe_div(subtotal["ad_orig"], ad_gmv_base)
        totals[scope] = subtotal
    return metrics, totals


def compute_distance(mt_to_code: dict[str, str], ele_to_code: dict[str, str]) -> dict[str, dict[str, dict[str, float]]]:
    df = rename_columns_by_alias(
        read_excel("ora_订单距离分布_2026-06-22.xlsx", sheet_name="订单分布"),
        DISTANCE_COLUMNS,
        source_name="ora_订单距离分布_2026-06-22.xlsx",
        required=["平台门店ID", "平台", "订单数"],
    )
    df["_id"] = df["平台门店ID"].map(norm_id)
    result: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: {"mt": {}, "ele": {}, "total": {}})
    for _, row in df.iterrows():
        platform = str(row["平台"])
        code = mt_to_code.get(row["_id"]) if platform == "美团" else ele_to_code.get(row["_id"])
        if not code:
            continue
        shares = {
            "0_1": pct(row.get("[0,0.5Km)")) + pct(row.get("[0.5,0.8Km)")) + pct(row.get("[0.8,1.0Km)")),
            "1_3": pct(row.get("[1.0,2.0Km)")) + pct(row.get("[2.0,3.0Km)")),
            "gt3": pct(row.get("[3.0,4.0Km)")) + pct(row.get("[4.0,5.0Km)")) + pct(row.get(">5.0Km")),
        }
        count = scalar_num(row.get("订单数"))
        scope = "mt" if platform == "美团" else "ele"
        data = result[code][scope]
        data["total_count"] = data.get("total_count", 0.0) + count
        for key, share in shares.items():
            count_key = f"{key}_count"
            data[count_key] = data.get(count_key, 0.0) + share * count
    for code, data in result.items():
        data["total"]["total_count"] = sum(data[scope].get("total_count", 0.0) for scope in ("mt", "ele"))
        for key in ("0_1", "1_3", "gt3"):
            count_key = f"{key}_count"
            data["total"][count_key] = sum(data[scope].get(count_key, 0.0) for scope in ("mt", "ele"))
            for scope in ("mt", "ele", "total"):
                data[scope][key] = safe_div(data[scope].get(count_key, 0.0), data[scope].get("total_count", 0.0)) or 0.0
    return result


def compute_paid_intervals(mt_to_code: dict[str, str], ele_to_code: dict[str, str], stores: list[Store] | None = None) -> tuple[dict[str, dict[str, dict[str, float]]], dict[str, Any]]:
    result: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: {"mt": {}, "ele": {}, "total": {}})
    audit: dict[str, Any] = {}
    if stores is None:
        stores = build_store_list()[0]

    code_lookup = {store.code.upper(): store.code for store in stores}
    store_name_items: list[tuple[str, str]] = []
    for store in stores:
        for name in [store.name, store.name_full, store.code]:
            key = norm_store_name(name)
            if key:
                store_name_items.append((key, store.code))

    def match_by_name(value: Any) -> str | None:
        key = norm_store_name(value)
        if not key:
            return None
        exact = {name_key: code for name_key, code in store_name_items}
        if key in exact:
            return exact[key]
        matches = [code for name_key, code in store_name_items if name_key and (name_key in key or key in name_key)]
        return matches[0] if len(set(matches)) == 1 else None

    def assign_codes(df: pd.DataFrame, platform: str) -> pd.Series:
        platform_map = mt_to_code if platform == "mt" else ele_to_code
        code = pd.Series([None] * len(df), index=df.index, dtype="object")

        id_cols = (
            ["美团门店ID", "门店id", "门店ID", "平台门店ID", "门店编号"]
            if platform == "mt"
            else ["饿了么门店ID", "门店编号", "门店id", "门店ID", "平台门店ID"]
        )
        match_counts: dict[str, int] = {}
        for col in id_cols:
            if col not in df.columns:
                continue
            mapped = df[col].map(norm_id).map(platform_map)
            fill_mask = code.isna() & mapped.notna()
            code.loc[fill_mask] = mapped.loc[fill_mask]
            match_counts[f"id:{col}"] = int(fill_mask.sum())

        for col in ["店号", "门店编码", "门店代码"]:
            if col not in df.columns:
                continue
            mapped = df[col].astype(str).str.strip().str.upper().map(code_lookup)
            fill_mask = code.isna() & mapped.notna()
            code.loc[fill_mask] = mapped.loc[fill_mask]
            match_counts[f"code:{col}"] = int(fill_mask.sum())

        for col in ["店名", "门店名称", "店铺名称", "外卖通门店名称"]:
            if col not in df.columns:
                continue
            mapped = df[col].apply(match_by_name)
            fill_mask = code.isna() & mapped.notna()
            code.loc[fill_mask] = mapped.loc[fill_mask]
            match_counts[f"name:{col}"] = int(fill_mask.sum())

        audit[f"{platform}_match_counts"] = match_counts
        return code

    def prepare_orders(fname: str, platform: str) -> pd.DataFrame:
        df = current_rows(
            rename_columns_by_alias(read_excel(fname), MT_ORDER_COLUMNS if platform == "mt" else ELE_ORDER_COLUMNS, source_name=fname, required=["日期"]),
            "日期",
        )
        df["code"] = assign_codes(df, platform)
        if "订单状态" in df.columns:
            if platform == "mt":
                df = df[df["订单状态"].isin(["已完成", "已接单"])].copy()
            else:
                df = df[df["订单状态"].eq("订单完结")].copy()
        paid_col = "订单实付" if platform == "mt" else "顾客实付"
        audit[f"{platform}_paid_column"] = paid_col if paid_col in df.columns else f"missing:{paid_col}"
        if paid_col not in df.columns:
            return df.iloc[0:0].copy()
        df["_paid"] = to_num(df[paid_col])
        return df[df["code"].notna()].copy()

    mt = prepare_orders("美团订单数据.xlsx", "mt")
    ele = prepare_orders("饿了么订单数据.xlsx", "ele")
    audit["mt_order_matched_rows"] = int(len(mt))
    audit["ele_order_matched_rows"] = int(len(ele))

    def counts(df: pd.DataFrame) -> dict[str, dict[str, float]]:
        out: dict[str, dict[str, float]] = {}
        for code, group in df.groupby("code"):
            paid = group["_paid"]
            c0 = int(((paid >= 0) & (paid < 20)).sum())
            c1 = int(((paid >= 20) & (paid < 30)).sum())
            c2 = int((paid >= 30).sum())
            total = c0 + c1 + c2
            out[str(code)] = {
                "0_20_count": c0,
                "20_30_count": c1,
                "gt30_count": c2,
                "total_count": total,
                "0_20": safe_div(c0, total) or 0.0,
                "20_30": safe_div(c1, total) or 0.0,
                "gt30": safe_div(c2, total) or 0.0,
            }
        return out

    mt_counts = counts(mt)
    ele_counts = counts(ele)
    all_codes = set(mt_counts) | set(ele_counts)
    for code in all_codes:
        result[code]["mt"] = mt_counts.get(code, {"0_20": 0.0, "20_30": 0.0, "gt30": 0.0, "total_count": 0, "0_20_count": 0, "20_30_count": 0, "gt30_count": 0})
        result[code]["ele"] = ele_counts.get(code, {"0_20": 0.0, "20_30": 0.0, "gt30": 0.0, "total_count": 0, "0_20_count": 0, "20_30_count": 0, "gt30_count": 0})
        total_count = result[code]["mt"]["total_count"] + result[code]["ele"]["total_count"]
        result[code]["total"]["total_count"] = total_count
        for bucket, count_key in [("0_20", "0_20_count"), ("20_30", "20_30_count"), ("gt30", "gt30_count")]:
            count = result[code]["mt"].get(count_key, 0) + result[code]["ele"].get(count_key, 0)
            result[code]["total"][count_key] = count
            result[code]["total"][bucket] = safe_div(count, total_count) or 0.0
    return result, audit


PACKAGE_CANONICAL = [
    "恰巴塔x拿铁套餐",
    "深刻拿铁（双杯）",
    "深刻拿铁+超大杯耶加雪菲美式",
    "恰巴塔x美式套餐",
    "超大杯美式·耶加雪菲（双杯）",
    "超大杯美式·红宝石瑰夏（双杯）",
    "车厘子可可拿铁（双杯）",
    "瑰夏滴滤咖啡套餐",
    "超大杯美式4选2",
    "经典咖啡组合",
    "零咖饮品4选2",
    "【赠冰箱贴】哥斯达黎加新品选2",
]
PACKAGE_ALIASES = {
    "超大杯美式·红宝石瑰夏（双杯套餐）": "超大杯美式·红宝石瑰夏（双杯）",
    "瑰夏滴滤咖啡套餐": "瑰夏滴滤咖啡套餐",
    "超大杯美式4选2": "超大杯美式4选2",
    "超大杯美式四选二": "超大杯美式4选2",
    "经典咖啡组合": "经典咖啡组合",
    "零咖饮品4选2": "零咖饮品4选2",
    "零咖饮品四选二": "零咖饮品4选2",
    "【赠冰箱贴】哥斯达黎加新品选2": "【赠冰箱贴】哥斯达黎加新品选2",
}


def clean_product_name(name: Any) -> str:
    cleaned = re.sub(r"\s+", "", str(name).strip())
    if cleaned == "【当季新品】双杯尝鲜套餐1":
        return "【当季新品】双杯尝鲜套餐"
    return cleaned


def norm_product(name: str) -> str:
    return clean_product_name(name).replace("(", "（").replace(")", "）")


def canonical_package(name: Any) -> str | None:
    if pd.isna(name):
        return None
    raw = clean_product_name(name)
    n = norm_product(raw)
    if all(part in n for part in ["超大杯美式", "4选2"]):
        return "超大杯美式4选2"
    if all(part in n for part in ["超大杯美式", "红宝石瑰夏", "双杯"]):
        return "超大杯美式·红宝石瑰夏（双杯）"
    for alias, canon in PACKAGE_ALIASES.items():
        if norm_product(alias) == n or norm_product(alias) in n:
            return canon
    for canon in PACKAGE_CANONICAL:
        cn = norm_product(canon)
        if cn == n or cn in n:
            return canon
    if "套餐" in raw or "双杯" in raw or "双大杯" in raw or "选" in raw or "+" in raw or "＋" in raw:
        return raw
    return None


def infer_category(name: str, category_map: dict[str, str]) -> str:
    if name in category_map:
        return category_map[name]
    n = norm_product(name)
    for key, value in category_map.items():
        if norm_product(key) == n:
            return value
    if any(word in name for word in ["恰巴塔", "羊角", "贝果", "三明治"]):
        return "面包烘焙"
    if any(word in name for word in ["咖啡豆", "挂耳", "牛奶"]):
        return "零售"
    return "饮品"


def compute_products(prev_wb, total_store_days: int) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, float], dict[str, float], list[str]]:
    category_map: dict[str, str] = {}
    prev_single = prev_wb["商品销售排行-单品"]
    prev_single_total_row = find_label_row(prev_single, "总计", None, 2) or 63
    for row in range(2, prev_single_total_row):
        name = prev_single.cell(row, 3).value
        cat = prev_single.cell(row, 2).value
        if name and cat and not str(cat).startswith("="):
            category_map[str(name)] = str(cat)
    single_excluded_products = {
        norm_product(name)
        for name in [
            "配送服务费",
            "外卖餐盒费",
            "常规浓缩/浓度（ORA）",
            "加蜂蜜（ORA）",
            "加全脂奶（ORA）",
            "加手作祁红茉香茶蜜（ORA）",
            "加燕麦奶（ORA）",
            "加长白山天然椴树蜜",
            "加燕麦奶",
            "加牛奶",
            "加手作祁红茉香茶蜜",
            "抹茶加份（ORA）",
            "浓缩加份（ORA）",
            "浓缩减份（ORA）",
            "咸芝士奶盖（ORA）",
            "咸芝士奶盖（分装）",
        ]
    }

    def load_ora_product_table() -> pd.DataFrame:
        return read_excel_columns(
            "Ora外送商品数据.xlsx",
            {
                "date_id": ["date_id"],
                "sku_name": ["sku_name"],
                "quantity": ["quantity"],
                "gross_amount": ["gross_amount"],
            },
        )

    def single_aggregate_from_ora_product() -> pd.DataFrame:
        df = period_rows(load_ora_product_table(), "date_id", START, END)
        df = df[df["sku_name"].notna()].copy()
        df["_name"] = df["sku_name"].map(clean_product_name)
        df = df[(df["_name"] != "") & (df["_name"].str.lower() != "nan")].copy()
        df["_qty"] = to_num(df["quantity"])
        df["_sales"] = to_num(df["gross_amount"])
        df = df[(df["_qty"] > 0) & (df["_sales"] > 0)].copy()
        df = df[~df["_name"].apply(lambda x: norm_product(x) in single_excluded_products)].copy()
        df = df[df["_name"].apply(lambda x: canonical_package(x) is None)].copy()
        single = df[["_name", "_qty", "_sales"]]
        if single.empty:
            return pd.DataFrame(columns=["_name", "qty", "sales"])
        out = single.groupby("_name", as_index=False).agg(qty=("_qty", "sum"), sales=("_sales", "sum"))
        return out.sort_values(["qty", "sales"], ascending=[False, False])

    def load_product_period(start: pd.Timestamp, end: pd.Timestamp) -> tuple[pd.DataFrame, pd.DataFrame]:
        mt = period_rows(
            read_excel_columns(
                "美团商品数据.xlsx",
                {
                    "日期": ["日期"],
                    "商品名": ["商品名", "商品名称"],
                    "商品销量": ["商品销量", "销量"],
                    "商品销售额": ["商品销售额", "销售额"],
                },
            ),
            "日期",
            start,
            end,
        )
        mt["_name"] = mt["商品名"].map(clean_product_name)
        mt["_qty"] = to_num(mt["商品销量"])
        mt["_sales"] = to_num(mt["商品销售额"])
        mt = mt[(mt["_qty"] > 0) & (mt["_sales"] > 0)].copy()
        mt["_is_package"] = mt["_name"].apply(lambda x: canonical_package(x) is not None)

        ele = period_rows(
            read_excel_columns(
                "饿了么商品数据.xlsx",
                {
                    "日期": ["日期"],
                    "商品名称": ["商品名称", "商品名"],
                    "销量": ["销量", "商品销量"],
                    "销售额": ["销售额", "商品销售额"],
                },
                sheet_name="data",
                optional_columns={
                    "是否套餐": ["是否套餐"],
                    "是否配料": ["是否配料"],
                },
            ),
            "日期",
            start,
            end,
        )
        ele["_name"] = ele["商品名称"].map(clean_product_name)
        ele["_qty"] = to_num(ele["销量"])
        ele["_sales"] = to_num(ele["销售额"])
        ele = ele[(ele["_qty"] > 0) & (ele["_sales"] > 0)].copy()
        ele["_is_package"] = ele["_name"].apply(lambda x: canonical_package(x) is not None)
        if "是否配料" in ele.columns:
            ele["_is_addon"] = ele["是否配料"].astype(str).eq("是")
        else:
            ele["_is_addon"] = False
        return mt, ele

    def single_aggregate(mt: pd.DataFrame, ele: pd.DataFrame) -> pd.DataFrame:
        single_parts = [
            mt[(mt["_sales"] > 0) & (~mt["_is_package"])][["_name", "_qty", "_sales"]],
            ele[(ele["_sales"] > 0) & (~ele["_is_package"]) & (~ele["_is_addon"])][["_name", "_qty", "_sales"]],
        ]
        single = pd.concat(single_parts, ignore_index=True)
        if single.empty:
            return pd.DataFrame(columns=["_name", "qty", "sales"])
        out = single.groupby("_name", as_index=False).agg(qty=("_qty", "sum"), sales=("_sales", "sum"))
        return out.sort_values(["qty", "sales"], ascending=[False, False])

    def package_lookup(mt: pd.DataFrame, ele: pd.DataFrame) -> dict[str, dict[str, float]]:
        pkg_frames = []
        mt_pkg = mt[mt["_is_package"]].copy()
        mt_pkg["_canon"] = mt_pkg["_name"].apply(lambda x: canonical_package(x) or str(x).strip())
        pkg_frames.append(mt_pkg[["_canon", "_qty", "_sales"]])
        ele_pkg = ele[ele["_is_package"]].copy()
        ele_pkg["_canon"] = ele_pkg["_name"].apply(lambda x: canonical_package(x) or str(x).strip())
        pkg_frames.append(ele_pkg[["_canon", "_qty", "_sales"]])
        packages = pd.concat(pkg_frames, ignore_index=True)
        packages = packages[packages["_canon"].notna()]
        if packages.empty:
            return {}
        pkg_ag = packages.groupby("_canon", as_index=False).agg(qty=("_qty", "sum"), sales=("_sales", "sum"))
        return {str(r["_canon"]): {"qty": float(r["qty"]), "sales": float(r["sales"])} for _, r in pkg_ag.iterrows()}

    mt, ele = load_product_period(START, END)
    single_ag = single_aggregate_from_ora_product()

    prev_single_qty: dict[str, float] = {}
    for row in range(2, prev_single_total_row):
        name = prev_single.cell(row, 3).value
        qty = prev_single.cell(row, 4).value
        if (
            name
            and norm_product(str(name)) not in single_excluded_products
            and canonical_package(str(name)) is None
        ):
            cleaned_name = clean_product_name(name)
            prev_single_qty[cleaned_name] = prev_single_qty.get(cleaned_name, 0.0) + float(qty or 0)

    rows: list[dict[str, Any]] = []
    denom = total_store_days or PERIOD_DAYS
    for _, row in single_ag.iterrows():
        name = str(row["_name"])
        qty = float(row["qty"])
        if abs(qty) < 1e-12 and abs(prev_single_qty.get(name, 0.0)) < 1e-12:
            continue
        rows.append(
            {
                "name": name,
                "category": infer_category(name, category_map),
                "qty": qty,
                "usd": safe_div(qty, denom),
                "sales": float(row["sales"]),
            }
        )

    prev_pkg_qty: dict[str, float] = {}
    prev_pkg = prev_wb["商品销售排行-套餐"]
    prev_pkg_total_row = find_label_row(prev_pkg, "总计", None, 1) or 9
    for row in range(2, prev_pkg_total_row):
        name = prev_pkg.cell(row, 2).value
        qty = prev_pkg.cell(row, 3).value
        if name:
            canon = canonical_package(name) or str(name)
            prev_pkg_qty[canon] = prev_pkg_qty.get(canon, 0.0) + float(qty or 0)

    pkg_lookup = package_lookup(mt, ele)
    new_packages = sorted([name for name in pkg_lookup if name not in PACKAGE_CANONICAL], key=lambda n: pkg_lookup[n]["qty"], reverse=True)

    pkg_rows: list[dict[str, Any]] = []
    for name in PACKAGE_CANONICAL + new_packages:
        vals = pkg_lookup.get(name, {"qty": 0.0, "sales": 0.0})
        qty = float(vals["qty"])
        # Only current products are visible. Prior-only products still belong to
        # the previous-period total and share denominator below.
        if abs(qty) < 1e-12:
            continue
        pkg_rows.append({"name": name, "qty": qty, "usd": safe_div(qty, denom), "sales": vals["sales"]})
    pkg_rows.sort(key=lambda item: (-float(item.get("qty") or 0), -float(item.get("sales") or 0), str(item.get("name") or "")))
    visible_package_names = {str(item["name"]) for item in pkg_rows}
    new_packages = [name for name in new_packages if name in visible_package_names]

    return rows, pkg_rows, prev_single_qty, prev_pkg_qty, new_packages


def compute_complaints() -> tuple[dict[str, float], list[dict[str, Any]]]:
    categories = ["少餐具", "少菜品", "少酱料", "送错餐", "未看备注", "菜品口味", "菜品质量", "性价比低", "菜品异物", "客户原因", "物流问题", "服务态度差", "包装问题", "其他"]
    summary = read_excel("ora_评价汇总_2026-06-15~2026-06-21.xlsx", sheet_name="双平台中差评汇总", header=None)
    current_counts = {cat: 0.0 for cat in categories}
    # The sheet repeats the same category block for 双平台, 饿了么, and 美团.
    # Use only the first 14-row 双平台 block (Excel rows 7:20).
    for _, row in summary.iloc[6:20].iterrows():
        cat = row.iloc[3] if len(row) > 3 else None
        stat = row.iloc[4] if len(row) > 4 else None
        if cat in current_counts:
            current_counts[cat] += float(pd.to_numeric(stat, errors="coerce") or 0)

    data = rename_columns_by_alias(
        read_excel("ora_评价汇总_2026-06-15~2026-06-21.xlsx", sheet_name="数据源"),
        REVIEW_SOURCE_COLUMNS,
        source_name="ora_评价汇总_2026-06-15~2026-06-21.xlsx 数据源",
        required=["外卖通门店名称"],
    )
    for col in categories:
        if col not in data:
            data[col] = 0
    grouped = data.groupby("外卖通门店名称", as_index=False)[categories].sum()
    grouped["total_bad"] = grouped[categories].sum(axis=1)
    grouped = grouped[grouped["total_bad"] > 0].sort_values("total_bad", ascending=False).head(10)
    rows = []
    for _, row in grouped.iterrows():
        rows.append({"store": row["外卖通门店名称"], "total": float(row["total_bad"]), **{cat: float(row[cat]) for cat in categories}})
    return current_counts, rows


def compute_delivery(mt_to_code: dict[str, str], ele_to_code: dict[str, str]) -> tuple[dict[str, float], dict[str, float], dict[str, int], dict[str, int]]:
    mt = rename_columns_by_alias(
        read_excel("美团平均配送时长ora_自定义报表_2026-06-15_2026-06-21.xlsx"),
        DELIVERY_COLUMNS,
        source_name="美团平均配送时长ora_自定义报表_2026-06-15_2026-06-21.xlsx",
        required=["平台门店ID", "平均配送时长"],
    )
    mt["_id"] = mt["平台门店ID"].map(norm_id)
    mt["code"] = mt["_id"].map(mt_to_code)
    mt_delivery = {str(code): float(to_num(group["平均配送时长"]).mean()) for code, group in mt[mt["code"].notna()].groupby("code")}

    mt_orders = current_rows(
        rename_columns_by_alias(read_excel("美团订单数据.xlsx"), MT_ORDER_COLUMNS, source_name="美团订单数据.xlsx", required=["日期"]),
        "日期",
    )
    mt_id_col = next((col for col in ("门店id", "门店ID", "美团门店ID", "平台门店ID") if col in mt_orders.columns), None)
    if mt_id_col is None:
        raise KeyError("美团订单数据.xlsx 缺少门店ID")
    mt_orders = mt_orders[mt_orders["订单状态"].eq("已完成")].copy()
    if "是否预订单" in mt_orders.columns:
        mt_orders = mt_orders[mt_orders["是否预订单"].astype(str).eq("否")].copy()
    mt_orders["code"] = mt_orders[mt_id_col].map(norm_id).map(mt_to_code)
    mt_counts = {str(code): int(len(group)) for code, group in mt_orders[mt_orders["code"].notna()].groupby("code")}

    ele = current_rows(
        rename_columns_by_alias(read_excel("饿了么订单数据.xlsx"), ELE_ORDER_COLUMNS, source_name="饿了么订单数据.xlsx", required=["日期", "门店编号"]),
        "日期",
    )
    ele["_id"] = ele["门店编号"].map(norm_id)
    ele["code"] = ele["_id"].map(ele_to_code)
    ele = ele[ele["code"].notna()].copy()
    if "订单状态" in ele.columns:
        ele = ele[ele["订单状态"].eq("订单完结")].copy()
    if "是否预订单" in ele.columns:
        ele = ele[ele["是否预订单"].astype(str).eq("否")].copy()
    ele["_accept"] = pd.to_datetime(ele["接单时间"], errors="coerce")
    ele["_done"] = pd.to_datetime(ele["完成时间"], errors="coerce")
    ele["_minutes"] = (ele["_done"] - ele["_accept"]).dt.total_seconds() / 60
    ele = ele[(ele["_minutes"].notna()) & (ele["_minutes"] >= 0)]
    ele_delivery = {str(code): float(group["_minutes"].mean()) for code, group in ele.groupby("code")}
    ele_counts = {str(code): int(len(group)) for code, group in ele.groupby("code")}
    return mt_delivery, ele_delivery, mt_counts, ele_counts


def compact_period_schema(sheet) -> dict[str, dict[str, dict[str, int | None]]] | None:
    """Resolve the redesigned compact period page by section labels and headers."""
    op_row = find_section_header_row(sheet, "营业数据", 3, 2, 3)
    total_anchor = first_header_col(sheet, op_row, ["总sales"], exact=True)
    total_daily_anchor = first_header_col(sheet, op_row, ["Sales_日均"], exact=True)
    mt_anchor = first_header_col(sheet, op_row, ["美团Sales_日均"], exact=True)
    ele_anchor = first_header_col(sheet, op_row, ["饿了么Sales_日均"], exact=True)
    mini_anchor = first_header_col(sheet, op_row, ["小程序Sales_日均"], exact=True)
    if not all((total_anchor, total_daily_anchor, mt_anchor, ele_anchor, mini_anchor)):
        return None
    # The compact page places 总sales before Sales_日均. The legacy page uses
    # the opposite order, so this structural check avoids treating it as the
    # redesigned schema even when both layouts share several header names.
    if total_daily_anchor != total_anchor + 1:
        return None

    def col(row: int, names: list[str], start: int, end: int, exact: bool = True) -> int | None:
        return first_header_col(sheet, row, names, start, end, exact)

    def cols(row: int, names: list[str], start: int, end: int, exact: bool = True) -> list[int]:
        return header_cols(sheet, row, names, start, end, exact)

    def adjacent(metric_col: int | None, end: int) -> int | None:
        if not metric_col or metric_col >= end:
            return None
        return metric_col + 1

    op_ranges = {
        "total": (total_anchor, mt_anchor - 1),
        "mt": (mt_anchor, ele_anchor - 1),
        "ele": (ele_anchor, mini_anchor - 1),
        "mini": (mini_anchor, sheet.max_column or mini_anchor),
    }
    schema: dict[str, dict[str, dict[str, int | None]]] = {"营业数据": {}, "流量数据": {}, "推广数据": {}, "门店评分": {}}

    total_start, total_end = op_ranges["total"]
    total_orders = col(op_row, ["ADT_日均"], total_start, total_end, exact=True)
    total_at = col(op_row, ["AT"], total_start, total_end, exact=True)
    schema["营业数据"]["total"] = {
        "sales": total_anchor,
        "sales_daily": total_daily_anchor,
        "sales_growth": adjacent(total_daily_anchor, total_end),
        "orders_daily": total_orders,
        "orders_growth": adjacent(total_orders, total_end),
        "at": total_at,
        "at_delta": adjacent(total_at, total_end),
    }
    for scope in ("mt", "ele"):
        start, end = op_ranges[scope]
        discount_col = col(op_row, ["折扣率"], start, end, exact=True)
        orders_col = col(op_row, ["ADT_日均"], start, end, exact=True)
        at_col = col(op_row, ["AT"], start, end, exact=True)
        schema["营业数据"][scope] = {
            "sales_daily": start,
            "sales_growth": adjacent(start, end),
            "discount_rate": discount_col,
            "discount_delta": adjacent(discount_col, end),
            "orders_daily": orders_col,
            "orders_growth": adjacent(orders_col, end),
            "at": at_col,
            "at_delta": adjacent(at_col, end),
        }
    start, end = op_ranges["mini"]
    mini_discount = col(op_row, ["折扣率"], start, end, exact=True)
    mini_orders = col(op_row, ["ADT_日均"], start, end, exact=True)
    mini_at = col(op_row, ["AT"], start, end, exact=True)
    schema["营业数据"]["mini"] = {
        "sales_daily": start,
        "sales_growth": adjacent(start, end),
        "discount_rate": mini_discount,
        "discount_delta": adjacent(mini_discount, end),
        "orders_daily": mini_orders,
        "orders_growth": adjacent(mini_orders, end),
        "at": mini_at,
        "at_delta": adjacent(mini_at, end),
    }

    traffic_row = find_section_header_row(sheet, "流量数据", 32, 2, 3)
    mt_traffic = first_header_col(sheet, traffic_row, ["美团曝光人数_日均"], exact=True)
    ele_traffic = first_header_col(sheet, traffic_row, ["饿了么曝光人数_日均"], exact=True)
    if mt_traffic and ele_traffic:
        for scope, start, end in (
            ("mt", mt_traffic, ele_traffic - 1),
            ("ele", ele_traffic, sheet.max_column or ele_traffic),
        ):
            week_cols = cols(traffic_row, ["周环比%"], start, end, exact=True)
            schema["流量数据"][scope] = {
                "exp_people_daily": start,
                "exp_growth": week_cols[0] if len(week_cols) > 0 else None,
                "entry_rate": col(traffic_row, ["进店转化率"], start, end, exact=True),
                "entry_delta": week_cols[1] if len(week_cols) > 1 else None,
                "order_rate": col(traffic_row, ["下单转化率"], start, end, exact=True),
                "order_delta": week_cols[2] if len(week_cols) > 2 else None,
                "repeat_rate": col(traffic_row, ["复购率"], start, end, exact=True),
                "repeat_delta": week_cols[3] if len(week_cols) > 3 else None,
            }

    promo_row = find_section_header_row(sheet, "推广数据", 61, 2, 3)
    mt_promo = first_header_col(sheet, promo_row, ["美团推广消耗", "美团推广曝光次数"], exact=True)
    ele_promo = first_header_col(sheet, promo_row, ["饿了么推广消耗", "饿了么推广曝光次数"], exact=True)
    if mt_promo and ele_promo:
        for scope, start, end in (
            ("mt", mt_promo, ele_promo - 1),
            ("ele", ele_promo, sheet.max_column or ele_promo),
        ):
            schema["推广数据"][scope] = {
                "ad_spend": col(promo_row, ["美团推广消耗", "饿了么推广消耗", "消耗金额"], start, end, exact=True),
                "spend_growth": col(promo_row, ["消耗环比%"], start, end, exact=True),
                "ad_orig": col(promo_row, ["推广GMV"], start, end, exact=True),
                "gmv_growth": col(promo_row, ["GMV环比%"], start, end, exact=True),
                "ad_roi": col(promo_row, PROMO_ROI_ALIASES, start, end, exact=False),
                "roi_delta": col(promo_row, ["周环比%"], start, end, exact=True),
                "ad_gmv_share": col(promo_row, ["广告GMV占比"], start, end, exact=True),
            }

    score_row = find_section_header_row(sheet, "门店评分", 90, 2, 3)
    schema["门店评分"]["mt"] = {
        "score": col(score_row, ["美团评分"], 1, sheet.max_column or 1, exact=True),
        "good": col(score_row, ["好评数"], 1, (first_header_col(sheet, score_row, ["饿了么评分"], exact=True) or (sheet.max_column or 1)) - 1, exact=True),
        "bad": col(score_row, ["中差评"], 1, (first_header_col(sheet, score_row, ["饿了么评分"], exact=True) or (sheet.max_column or 1)) - 1, exact=True),
    }
    ele_score_anchor = first_header_col(sheet, score_row, ["饿了么评分"], exact=True)
    schema["门店评分"]["ele"] = {
        "score": ele_score_anchor,
        "good": col(score_row, ["好评数"], ele_score_anchor or 1, sheet.max_column or 1, exact=True),
        "bad": col(score_row, ["中差评"], ele_score_anchor or 1, sheet.max_column or 1, exact=True),
    }
    return schema


def legacy_period_value_schema() -> dict[str, dict[str, dict[str, int | None]]]:
    return {
        "营业数据": {
            "total": {"sales_daily": 4, "sales": 5, "discount_rate": 8, "orders_daily": 9, "orders": 10, "at": 11},
            "mt": {"sales_daily": 14, "sales": 15, "discount_rate": 18, "orders_daily": 19, "orders": 20, "at": 21},
            "ele": {"sales_daily": 24, "sales": 25, "discount_rate": 28, "orders_daily": 29, "orders": 30, "at": 31},
            "mini": {"sales_daily": 43, "sales": 44, "discount_rate": 47, "orders_daily": 48, "orders": 49, "at": 50},
        },
        "流量数据": {
            "mt": {"exp_people_daily": 14, "entry_rate": 17, "order_rate": 19},
            "ele": {"exp_people_daily": 24, "entry_rate": 27, "order_rate": 29},
        },
        "推广数据": {
            "mt": {"ad_spend": 17, "ad_roi": 19, "ad_orig": 20, "ad_gmv_share": 21},
            "ele": {"ad_spend": 27, "ad_roi": 29, "ad_orig": 30, "ad_gmv_share": 31},
        },
        "门店评分": {
            "mt": {"score": 14, "good": 16, "bad": 17},
            "ele": {"score": 24, "good": 26, "bad": 27},
        },
    }


def period_value_schema(sheet) -> dict[str, dict[str, dict[str, int | None]]]:
    return compact_period_schema(sheet) or legacy_period_value_schema()


def write_main_sheet_compact(wb, prev_wb, stores: list[Store], metrics: dict[str, dict[str, Any]], totals: dict[str, Any]) -> None:
    ws = wb[CURRENT_SHEET]
    prev = previous_period_sheet(prev_wb)
    schema = compact_period_schema(ws)
    if schema is None:
        raise RuntimeError("新版周期页表头识别失败")
    prev_schema = period_value_schema(prev)

    row_maps = {title: section_store_row_maps(ws, title, 3, 120) for title in ("营业数据", "流量数据", "推广数据", "门店评分")}
    prev_row_maps = {title: section_store_row_maps(prev, title, 3, 120) for title in ("营业数据", "流量数据", "推广数据", "门店评分")}

    def prev_metric(title: str, scope: str, key: str, row: int | None) -> Any:
        col_idx = prev_schema.get(title, {}).get(scope, {}).get(key)
        return get_prev(prev, row, col_idx) if row and col_idx else None

    def put(row: int, col_idx: int | None, value: Any, fmt: str | None = None) -> None:
        if not col_idx:
            return
        write(ws.cell(row, col_idx), value)
        if fmt:
            ws.cell(row, col_idx).number_format = fmt

    prev_open_dates: dict[str, date] = {}
    for store in stores:
        prev_row = matched_row_by_store(store, *prev_row_maps["营业数据"])
        if prev_row:
            parsed = parse_open_date_value(prev.cell(prev_row, 1).value)
            if parsed:
                prev_open_dates[store.code] = parsed

    def write_operating(row: int, data: dict[str, Any], prev_row: int | None) -> None:
        for scope in ("total", "mt", "ele", "mini"):
            cols_map = schema["营业数据"].get(scope, {})
            values = data[scope]
            put(row, cols_map.get("sales"), values.get("sales"), "#,##0")
            put(row, cols_map.get("sales_daily"), values.get("sales_daily"), "#,##0")
            put(row, cols_map.get("sales_growth"), growth(values.get("sales_daily"), prev_metric("营业数据", scope, "sales_daily", prev_row)), "0.0%")
            put(row, cols_map.get("discount_rate"), values.get("discount_rate"), "0.0%")
            put(row, cols_map.get("discount_delta"), diff(values.get("discount_rate"), prev_metric("营业数据", scope, "discount_rate", prev_row)), "0.0%")
            put(row, cols_map.get("orders_daily"), values.get("orders_daily"), "#,##0")
            put(row, cols_map.get("orders_growth"), growth(values.get("orders_daily"), prev_metric("营业数据", scope, "orders_daily", prev_row)), "0.0%")
            put(row, cols_map.get("at"), values.get("at"), "0.0")
            put(row, cols_map.get("at_delta"), diff(values.get("at"), prev_metric("营业数据", scope, "at", prev_row)), "0.0")

    for store in stores:
        row = matched_row_by_store(store, *row_maps["营业数据"])
        if not row:
            continue
        open_date = prev_open_dates.get(store.code) or metrics[store.code].get("open_date")
        if open_date:
            put(row, 1, open_date)
            ws.cell(row, 1).number_format = "yyyy/m/d"
        prev_row = matched_row_by_store(store, *prev_row_maps["营业数据"])
        write_operating(row, metrics[store.code], prev_row)
    operating_total = find_section_total_row(ws, "营业数据", 28)
    prev_operating_total = find_section_total_row(prev, "营业数据", 19)
    total_data = {scope: totals[scope] for scope in ("total", "mt", "ele", "mini")}
    write_operating(operating_total, total_data, prev_operating_total)

    def inherit_fields(title: str, row: int, prev_row: int | None, labels: list[str]) -> None:
        cur_header = find_section_header_row(ws, title, row - 1, 2, 3)
        prev_header = find_section_header_row(prev, title, row - 1, 2, 3)
        for label in labels:
            cur_col = first_header_col(ws, cur_header, [label], exact=True)
            prev_col = first_header_col(prev, prev_header, [label], exact=True)
            put(row, cur_col, get_prev(prev, prev_row, prev_col) if prev_row and prev_col else None)

    def write_traffic(row: int, data: dict[str, Any], prev_row: int | None) -> None:
        for scope in ("mt", "ele"):
            cols_map = schema["流量数据"].get(scope, {})
            values = data[scope]
            put(row, cols_map.get("exp_people_daily"), values.get("exp_people_daily"), "#,##0")
            put(row, cols_map.get("exp_growth"), growth(values.get("exp_people_daily"), prev_metric("流量数据", scope, "exp_people_daily", prev_row)), "0.0%")
            for key, delta_key in (("entry_rate", "entry_delta"), ("order_rate", "order_delta"), ("repeat_rate", "repeat_delta")):
                put(row, cols_map.get(key), values.get(key), "0.0%")
                previous_value = prev_metric("流量数据", scope, key, prev_row)
                if key == "repeat_rate" and previous_value is None:
                    previous_value = values.get("previous_repeat_rate")
                put(row, cols_map.get(delta_key), diff(values.get(key), previous_value), "0.0%")

    traffic_total = find_section_total_row(ws, "流量数据", 57)
    prev_traffic_total = find_section_total_row(prev, "流量数据", 39)
    for store in stores:
        row = matched_row_by_store(store, *row_maps["流量数据"])
        if not row:
            continue
        prev_row = matched_row_by_store(store, *prev_row_maps["流量数据"])
        inherit_fields("流量数据", row, prev_row, ["起送价", "配送费", "红包", "折扣菜", "收藏有礼", "评价邀券"])
        write_traffic(row, metrics[store.code], prev_row)
    write_traffic(traffic_total, total_data, prev_traffic_total)

    def write_promo(row: int, data: dict[str, Any], prev_row: int | None) -> None:
        for scope in ("mt", "ele"):
            cols_map = schema["推广数据"].get(scope, {})
            values = data[scope]
            put(row, cols_map.get("ad_spend"), values.get("ad_spend"), "#,##0")
            put(row, cols_map.get("spend_growth"), growth(values.get("ad_spend"), prev_metric("推广数据", scope, "ad_spend", prev_row)), "0.0%")
            put(row, cols_map.get("ad_orig"), values.get("ad_orig"), "#,##0")
            put(row, cols_map.get("gmv_growth"), growth(values.get("ad_orig"), prev_metric("推广数据", scope, "ad_orig", prev_row)), "0.0%")
            put(row, cols_map.get("ad_roi"), values.get("ad_roi"), "0.0")
            put(row, cols_map.get("roi_delta"), diff(values.get("ad_roi"), prev_metric("推广数据", scope, "ad_roi", prev_row)), "0.0")
            put(row, cols_map.get("ad_gmv_share"), values.get("ad_gmv_share"), "0.0%")

    promo_total = find_section_total_row(ws, "推广数据", 86)
    prev_promo_total = find_section_total_row(prev, "推广数据", 59)
    for store in stores:
        row = matched_row_by_store(store, *row_maps["推广数据"])
        if not row:
            continue
        prev_row = matched_row_by_store(store, *prev_row_maps["推广数据"])
        inherit_fields("推广数据", row, prev_row, ["美团推广计划", "饿了么推广计划"])
        write_promo(row, metrics[store.code], prev_row)
    write_promo(promo_total, total_data, prev_promo_total)

    for store in stores:
        row = matched_row_by_store(store, *row_maps["门店评分"])
        if not row:
            continue
        for scope in ("mt", "ele"):
            cols_map = schema["门店评分"].get(scope, {})
            values = metrics[store.code][scope]
            put(row, cols_map.get("score"), values.get("score"), "0.0")
            put(row, cols_map.get("good"), values.get("good"), "#,##0")
            put(row, cols_map.get("bad"), values.get("bad"), "#,##0")


def write_main_sheet(wb, prev_wb, stores: list[Store], metrics: dict[str, dict[str, Any]], totals: dict[str, Any]) -> None:
    ws = wb[CURRENT_SHEET]
    if compact_period_schema(ws):
        write_main_sheet_compact(wb, prev_wb, stores, metrics, totals)
        return
    prev = previous_period_sheet(prev_wb)

    operating_row_by_code, operating_row_by_name = section_store_row_maps(ws, "营业数据", 3, 18)
    prev_operating_by_code, prev_operating_by_name = section_store_row_maps(prev, "营业数据", 3, 18)
    operating_total_row = find_section_total_row(ws, "营业数据", 19)
    prev_open_dates: dict[str, date] = {}
    for store in stores:
        prev_row = matched_row_by_store(store, prev_operating_by_code, prev_operating_by_name)
        if not prev_row:
            continue
        prev_open_date = parse_open_date_value(prev.cell(prev_row, 1).value)
        if prev_open_date:
            prev_open_dates[store.code] = prev_open_date

    def prev_value(row: int | None, col: int) -> Any:
        return get_prev(prev, row, col) if row else None

    def write_operating(row: int, data: dict[str, Any], prev_row: int | None) -> None:
        total = data["total"]
        mt = data["mt"]
        ele = data["ele"]
        jd = data.get("jd", {})
        mini = data.get("mini", {})
        values = {
            4: total["sales_daily"],
            5: total["sales"],
            6: growth(total["sales"], prev_value(prev_row, 5)),
            7: total["discount"],
            8: total["discount_rate"],
            9: total["orders_daily"],
            10: total["orders"],
            11: total["at"],
            12: diff(total["at"], prev_value(prev_row, 11)),
            14: mt["sales_daily"],
            15: mt["sales"],
            16: growth(mt["sales"], prev_value(prev_row, 15)),
            17: mt["discount"],
            18: mt["discount_rate"],
            19: mt["orders_daily"],
            20: mt["orders"],
            21: mt["at"],
            22: diff(mt["at"], prev_value(prev_row, 21)),
            24: ele["sales_daily"],
            25: ele["sales"],
            26: growth(ele["sales"], prev_value(prev_row, 25)),
            27: ele["discount"],
            28: ele["discount_rate"],
            29: ele["orders_daily"],
            30: ele["orders"],
            31: ele["at"],
            32: diff(ele["at"], prev_value(prev_row, 31)),
            34: jd.get("sales_daily"),
            35: jd.get("sales"),
            36: growth(jd.get("sales"), prev_value(prev_row, 35)),
            37: jd.get("discount"),
            38: jd.get("discount_rate"),
            39: jd.get("orders_daily"),
            40: jd.get("orders"),
            41: jd.get("at"),
            43: mini.get("sales_daily"),
            44: mini.get("sales"),
            45: growth(mini.get("sales"), prev_value(prev_row, 44)),
            46: mini.get("discount"),
            47: mini.get("discount_rate"),
            48: mini.get("orders_daily"),
            49: mini.get("orders"),
            50: mini.get("at"),
        }
        for col, value in values.items():
            write(ws.cell(row, col), value)

    for store in stores:
        row = matched_row_by_store(store, operating_row_by_code, operating_row_by_name)
        if row:
            open_date = prev_open_dates.get(store.code) or metrics[store.code].get("open_date")
            if open_date:
                write(ws.cell(row, 1), open_date)
                ws.cell(row, 1).number_format = "yyyy/m/d"
            prev_row = matched_row_by_store(store, prev_operating_by_code, prev_operating_by_name)
            write_operating(row, metrics[store.code], prev_row)

    total_data = {"total": totals["total"], "mt": totals["mt"], "ele": totals["ele"], "jd": totals["jd"], "mini": totals["mini"]}
    write_operating(operating_total_row, total_data, find_section_total_row(prev, "营业数据", 19))
    for row in ordered_store_rows(ws, operating_row_by_code, operating_row_by_name, stores) + [operating_total_row]:
        for col in [9, 10, 19, 20, 29, 30, 39, 40, 48, 49]:
            ws.cell(row, col).number_format = "#,##0"
        for col in [11, 12, 21, 22, 31, 32, 41, 50]:
            ws.cell(row, col).number_format = "0.0"

    def write_traffic(row: int, data: dict[str, Any], prev_row: int | None) -> None:
        total, mt, ele = data["total"], data["mt"], data["ele"]
        values = {
            4: total["exp_people_daily"],
            5: total["exp_people"],
            6: growth(total["exp_people"], prev_value(prev_row, 5)),
            7: total["entry_rate"],
            8: diff(total["entry_rate"], prev_value(prev_row, 7)),
            9: total["order_rate"],
            11: diff(total["order_rate"], prev_value(prev_row, 9)),
            12: total["exp_count"],
            14: mt["exp_people_daily"],
            15: mt["exp_people"],
            16: growth(mt["exp_people"], prev_value(prev_row, 15)),
            17: mt["entry_rate"],
            18: diff(mt["entry_rate"], prev_value(prev_row, 17)),
            19: mt["order_rate"],
            21: diff(mt["order_rate"], prev_value(prev_row, 19)),
            22: mt["exp_count"],
            24: ele["exp_people_daily"],
            25: ele["exp_people"],
            26: growth(ele["exp_people"], prev_value(prev_row, 25)),
            27: ele["entry_rate"],
            28: diff(ele["entry_rate"], prev_value(prev_row, 27)),
            29: ele["order_rate"],
            31: diff(ele["order_rate"], prev_value(prev_row, 29)),
            32: ele["exp_count"],
        }
        for col, value in values.items():
            write(ws.cell(row, col), value)

    traffic_row_by_code, traffic_row_by_name = section_store_row_maps(ws, "流量数据", 23, 38)
    prev_traffic_by_code, prev_traffic_by_name = section_store_row_maps(prev, "流量数据", 23, 38)
    traffic_total_row = find_section_total_row(ws, "流量数据", 39)
    for store in stores:
        row = matched_row_by_store(store, traffic_row_by_code, traffic_row_by_name)
        if row:
            prev_row = matched_row_by_store(store, prev_traffic_by_code, prev_traffic_by_name)
            write_traffic(row, metrics[store.code], prev_row)
    write_traffic(traffic_total_row, total_data, find_section_total_row(prev, "流量数据", 39))
    for row in ordered_store_rows(ws, traffic_row_by_code, traffic_row_by_name, stores) + [traffic_total_row]:
        for col in [4, 5, 12, 14, 15, 22, 24, 25, 32]:
            ws.cell(row, col).number_format = "#,##0"

    def write_promo(row: int, data: dict[str, Any]) -> None:
        total, mt, ele = data["total"], data["mt"], data["ele"]
        values = {
            4: total["paid_exp"],
            6: total["ad_share"],
            7: total["ad_spend"],
            8: total["ad_visits"],
            9: total["ad_roi"],
            10: total["ad_orig"],
            11: total["ad_gmv_share"],
            14: mt["paid_exp"],
            16: mt["ad_share"],
            17: mt["ad_spend"],
            18: mt["ad_visits"],
            19: mt["ad_roi"],
            20: mt["ad_orig"],
            21: mt["ad_gmv_share"],
            24: ele["paid_exp"],
            26: ele["ad_share"],
            27: ele["ad_spend"],
            28: ele["ad_visits"],
            29: ele["ad_roi"],
            30: ele["ad_orig"],
            31: ele["ad_gmv_share"],
        }
        for col, value in values.items():
            write(ws.cell(row, col), value)

    promo_row_by_code, promo_row_by_name = section_store_row_maps(ws, "推广数据", 43, 58)
    promo_total_row = find_section_total_row(ws, "推广数据", 59)
    for store in stores:
        row = matched_row_by_store(store, promo_row_by_code, promo_row_by_name)
        if row:
            write_promo(row, metrics[store.code])
    write_promo(promo_total_row, total_data)
    for row in ordered_store_rows(ws, promo_row_by_code, promo_row_by_name, stores) + [promo_total_row]:
        for col in [6, 11, 16, 21, 26, 31]:
            ws.cell(row, col).number_format = "0.0%"
        for col in [4, 8, 10, 14, 18, 20, 24, 28, 30]:
            ws.cell(row, col).number_format = "#,##0"

    score_row_by_code, score_row_by_name = section_store_row_maps(ws, "门店评分", 63, 78)
    for store in stores:
        row = matched_row_by_store(store, score_row_by_code, score_row_by_name)
        if not row:
            continue
        data = metrics[store.code]
        values = {
            4: data["total"]["score"],
            6: data["total"]["good"],
            7: data["total"]["bad"],
            14: data["mt"]["score"],
            16: data["mt"]["good"],
            17: data["mt"]["bad"],
            24: data["ele"]["score"],
            26: data["ele"]["good"],
            27: data["ele"]["bad"],
        }
        for col, value in values.items():
            write(ws.cell(row, col), value)


ANALYSIS_SECTION_FALLBACKS = {
    "营业数据": (3, 18, 19),
    "流量数据": (23, 38, 39),
    "推广数据": (43, 58, 59),
    "门店评分": (63, 78, 79),
}


def norm_header(value: Any) -> str:
    text = cell_text(value)
    text = re.sub(r"[\u200b-\u200f\ufeff]", "", text)
    text = text.replace("_", "")
    text = re.sub(r"\s+", "", text)
    return text.lower()


def header_cols(
    sheet,
    header_row: int,
    candidates: list[str],
    start_col: int = 1,
    end_col: int | None = None,
    exact: bool = True,
) -> list[int]:
    end = min(end_col or sheet.max_column or 1, sheet.max_column or 1)
    normalized = [norm_header(candidate) for candidate in candidates]
    matches: list[int] = []
    for col in range(max(1, start_col), end + 1):
        text = norm_header(sheet.cell(header_row, col).value)
        if not text:
            continue
        for candidate in normalized:
            if (exact and text == candidate) or ((not exact) and candidate in text):
                matches.append(col)
                break
    return matches


def first_header_col(
    sheet,
    header_row: int,
    candidates: list[str],
    start_col: int = 1,
    end_col: int | None = None,
    exact: bool = True,
) -> int | None:
    cols = header_cols(sheet, header_row, candidates, start_col, end_col, exact)
    return cols[0] if cols else None


def nth_header_col(sheet, header_row: int, candidates: list[str], nth: int, exact: bool = False) -> int | None:
    cols = header_cols(sheet, header_row, candidates, 1, None, exact)
    return cols[nth - 1] if len(cols) >= nth else None


def scoped_header_col(
    sheet,
    header_row: int,
    scope_ranges: dict[str, tuple[int, int]],
    scope: str,
    candidates: list[str],
    exact: bool = True,
) -> int | None:
    start_col, end_col = scope_ranges.get(scope, (1, sheet.max_column or 1))
    return first_header_col(sheet, header_row, candidates, start_col, end_col, exact)


def section_header(sheet, title: str) -> int:
    start, _end, _total = ANALYSIS_SECTION_FALLBACKS[title]
    return find_section_header_row(sheet, title, start)


def section_total(sheet, title: str) -> int:
    _start, _end, total = ANALYSIS_SECTION_FALLBACKS[title]
    return find_section_total_row(sheet, title, total)


def section_rows_for_analysis(sheet, title: str) -> tuple[dict[str, int], dict[str, int]]:
    start, end, _total = ANALYSIS_SECTION_FALLBACKS[title]
    return section_store_row_maps(sheet, title, start, end)


def section_last_store_row(sheet, title: str) -> int:
    by_code, by_name = section_rows_for_analysis(sheet, title)
    rows = set(by_code.values()) | set(by_name.values())
    return max(rows) if rows else section_total(sheet, title)


def analysis_row_maps(sheet) -> dict[str, tuple[dict[str, int], dict[str, int]]]:
    return {title: section_rows_for_analysis(sheet, title) for title in ("营业数据", "流量数据", "推广数据", "门店评分")}


def find_label_row(sheet, label: str, col: int | None = 1, start: int = 1, end: int | None = None) -> int | None:
    last = min(end or sheet.max_row or 1, sheet.max_row or 1)
    for row in range(start, last + 1):
        if col is not None and cell_text(sheet.cell(row, col).value) == label:
            return row
        if col is None:
            for cur_col in range(1, min(sheet.max_column or 1, 20) + 1):
                if cell_text(sheet.cell(row, cur_col).value) == label:
                    return row
    return None


def find_label_cell(sheet, label: str, start: int = 1, end: int | None = None) -> tuple[int, int] | None:
    last = min(end or sheet.max_row or 1, sheet.max_row or 1)
    for row in range(start, last + 1):
        for col in range(1, min(sheet.max_column or 1, 20) + 1):
            if cell_text(sheet.cell(row, col).value) == label:
                return row, col
    return None


def analysis_scope_ranges(anchor_cols: dict[str, int | None], max_col: int) -> dict[str, tuple[int, int]]:
    mt = anchor_cols.get("mt")
    ele = anchor_cols.get("ele")
    return {
        "total": (1, (mt or max_col + 1) - 1),
        "mt": (mt or 1, (ele or max_col + 1) - 1),
        "ele": (ele or 1, max_col),
    }


def resolve_analysis_schema(sheet) -> dict[str, dict[str, dict[str, int | None]]]:
    compact = compact_period_schema(sheet)
    if compact:
        schema: dict[str, dict[str, dict[str, int | None]]] = {
            "营业数据": {},
            "流量数据": {},
            "推广数据": {},
            "门店评分": {},
        }
        for scope in ("total", "mt", "ele"):
            op = compact["营业数据"].get(scope, {})
            schema["营业数据"][scope] = {
                "sales": op.get("sales"),
                "sales_daily": op.get("sales_daily"),
                "discount_rate": op.get("discount_rate"),
                "orders": None,
                "orders_daily": op.get("orders_daily"),
                "at": op.get("at"),
            }
            traffic = compact["流量数据"].get(scope, {})
            schema["流量数据"][scope] = {
                "exp_people_daily": traffic.get("exp_people_daily"),
                "exp_people": None,
                "entry_rate": traffic.get("entry_rate"),
                "order_rate": traffic.get("order_rate"),
                "exp_count": None,
            }
            promo = compact["推广数据"].get(scope, {})
            schema["推广数据"][scope] = {
                "paid_exp": None,
                "ad_spend": promo.get("ad_spend"),
                "ad_visits": None,
                "ad_roi": promo.get("ad_roi"),
                "ad_orig": promo.get("ad_orig"),
            }
        schema["门店评分"]["total"] = {"bad": None}
        return schema

    op_header = section_header(sheet, "营业数据")
    traffic_header = section_header(sheet, "流量数据")
    promo_header = section_header(sheet, "推广数据")
    score_header = section_header(sheet, "门店评分")
    max_col = sheet.max_column or 1

    op_anchors = {
        "total": first_header_col(sheet, op_header, ["总sales"], exact=True),
        "mt": first_header_col(sheet, op_header, ["美团Sales"], exact=True),
        "ele": first_header_col(sheet, op_header, ["饿了么Sales"], exact=True),
    }
    op_ranges = analysis_scope_ranges(op_anchors, max_col)

    traffic_anchors = {
        "total": first_header_col(sheet, traffic_header, ["总曝光人数"], exact=True),
        "mt": first_header_col(sheet, traffic_header, ["美团曝光人数"], exact=True),
        "ele": first_header_col(sheet, traffic_header, ["饿了么曝光人数"], exact=True),
    }
    traffic_ranges = analysis_scope_ranges(traffic_anchors, max_col)

    schema: dict[str, dict[str, dict[str, int | None]]] = {
        "营业数据": {},
        "流量数据": {},
        "推广数据": {},
        "门店评分": {},
    }
    for scope in ("total", "mt", "ele"):
        schema["营业数据"][scope] = {
            "sales": op_anchors[scope],
            "discount_rate": scoped_header_col(sheet, op_header, op_ranges, scope, ["商户折扣率"], exact=True),
            "orders": scoped_header_col(sheet, op_header, op_ranges, scope, ["ADT"], exact=True),
            "at": scoped_header_col(sheet, op_header, op_ranges, scope, ["AT"], exact=True),
        }
        schema["流量数据"][scope] = {
            "exp_people_daily": scoped_header_col(sheet, traffic_header, traffic_ranges, scope, ["曝光人数日均", "曝光人数_日均", "曝光人数 日均"], exact=False),
            "exp_people": traffic_anchors[scope],
            "entry_rate": scoped_header_col(sheet, traffic_header, traffic_ranges, scope, ["进店转化率"], exact=True),
            "order_rate": scoped_header_col(sheet, traffic_header, traffic_ranges, scope, ["下单转化率"], exact=True),
            "exp_count": scoped_header_col(
                sheet,
                traffic_header,
                traffic_ranges,
                scope,
                {
                    "total": ["总曝光次数"],
                    "mt": ["美团曝光次数"],
                    "ele": ["饿了么曝光次数"],
                }[scope],
                exact=True,
            ),
        }

    promo_occurrence = {"total": 1, "mt": 2, "ele": 3}
    for scope, occurrence in promo_occurrence.items():
        schema["推广数据"][scope] = {
            "paid_exp": nth_header_col(sheet, promo_header, ["曝光次数"], occurrence, exact=False),
            "ad_spend": nth_header_col(sheet, promo_header, ["消耗金额"], occurrence, exact=False),
            "ad_visits": nth_header_col(sheet, promo_header, ["进店数"], occurrence, exact=False),
            "ad_roi": nth_header_col(sheet, promo_header, PROMO_ROI_ALIASES, occurrence, exact=False),
            "ad_orig": nth_header_col(sheet, promo_header, PROMO_DEAL_AMOUNT_ALIASES, occurrence, exact=False),
        }

    schema["门店评分"]["total"] = {
        "bad": scoped_header_col(sheet, score_header, {"total": (1, max_col)}, "total", ["中差评"], exact=True),
    }
    return schema


def analysis_cell_num(sheet, row: int | None, col: int | None) -> float:
    if not row or not col:
        return 0.0
    return scalar_num(clean_error_value(sheet.cell(row, col).value))


def read_analysis_record(
    sheet,
    schema: dict[str, dict[str, dict[str, int | None]]],
    rows: dict[str, int | None],
    scope: str,
) -> dict[str, float]:
    op = rows.get("营业数据")
    traffic = rows.get("流量数据")
    promo = rows.get("推广数据")
    score = rows.get("门店评分")
    op_cols = schema["营业数据"].get(scope, {})
    traffic_cols = schema["流量数据"].get(scope, {})
    promo_cols = schema["推广数据"].get(scope, {})
    score_cols = schema["门店评分"].get("total", {})
    period_days = PERIOD_DAYS if sheet.title == CURRENT_SHEET else int((PREV_END - PREV_START).days) + 1
    sales = analysis_cell_num(sheet, op, op_cols.get("sales"))
    if not op_cols.get("sales") and op_cols.get("sales_daily"):
        sales = analysis_cell_num(sheet, op, op_cols.get("sales_daily")) * period_days
    orders = analysis_cell_num(sheet, op, op_cols.get("orders"))
    if not op_cols.get("orders") and op_cols.get("orders_daily"):
        orders = analysis_cell_num(sheet, op, op_cols.get("orders_daily")) * period_days
    exp_people_daily = analysis_cell_num(sheet, traffic, traffic_cols.get("exp_people_daily"))
    exp_people = analysis_cell_num(sheet, traffic, traffic_cols.get("exp_people"))
    if not traffic_cols.get("exp_people") and traffic_cols.get("exp_people_daily"):
        exp_people = exp_people_daily * period_days
    return {
        "sales": sales,
        "discount_rate": analysis_cell_num(sheet, op, op_cols.get("discount_rate")),
        "orders": orders,
        "at": analysis_cell_num(sheet, op, op_cols.get("at")),
        "exp_people_daily": exp_people_daily,
        "exp_people": exp_people,
        "entry_rate": analysis_cell_num(sheet, traffic, traffic_cols.get("entry_rate")),
        "order_rate": analysis_cell_num(sheet, traffic, traffic_cols.get("order_rate")),
        "exp_count": analysis_cell_num(sheet, traffic, traffic_cols["exp_count"]) if traffic_cols.get("exp_count") else None,
        "paid_exp": analysis_cell_num(sheet, promo, promo_cols["paid_exp"]) if promo_cols.get("paid_exp") else None,
        "ad_spend": analysis_cell_num(sheet, promo, promo_cols.get("ad_spend")),
        "ad_visits": analysis_cell_num(sheet, promo, promo_cols.get("ad_visits")),
        "ad_roi": analysis_cell_num(sheet, promo, promo_cols.get("ad_roi")),
        "ad_orig": analysis_cell_num(sheet, promo, promo_cols.get("ad_orig")),
        "bad": analysis_cell_num(sheet, score, score_cols.get("bad")),
    }


def record_delta(cur: dict[str, float], prev: dict[str, float], key: str) -> float:
    return scalar_num(cur.get(key, 0.0)) - scalar_num(prev.get(key, 0.0))


def record_growth(cur: dict[str, float], prev: dict[str, float], key: str) -> float | None:
    return growth(cur.get(key, 0.0), prev.get(key, 0.0))


def trend_word(value: float, positive: str = "增长", negative: str = "下滑", zero: str = "持平") -> str:
    if value > 1e-9:
        return positive
    if value < -1e-9:
        return negative
    return zero


def fmt_int_abs(value: float) -> str:
    return f"{int(round(abs(value))):,}"


def fmt_signed_int(value: float, unit: str = "") -> str:
    number = int(round(value))
    if number > 0:
        return f"+{number:,}{unit}"
    if number < 0:
        return f"-{abs(number):,}{unit}"
    return f"0{unit}"


def fmt_signed_int_with_hold(value: float, unit: str = "") -> str:
    if int(round(value)) == 0:
        return f"持平0{unit}"
    return fmt_signed_int(value, unit)


def fmt_signed_float(value: float, unit: str = "") -> str:
    if value > 1e-9:
        return f"+{value:.1f}{unit}"
    if value < -1e-9:
        return f"-{abs(value):.1f}{unit}"
    return f"0.0{unit}"


def fmt_signed_float_with_hold(value: float, unit: str = "") -> str:
    if abs(round(value, 1)) <= 0:
        return f"持平0.0{unit}"
    return fmt_signed_float(value, unit)


def fmt_at_change(delta: float, label: str = "AT") -> str:
    if abs(round(delta, 1)) <= 0:
        return f"{label}持平"
    return f"{label}{fmt_signed_float(delta, '元')}"


def fmt_pct_abs(value: float | None) -> str:
    if value is None:
        return "0.0%"
    return f"{abs(value) * 100:.1f}%"


def fmt_trend_pct(label: str, value: float | None, delta: float) -> str:
    if value is not None and abs(round(value * 100, 1)) <= 0:
        return f"{label}持平"
    word = trend_word(delta)
    if word == "持平":
        return f"{label}持平"
    return f"{label}{word}{fmt_pct_abs(value)}"


def fmt_signed_pct(value: float | None) -> str:
    if value is None or abs(round(value * 100, 1)) <= 0:
        return "持平"
    sign = "+" if value > 0 else "-"
    return f"{sign}{abs(value) * 100:.1f}%"


def fmt_level_pct(value: float) -> str:
    return f"{value * 100:.1f}%"


def fmt_sales_change(label: str, cur: float, prev: float) -> str:
    delta = cur - prev
    gr = growth(cur, prev)
    if int(round(delta)) == 0 and (gr is None or abs(round(gr * 100, 1)) <= 0):
        return f"{label}持平（0元）"
    word = trend_word(delta)
    if gr is None:
        return f"{label}{word}0.0%（{fmt_signed_int(delta, '元')}）"
    return f"{label}{word}{fmt_pct_abs(gr)}（{fmt_signed_int(delta, '元')}）"


def fmt_sales_or_orders(label: str, cur: float, prev: float, unit: str) -> str:
    if unit == "元":
        return fmt_sales_change(label, cur, prev)
    delta = cur - prev
    if int(round(delta)) == 0:
        return f"{label}持平0{unit}"
    return f"{label}{fmt_signed_int(delta, unit)}"


def fmt_at_delta(cur: float, prev: float, label: str = "AT") -> str:
    delta = cur - prev
    return fmt_at_change(delta, label)


def fmt_order_delta(cur: float, prev: float) -> str:
    delta = cur - prev
    if int(round(delta)) == 0:
        return "订单持平0单"
    return f"订单{fmt_signed_int(delta, '单')}"


def fmt_platform_sales(label: str, cur: float, prev: float) -> str:
    delta = cur - prev
    gr = growth(cur, prev)
    if int(round(delta)) == 0 and (gr is None or abs(round(gr * 100, 1)) <= 0):
        return f"{label}sales持平"
    if gr is None:
        return f"{label}sales{trend_word(delta)}0.0%"
    return f"{label}sales{trend_word(delta)}{fmt_pct_abs(gr)}"


def fmt_rate_delta(label: str, cur: float, prev: float) -> str:
    delta = cur - prev
    if abs(round(delta * 100, 1)) <= 0:
        return f"{label}持平"
    return f"{label}{trend_word(delta)}{abs(delta) * 100:.1f}%"


def same_direction(metric_delta: float, sales_delta: float) -> bool:
    if sales_delta > 1e-9:
        return metric_delta > 1e-9
    if sales_delta < -1e-9:
        return metric_delta < -1e-9
    return abs(metric_delta) <= 1e-9


def include_platform_factor(metric_delta: float, sales_delta: float) -> bool:
    if abs(sales_delta) <= 1e-9:
        return abs(metric_delta) <= 1e-9
    return same_direction(metric_delta, sales_delta) and abs(metric_delta) > 1e-9


def trend_bucket(value: float, zero_threshold: float) -> int:
    if value > zero_threshold:
        return 1
    if value < -zero_threshold:
        return -1
    return 0


def include_platform_factor_display(metric_delta: float, sales_delta: float, zero_threshold: float) -> bool:
    return trend_bucket(metric_delta, zero_threshold) == trend_bucket(sales_delta, 1e-9)


def exposure_phrase(cur: dict[str, float], prev: dict[str, float]) -> str:
    exp_growth = record_growth(cur, prev, "exp_people")
    exp_delta = record_delta(cur, prev, "exp_people")
    display_delta = exp_delta
    if exp_growth is not None and abs(round(exp_growth * 100, 1)) <= 0:
        display_delta = 0.0
    phrase = fmt_trend_pct("曝光量", exp_growth, display_delta)
    if display_delta >= -1e-9:
        return phrase

    if any(record.get(key) is None for record in (cur, prev) for key in ("exp_count", "paid_exp")):
        return phrase

    total_growth = record_growth(cur, prev, "exp_count")
    cur_natural = max(cur.get("exp_count", 0.0) - cur.get("paid_exp", 0.0), 0.0)
    prev_natural = max(prev.get("exp_count", 0.0) - prev.get("paid_exp", 0.0), 0.0)
    natural_growth = growth(cur_natural, prev_natural)
    paid_growth = record_growth(cur, prev, "paid_exp")
    pieces = [
        fmt_trend_pct("总曝光次数", total_growth, record_delta(cur, prev, "exp_count")),
        fmt_trend_pct("自然曝光次数", natural_growth, cur_natural - prev_natural),
        fmt_trend_pct("付费曝光次数", paid_growth, record_delta(cur, prev, "paid_exp")),
    ]
    total_drop = prev.get("exp_count", 0.0) - cur.get("exp_count", 0.0)
    paid_drop = prev.get("paid_exp", 0.0) - cur.get("paid_exp", 0.0)
    natural_drop = prev_natural - cur_natural
    if total_drop > 0 and paid_drop > 0 and natural_drop > 0:
        share = safe_div(paid_drop, total_drop)
        if share is not None:
            pieces.append(f"付费曝光占总曝光次数下滑的{fmt_pct_abs(share)}")
    return phrase + "（" + "，".join(pieces) + "）"


def build_business_scope_sentence(label: str, cur: dict[str, float], prev: dict[str, float], include_daily_sales: bool) -> str | None:
    sales_delta = record_delta(cur, prev, "sales")
    if abs(cur.get("sales", 0.0)) <= 1e-9 and abs(prev.get("sales", 0.0)) <= 1e-9:
        return None

    sales_label = f"{CURRENT_SHEET}总sales" if label == "整体" else "总sales"
    pieces = [fmt_sales_or_orders(sales_label, cur.get("sales", 0.0), prev.get("sales", 0.0), "元")]
    if include_daily_sales:
        cur_daily = safe_div(cur.get("sales", 0.0), PERIOD_DAYS) or 0.0
        prev_days = int((PREV_END - PREV_START).days) + 1
        prev_daily = safe_div(prev.get("sales", 0.0), prev_days) or 0.0
        pieces.append(fmt_sales_or_orders("日均sales", cur_daily, prev_daily, "元"))

    pieces.append(fmt_order_delta(cur.get("orders", 0.0), prev.get("orders", 0.0)))
    pieces.append(fmt_at_delta(cur.get("at", 0.0), prev.get("at", 0.0), "总AT" if label == "整体" else "AT"))

    return f"{label}： " + "，".join(pieces)


def build_platform_scope_sentence(label: str, cur: dict[str, float], prev: dict[str, float]) -> str | None:
    sales_delta = record_delta(cur, prev, "sales")
    if abs(cur.get("sales", 0.0)) <= 1e-9 and abs(prev.get("sales", 0.0)) <= 1e-9:
        return None

    reasons: list[str] = []
    exp_delta = record_delta(cur, prev, "exp_people")
    exp_growth = record_growth(cur, prev, "exp_people")
    if (
        (exp_growth is not None and include_platform_factor_display(exp_growth, sales_delta, 0.0005))
        or (exp_growth is None and include_platform_factor(exp_delta, sales_delta))
    ):
        reasons.append(exposure_phrase(cur, prev))

    entry_delta = record_delta(cur, prev, "entry_rate")
    if include_platform_factor_display(entry_delta, sales_delta, 0.0005):
        reasons.append(fmt_rate_delta("P1", cur.get("entry_rate", 0.0), prev.get("entry_rate", 0.0)))

    order_rate_delta = record_delta(cur, prev, "order_rate")
    if include_platform_factor_display(order_rate_delta, sales_delta, 0.0005):
        reasons.append(fmt_rate_delta("P2", cur.get("order_rate", 0.0), prev.get("order_rate", 0.0)))

    at_delta = record_delta(cur, prev, "at")
    if include_platform_factor_display(at_delta, sales_delta, 0.05):
        reasons.append(fmt_at_delta(cur.get("at", 0.0), prev.get("at", 0.0)))

    sentence = fmt_platform_sales(label, cur.get("sales", 0.0), prev.get("sales", 0.0))
    if reasons:
        sentence += "，主要是因为" + "，".join(reasons)
    return sentence


def business_entity_text(
    label: str,
    cur_records: dict[str, dict[str, float]],
    prev_records: dict[str, dict[str, float]],
    include_daily_sales: bool,
) -> str | None:
    total_cur = cur_records["total"]
    total_prev = prev_records["total"]
    total_sales_delta = record_delta(total_cur, total_prev, "sales")
    main = build_business_scope_sentence(label, total_cur, total_prev, include_daily_sales)
    if not main:
        return None

    platform_sentences: list[str] = []
    for scope, name in [("mt", "美团"), ("ele", "饿了么")]:
        platform_label = f"{name}整体" if label == "整体" else name
        sentence = build_platform_scope_sentence(platform_label, cur_records[scope], prev_records[scope])
        if sentence:
            platform_sentences.append(sentence)
    if platform_sentences:
        return main + "。" + "；".join(platform_sentences) + "。"
    return main + "。"


def analysis_rows_for_store(
    sheet,
    code: Any,
    name: Any,
    row_maps: dict[str, tuple[dict[str, int], dict[str, int]]] | None = None,
) -> dict[str, int | None]:
    rows: dict[str, int | None] = {}
    maps_by_title = row_maps or analysis_row_maps(sheet)
    for title in ("营业数据", "流量数据", "推广数据", "门店评分"):
        rows[title] = matched_row_by_code_name(code, name, *maps_by_title[title])
    return rows


def analysis_total_rows(sheet) -> dict[str, int | None]:
    return {title: section_total(sheet, title) for title in ("营业数据", "流量数据", "推广数据", "门店评分")}


def read_records_for_rows(sheet, schema: dict[str, dict[str, dict[str, int | None]]], rows: dict[str, int | None]) -> dict[str, dict[str, float]]:
    records = {scope: read_analysis_record(sheet, schema, rows, scope) for scope in ("total", "mt", "ele")}
    if compact_period_schema(sheet):
        mt = records["mt"]
        ele = records["ele"]
        total = records["total"]
        total["exp_people_daily"] = mt["exp_people_daily"] + ele["exp_people_daily"]
        total["exp_people"] = mt["exp_people"] + ele["exp_people"]
        mt_entries = mt["exp_people_daily"] * mt["entry_rate"]
        ele_entries = ele["exp_people_daily"] * ele["entry_rate"]
        total_entries = mt_entries + ele_entries
        total["entry_rate"] = safe_div(total_entries, total["exp_people_daily"]) or 0.0
        total["order_rate"] = safe_div(mt_entries * mt["order_rate"] + ele_entries * ele["order_rate"], total_entries) or 0.0
        total["ad_spend"] = mt["ad_spend"] + ele["ad_spend"]
        total["ad_orig"] = mt["ad_orig"] + ele["ad_orig"]
        total["ad_roi"] = safe_div(total["ad_orig"], total["ad_spend"]) or 0.0
    return records


def promotion_exposure_by_store(wb) -> dict[str, dict[str, dict[str, dict[str, float]]]]:
    """Read the independent exposure counts from both periods of the promotion sheet."""
    result: dict[str, dict[str, dict[str, dict[str, float]]]] = {
        period: {scope: {} for scope in ("mt", "ele")} for period in ("current", "previous")
    }
    if PROMO_COMPARISON_SHEET not in wb:
        return result
    sheet = wb[PROMO_COMPARISON_SHEET]
    for scope, title in (("mt", "美团"), ("ele", "饿了么")):
        title_row = find_text_row(sheet, [title], max_col=1)
        if title_row is None:
            continue
        header_row = next(
            (row for row in range(title_row + 1, min(title_row + 6, sheet.max_row) + 1)
             if cell_text(sheet.cell(row, 2).value) == "推广消耗"),
            None,
        )
        if header_row is None:
            continue
        cols = {
            period: {
                key: nth_header_col(sheet, header_row, [label], occurrence, exact=True)
                for key, label in (("exp_count", "总曝光次数"), ("paid_exp", "推广曝光次数"))
            }
            for period, occurrence in (("current", 1), ("previous", 2))
        }
        if any(not col for period_cols in cols.values() for col in period_cols.values()):
            continue
        for row in range(header_row + 1, sheet.max_row + 1):
            name = cell_text(sheet.cell(row, 1).value)
            if name == "总计" or "饿了么:" in name or "美团:" in name:
                break
            key = norm_store_name(name)
            if not key:
                continue
            for period, period_cols in cols.items():
                result[period][scope][key] = {
                    field: analysis_cell_num(sheet, row, col) for field, col in period_cols.items()
                }
    return result


def apply_promotion_exposure(
    records: dict[str, dict[str, float]],
    exposure: dict[str, dict[str, dict[str, float]]],
    store_name: str | None = None,
) -> None:
    key = norm_store_name(store_name) if store_name else None
    for scope in ("mt", "ele"):
        values = exposure[scope].get(key) if key else None
        if key is None:
            values = {
                field: sum(row[field] for row in exposure[scope].values())
                for field in ("exp_count", "paid_exp")
            } if exposure[scope] else None
        if values is not None:
            records[scope].update(values)
    if all(records[scope].get(field) is not None for scope in ("mt", "ele") for field in ("exp_count", "paid_exp")):
        for field in ("exp_count", "paid_exp"):
            records["total"][field] = records["mt"][field] + records["ele"][field]


def build_business_analysis_text(wb) -> str:
    cur_ws = wb[CURRENT_SHEET]
    prev_ws = wb["上期"]
    cur_schema = resolve_analysis_schema(cur_ws)
    prev_schema = resolve_analysis_schema(prev_ws)
    cur_row_maps = analysis_row_maps(cur_ws)
    prev_row_maps = analysis_row_maps(prev_ws)
    include_daily_sales = PERIOD_DAYS != int((PREV_END - PREV_START).days) + 1
    exposure = promotion_exposure_by_store(wb)

    paragraphs: list[str] = []
    cur_total = read_records_for_rows(cur_ws, cur_schema, analysis_total_rows(cur_ws))
    prev_total = read_records_for_rows(prev_ws, prev_schema, analysis_total_rows(prev_ws))
    apply_promotion_exposure(cur_total, exposure["current"])
    apply_promotion_exposure(prev_total, exposure["previous"])
    total_text = business_entity_text(
        "整体",
        cur_total,
        prev_total,
        include_daily_sales,
    )
    if total_text:
        paragraphs.append(total_text)

    prev_op_maps = prev_row_maps["营业数据"]
    header_row = section_header(cur_ws, "营业数据")
    total_row = section_total(cur_ws, "营业数据")
    for row in range(header_row + 1, total_row):
        code = cur_ws.cell(row, 2).value
        name = cur_ws.cell(row, 3).value
        if not code and not name:
            continue
        prev_row = matched_row_by_code_name(code, name, *prev_op_maps)
        cur_rows = analysis_rows_for_store(cur_ws, code, name, cur_row_maps)
        prev_rows = analysis_rows_for_store(prev_ws, code, name, prev_row_maps)
        if not prev_row or not cur_rows.get("营业数据"):
            continue
        cur_records = read_records_for_rows(cur_ws, cur_schema, cur_rows)
        prev_records = read_records_for_rows(prev_ws, prev_schema, prev_rows)
        store_label = cell_text(name) or cell_text(code)
        apply_promotion_exposure(cur_records, exposure["current"], store_label)
        apply_promotion_exposure(prev_records, exposure["previous"], store_label)
        text = business_entity_text(store_label, cur_records, prev_records, include_daily_sales)
        if text:
            paragraphs.append(text)

    return "\n\n".join(paragraphs)


def estimate_text_rows(text: str, chars_per_row: int = 58) -> int:
    rows = 0
    for line in text.splitlines() or [""]:
        rows += max(1, math.ceil(len(line) / chars_per_row))
    return max(20, rows + 3)


def write_merged_text_area(ws, text: str, start_row: int, start_col: int, end_col: int, min_rows: int = 20) -> None:
    needed_rows = max(min_rows, estimate_text_rows(text))
    end_row = start_row + needed_rows - 1

    def unmerge_overlapping() -> None:
        for merged in list(ws.merged_cells.ranges):
            if not (
                merged.max_row < start_row
                or merged.min_row > end_row
                or merged.max_col < start_col
                or merged.min_col > end_col
            ):
                try:
                    ws.unmerge_cells(str(merged))
                except KeyError:
                    # Row insertion/deletion can leave stale MergedCell objects
                    # behind in large template text areas. Remove the range and
                    # rebuild those cells as normal cells before writing.
                    try:
                        ws.merged_cells.ranges.remove(merged)
                    except KeyError:
                        pass
                    for row_idx in range(merged.min_row, merged.max_row + 1):
                        for col_idx in range(merged.min_col, merged.max_col + 1):
                            if row_idx == merged.min_row and col_idx == merged.min_col:
                                continue
                            existing = ws._cells.get((row_idx, col_idx))
                            if existing is not None and type(existing).__name__ == "MergedCell":
                                del ws._cells[(row_idx, col_idx)]

    unmerge_overlapping()
    for row in range(start_row, end_row + 1):
        ws.row_dimensions[row].height = 24
        for col in range(start_col, end_col + 1):
            existing = ws._cells.get((row, col))
            if existing is not None and type(existing).__name__ == "MergedCell":
                del ws._cells[(row, col)]
            cell = ws.cell(row, col)
            cell.value = None
    unmerge_overlapping()
    ws.merge_cells(start_row=start_row, start_column=start_col, end_row=end_row, end_column=end_col)
    cell = ws.cell(start_row, start_col)
    cell.value = text
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")


def write_business_analysis(wb) -> None:
    ws = wb[CURRENT_SHEET]
    text = build_business_analysis_text(wb)
    if not text:
        text = "整体：本期与上期核心经营数据暂无可比变化。"
    score_end = section_last_store_row(ws, "门店评分")
    start_row = max(score_end + 2, 81)
    is_compact = compact_period_schema(ws) is not None
    end_col = 10 if is_compact else 12
    min_rows = 20
    merged_candidates = [
        merged
        for merged in list(ws.merged_cells.ranges)
        if merged.min_col <= 4 <= merged.max_col
        and merged.max_col >= end_col
        and merged.min_row > score_end
    ]
    if merged_candidates:
        merged = min(merged_candidates, key=lambda item: (item.min_row, -item.max_row))
        start_row = merged.min_row
        end_col = merged.max_col
        min_rows = max(min_rows, merged.max_row - merged.min_row + 1)
    write_merged_text_area(ws, text, start_row, 4, end_col, min_rows=min_rows)


def email_change_word(value: float) -> str:
    if value > 1e-9:
        return "上涨"
    if value < -1e-9:
        return "下滑"
    return "持平"


def email_pct_phrase(value: float | None) -> str:
    if value is None or abs(round(value * 100, 1)) <= 0:
        return "持平"
    return f"{email_change_word(value)}{fmt_pct_abs(value)}"


def current_score_bad_total(sheet) -> float:
    score_header = section_header(sheet, "门店评分")
    bad_cols = header_cols(sheet, score_header, ["中差评"], exact=True)
    if not bad_cols:
        return 0.0
    by_code, by_name = section_rows_for_analysis(sheet, "门店评分")
    rows = sorted(set(by_code.values()) | set(by_name.values()))
    return sum(analysis_cell_num(sheet, row, col) for row in rows for col in bad_cols)


def build_performance_email_text(wb) -> str:
    cur_ws = wb[CURRENT_SHEET]
    prev_ws = wb["上期"]
    cur_schema = resolve_analysis_schema(cur_ws)
    prev_schema = resolve_analysis_schema(prev_ws)
    cur_records = read_records_for_rows(cur_ws, cur_schema, analysis_total_rows(cur_ws))
    prev_records = read_records_for_rows(prev_ws, prev_schema, analysis_total_rows(prev_ws))

    cur_total = cur_records["total"]
    prev_total = prev_records["total"]
    cur_mt = cur_records["mt"]
    prev_mt = prev_records["mt"]
    cur_ele = cur_records["ele"]
    prev_ele = prev_records["ele"]

    sales_growth = record_growth(cur_total, prev_total, "sales")
    orders_delta = record_delta(cur_total, prev_total, "orders")
    at_delta = record_delta(cur_total, prev_total, "at")
    mt_sales_growth = record_growth(cur_mt, prev_mt, "sales")
    mt_sales_delta = record_delta(cur_mt, prev_mt, "sales")
    ele_sales_growth = record_growth(cur_ele, prev_ele, "sales")
    ele_sales_delta = record_delta(cur_ele, prev_ele, "sales")
    discount_delta = record_delta(cur_total, prev_total, "discount_rate")
    exp_daily_growth = record_growth(cur_total, prev_total, "exp_people_daily")
    entry_delta = record_delta(cur_total, prev_total, "entry_rate")
    order_rate_delta = record_delta(cur_total, prev_total, "order_rate")
    bad_total = current_score_bad_total(cur_ws)

    return "\n".join(
        [
            f"1、上周业绩：sales达成{fmt_int_abs(cur_total.get('sales', 0.0))}元，环比上周{email_pct_phrase(sales_growth)}；有效单{fmt_signed_int_with_hold(orders_delta, '单')}，{fmt_at_change(at_delta, 'AT')}",
            f"渠道表现：美团sales环比{email_pct_phrase(mt_sales_growth)}（{fmt_signed_int_with_hold(mt_sales_delta, '元')}），饿了么sales环比{email_pct_phrase(ele_sales_growth)}（{fmt_signed_int_with_hold(ele_sales_delta, '元')}）",
            f"2、折扣情况：整体折扣率为{fmt_level_pct(cur_total.get('discount_rate', 0.0))}（环比{fmt_signed_pct(discount_delta)}）",
            f"3、流量表现：店均日曝光人数{fmt_int_abs(cur_total.get('exp_people_daily', 0.0))}（环比{fmt_signed_pct(exp_daily_growth)}），进店转化率{fmt_level_pct(cur_total.get('entry_rate', 0.0))}（环比{fmt_signed_pct(entry_delta)}），下单转化率{fmt_level_pct(cur_total.get('order_rate', 0.0))}（环比{fmt_signed_pct(order_rate_delta)}）",
            f"4、推广表现：消耗金额{fmt_int_abs(cur_total.get('ad_spend', 0.0))}元，进店数{fmt_int_abs(cur_total.get('ad_visits', 0.0))}人次，订单交易额{fmt_int_abs(cur_total.get('ad_orig', 0.0))}元，实付ROI为{cur_total.get('ad_roi', 0.0):.1f}",
            "5、服务指标",
            f"中差评：{fmt_int_abs(bad_total)}条",
        ]
    )


def write_email_content_sheet(wb) -> None:
    if "邮件内容" in wb.sheetnames:
        ws = wb["邮件内容"]
    else:
        ws = wb.create_sheet("邮件内容")
    if wb.sheetnames[-1] != "邮件内容":
        wb.move_sheet(ws, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("邮件内容"))
    for merged in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged))
    for row in ws.iter_rows():
        for cell in row:
            cell.value = None
    for col in range(1, 11):
        ws.column_dimensions[get_column_letter(col)].width = 14
    text = build_performance_email_text(wb)
    write_merged_text_area(ws, text, 1, 1, 10, min_rows=12)
    ws.sheet_state = "hidden"


def write_v2_compact(wb, prev_wb, stores: list[Store], metrics: dict[str, dict[str, Any]], totals: dict[str, Any]) -> None:
    ws = wb["V2"]
    prev_period = previous_period_sheet(prev_wb)
    prev_schema = period_value_schema(prev_period)
    prev_period_maps = {title: section_store_row_maps(prev_period, title, 3, 120) for title in ("营业数据", "流量数据", "推广数据", "门店评分")}
    prev_v2 = prev_wb["V2"] if "V2" in prev_wb.sheetnames else None

    v2_maps = {
        "业绩": section_store_row_maps(ws, "业绩", 3, 40, 1, 2),
        "客单折扣": section_store_row_maps(ws, "客单折扣", 23, 60, 1, 2),
        "流量数据": section_store_row_maps(ws, "流量数据", 43, 85, 1, 2),
        "推广数据": section_store_row_maps(ws, "推广数据", 64, 110, 1, 2),
    }
    prev_v2_maps = {
        title: section_store_row_maps(prev_v2, title, start, end, 1, 2) if prev_v2 else ({}, {})
        for title, start, end in (("业绩", 3, 40), ("客单折扣", 23, 60), ("流量数据", 43, 85), ("推广数据", 64, 110))
    }

    score_header = find_v2_score_header(ws)
    score_start = (score_header + 1) if score_header else 85
    score_end = contiguous_store_end(ws, score_start, max(ws.max_row or score_start, score_start), 1, 2)
    score_maps = sheet_store_row_maps(ws, score_start, max(score_end, score_start - 1), 1, 2)
    traffic_header_row = find_section_header_row(ws, "流量数据", 43, 1, 2)
    split_traffic = cell_text(ws.cell(traffic_header_row, 3).value) == "美团曝光人数_日均"

    def put(row: int, col: int, value: Any, fmt: str | None = None) -> None:
        write(ws.cell(row, col), value)
        if fmt:
            ws.cell(row, col).number_format = fmt

    def previous_period_value(store: Store | None, scope: str, key: str) -> Any:
        row = find_section_total_row(prev_period, "营业数据", 19) if store is None else matched_row_by_store(store, *prev_period_maps["营业数据"])
        col = prev_schema.get("营业数据", {}).get(scope, {}).get(key)
        return get_prev(prev_period, row, col) if row and col else None

    def previous_v2_value(title: str, store: Store | None, col: int) -> Any:
        if not prev_v2:
            return None
        if store is None:
            row = find_section_total_row(prev_v2, title, 19)
        else:
            row = matched_row_by_store(store, *prev_v2_maps[title])
        return get_prev(prev_v2, row, col) if row else None

    def write_performance(row: int, data: dict[str, Any], store: Store | None) -> None:
        put(row, 3, data["total"].get("sales_daily"), "#,##0")
        put(row, 4, growth(data["total"].get("sales_daily"), previous_period_value(store, "total", "sales_daily")), "0.0%")
        put(row, 5, growth(data["mt"].get("sales_daily"), previous_period_value(store, "mt", "sales_daily")), "0.0%")
        put(row, 6, growth(data["ele"].get("sales_daily"), previous_period_value(store, "ele", "sales_daily")), "0.0%")

    for store in stores:
        row = matched_row_by_store(store, *v2_maps["业绩"])
        if row:
            write_performance(row, metrics[store.code], store)
    write_performance(find_section_total_row(ws, "业绩", 19), totals, None)

    def write_discount(row: int, data: dict[str, Any], store: Store | None) -> None:
        cur_at = data["total"].get("at")
        cur_discount = data["total"].get("discount_rate")
        prev_at = previous_period_value(store, "total", "at")
        prev_discount = previous_period_value(store, "total", "discount_rate")
        if prev_discount is None:
            prev_discount = previous_v2_value("客单折扣", store, 5)
        put(row, 3, cur_at, "0.0")
        put(row, 4, diff(cur_at, prev_at), "0.0")
        put(row, 5, cur_discount, "0.0%")
        put(row, 6, diff(cur_discount, prev_discount), "0.0%")
        put(row, 8, prev_discount, "0.0%")

    for store in stores:
        row = matched_row_by_store(store, *v2_maps["客单折扣"])
        if row:
            write_discount(row, metrics[store.code], store)
    write_discount(find_section_total_row(ws, "客单折扣", 39), totals, None)

    def write_traffic(row: int, data: dict[str, Any], store: Store | None) -> None:
        if not split_traffic:
            total = data["total"]
            prev_exp = previous_v2_value("流量数据", store, 3)
            prev_entry = previous_v2_value("流量数据", store, 5)
            prev_order = previous_v2_value("流量数据", store, 7)
            put(row, 3, total.get("exp_people_daily"), "#,##0")
            put(row, 4, growth(total.get("exp_people_daily"), prev_exp), "0.0%")
            put(row, 5, total.get("entry_rate"), "0.0%")
            put(row, 6, diff(total.get("entry_rate"), prev_entry), "0.0%")
            put(row, 7, total.get("order_rate"), "0.0%")
            put(row, 8, diff(total.get("order_rate"), prev_order), "0.0%")
            return
        prev_row = (
            find_section_total_row(prev_period, "流量数据", 39)
            if store is None else matched_row_by_store(store, *prev_period_maps["流量数据"])
        )
        for scope, start in (("mt", 3), ("ele", 9)):
            values = data[scope]
            prev_cols = prev_schema.get("流量数据", {}).get(scope, {})

            def previous(key: str) -> Any:
                col = prev_cols.get(key)
                return get_prev(prev_period, prev_row, col) if prev_row and col else None

            put(row, start, values.get("exp_people_daily"), "#,##0")
            put(row, start + 1, growth(values.get("exp_people_daily"), previous("exp_people_daily")), "0.0%")
            put(row, start + 2, values.get("entry_rate"), "0.0%")
            put(row, start + 3, diff(values.get("entry_rate"), previous("entry_rate")), "0.0%")
            put(row, start + 4, values.get("order_rate"), "0.0%")
            put(row, start + 5, diff(values.get("order_rate"), previous("order_rate")), "0.0%")

    for store in stores:
        row = matched_row_by_store(store, *v2_maps["流量数据"])
        if row:
            write_traffic(row, metrics[store.code], store)
    write_traffic(find_section_total_row(ws, "流量数据", 59), totals, None)

    def write_promo(row: int, data: dict[str, Any]) -> None:
        put(row, 3, data["mt"].get("ad_spend"), "#,##0")
        put(row, 4, data["mt"].get("ad_roi"), "0.00")
        put(row, 5, data["ele"].get("ad_spend"), "#,##0")
        put(row, 6, data["ele"].get("ad_roi"), "0.00")

    for store in stores:
        row = matched_row_by_store(store, *v2_maps["推广数据"])
        if row:
            write_promo(row, metrics[store.code])
    write_promo(find_section_total_row(ws, "推广数据", 80), totals)

    for store in stores:
        row = matched_row_by_store(store, *score_maps)
        if not row:
            continue
        data = metrics[store.code]
        for col, value, fmt in (
            (3, data["mt"].get("score"), "0.0"),
            (4, data["mt"].get("good"), "#,##0"),
            (5, data["mt"].get("bad"), "#,##0"),
            (6, data["ele"].get("score"), "0.0"),
            (7, data["ele"].get("good"), "#,##0"),
            (8, data["ele"].get("bad"), "#,##0"),
        ):
            put(row, col, value, fmt)


def write_v2(wb, prev_wb, stores: list[Store], metrics: dict[str, dict[str, Any]], totals: dict[str, Any]) -> None:
    ws = wb["V2"]
    sheet = CURRENT_SHEET
    cur_ws = wb[sheet]
    if compact_period_schema(cur_ws):
        write_v2_compact(wb, prev_wb, stores, metrics, totals)
        return
    prev_ws = wb["上期"]
    cur_operating_total = find_section_total_row(cur_ws, "营业数据", 19)
    prev_operating_total = find_section_total_row(prev_ws, "营业数据", 19)
    cur_traffic_total = find_section_total_row(cur_ws, "流量数据", 39)
    prev_traffic_total = find_section_total_row(prev_ws, "流量数据", 39)
    cur_promo_total = find_section_total_row(cur_ws, "推广数据", 59)
    cur_section_maps = {
        "营业数据": section_store_row_maps(cur_ws, "营业数据", 3, 18, 2, 3),
        "流量数据": section_store_row_maps(cur_ws, "流量数据", 23, 38, 2, 3),
        "推广数据": section_store_row_maps(cur_ws, "推广数据", 43, 58, 2, 3),
        "门店评分": section_store_row_maps(cur_ws, "门店评分", 63, 78, 2, 3),
    }
    prev_section_maps = {
        "营业数据": section_store_row_maps(prev_ws, "营业数据", 3, 18, 2, 3),
        "流量数据": section_store_row_maps(prev_ws, "流量数据", 23, 38, 2, 3),
        "推广数据": section_store_row_maps(prev_ws, "推广数据", 43, 58, 2, 3),
        "门店评分": section_store_row_maps(prev_ws, "门店评分", 63, 78, 2, 3),
    }

    v2_maps = {
        "业绩": section_store_row_maps(ws, "业绩", 3, 18, 1, 2),
        "客单折扣": section_store_row_maps(ws, "客单折扣", 23, 38, 1, 2),
        "流量数据": section_store_row_maps(ws, "流量数据", 43, 58, 1, 2),
        "推广数据": section_store_row_maps(ws, "推广数据", 64, 79, 1, 2),
    }
    score_header = find_v2_score_header(ws)
    if score_header:
        score_start = score_header + 1
        score_end = contiguous_store_end(ws, score_start, max(ws.max_row or score_start, score_start), 1, 2)
        v2_score_maps = sheet_store_row_maps(ws, score_start, max(score_end, score_start - 1), 1, 2)
    else:
        score_end = contiguous_store_end(ws, 85, max(ws.max_row or 85, 85), 1, 2)
        v2_score_maps = sheet_store_row_maps(ws, 85, max(score_end, 84), 1, 2)

    def section_rows(title: str, v2_row: int, cur_fallback: int) -> tuple[int, int | None]:
        code = ws.cell(v2_row, 1).value
        name = ws.cell(v2_row, 2).value
        cur_row = matched_row_by_code_name(code, name, *cur_section_maps[title]) or cur_fallback
        prev_row = matched_row_by_code_name(code, name, *prev_section_maps[title])
        return cur_row, prev_row

    for r_v2 in ordered_store_rows(ws, *v2_maps["业绩"], stores=stores):
        r_cur, _ = section_rows("营业数据", r_v2, r_v2)
        ws.cell(r_v2, 3).value = f"='{sheet}'!D{r_cur}"
        ws.cell(r_v2, 4).value = f"='{sheet}'!F{r_cur}"
        ws.cell(r_v2, 5).value = f"='{sheet}'!P{r_cur}"
        ws.cell(r_v2, 6).value = f"='{sheet}'!Z{r_cur}"
    v2_perf_total = find_section_total_row(ws, "业绩", 19)
    ws.cell(v2_perf_total, 3).value = f"='{sheet}'!D{cur_operating_total}"
    ws.cell(v2_perf_total, 4).value = f"='{sheet}'!F{cur_operating_total}"
    ws.cell(v2_perf_total, 5).value = f"='{sheet}'!P{cur_operating_total}"
    ws.cell(v2_perf_total, 6).value = f"='{sheet}'!Z{cur_operating_total}"

    for r_v2 in ordered_store_rows(ws, *v2_maps["客单折扣"], stores=stores):
        r_cur, r_prev = section_rows("营业数据", r_v2, r_v2)
        ws.cell(r_v2, 3).value = f"='{sheet}'!K{r_cur}"
        ws.cell(r_v2, 4).value = f"='{sheet}'!L{r_cur}"
        ws.cell(r_v2, 5).value = f"='{sheet}'!H{r_cur}"
        ws.cell(r_v2, 6).value = f"=E{r_v2}-H{r_v2}"
        ws.cell(r_v2, 8).value = f"='上期'!H{r_prev}" if r_prev else None
    v2_discount_total = find_section_total_row(ws, "客单折扣", 39)
    ws.cell(v2_discount_total, 3).value = f"='{sheet}'!K{cur_operating_total}"
    ws.cell(v2_discount_total, 4).value = f"='{sheet}'!L{cur_operating_total}"
    ws.cell(v2_discount_total, 5).value = f"='{sheet}'!H{cur_operating_total}"
    ws.cell(v2_discount_total, 6).value = f"=E{v2_discount_total}-H{v2_discount_total}"
    ws.cell(v2_discount_total, 8).value = f"='上期'!H{prev_operating_total}"

    for r_v2 in ordered_store_rows(ws, *v2_maps["流量数据"], stores=stores):
        r_cur, r_prev = section_rows("流量数据", r_v2, r_v2)
        for c_v2, c_cur in zip([3, 5, 6, 7, 8], ["D", "G", "H", "I", "K"]):
            ws.cell(r_v2, c_v2).value = f"='{sheet}'!{c_cur}{r_cur}"
        ws.cell(r_v2, 4).value = f"=IFERROR('{sheet}'!D{r_cur}/'上期'!D{r_prev}-1,0)" if r_prev else None
        ws.cell(r_v2, 4).number_format = "0.0%"
    v2_traffic_total = find_section_total_row(ws, "流量数据", 59)
    ws.cell(v2_traffic_total, 3).value = f"='{sheet}'!D{cur_traffic_total}"
    ws.cell(v2_traffic_total, 4).value = f"=IFERROR('{sheet}'!D{cur_traffic_total}/'上期'!D{prev_traffic_total}-1,0)"
    ws.cell(v2_traffic_total, 4).number_format = "0.0%"
    ws.cell(v2_traffic_total, 5).value = f"='{sheet}'!G{cur_traffic_total}"
    ws.cell(v2_traffic_total, 6).value = f"='{sheet}'!H{cur_traffic_total}"
    ws.cell(v2_traffic_total, 7).value = f"='{sheet}'!I{cur_traffic_total}"
    ws.cell(v2_traffic_total, 8).value = f"='{sheet}'!K{cur_traffic_total}"

    for r_v2 in ordered_store_rows(ws, *v2_maps["推广数据"], stores=stores):
        r_cur, _ = section_rows("推广数据", r_v2, r_v2)
        ws.cell(r_v2, 3).value = f"='{sheet}'!Q{r_cur}"
        ws.cell(r_v2, 4).value = f"='{sheet}'!S{r_cur}"
        ws.cell(r_v2, 5).value = f"='{sheet}'!AA{r_cur}"
        ws.cell(r_v2, 6).value = f"='{sheet}'!AC{r_cur}"
    v2_promo_total = find_section_total_row(ws, "推广数据", 80)
    ws.cell(v2_promo_total, 3).value = f"='{sheet}'!Q{cur_promo_total}"
    ws.cell(v2_promo_total, 4).value = f"='{sheet}'!S{cur_promo_total}"
    ws.cell(v2_promo_total, 5).value = f"='{sheet}'!AA{cur_promo_total}"
    ws.cell(v2_promo_total, 6).value = f"='{sheet}'!AC{cur_promo_total}"

    for r_v2 in ordered_store_rows(ws, *v2_score_maps, stores=stores):
        r_cur, _ = section_rows("门店评分", r_v2, r_v2)
        for c_v2, c_cur in zip([3, 4, 5, 6, 7, 8], ["N", "P", "Q", "X", "Z", "AA"]):
            ws.cell(r_v2, c_v2).value = f"='{sheet}'!{c_cur}{r_cur}"


def write_distance_and_paid(wb, prev_wb, distance, paid, stores: list[Store]) -> None:
    ws = wb["订单距离及实付区间"]
    prev = prev_wb["订单距离及实付区间"]
    pct_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 14, 15, 16, 17, 18, 19, 20, 21, 22, 25, 26, 27, 28, 29, 30, 31, 32, 33]
    prev_distance_maps = titled_store_row_maps(prev, ["订单距离分布"], 5, 20, 2, 1)
    prev_paid_maps = titled_store_row_maps(prev, ["实付区间订单占比"], 24, 39, 2, 1)
    distance_maps = titled_store_row_maps(ws, ["订单距离分布"], 5, 20, 2, 1)
    paid_maps = titled_store_row_maps(ws, ["实付区间订单占比"], 24, 39, 2, 1)
    distance_rows: list[int] = []
    paid_rows: list[int] = []
    for store in stores:
        r = matched_row_by_store(store, *distance_maps)
        if not r:
            continue
        distance_rows.append(r)
        code = store_code_by_sheet_row(ws, r, stores, 2, 1)
        for label_col in (13, 24):
            ws.cell(r, label_col).value = code
        prev_r = matched_row_by_code_name(code, ws.cell(r, 1).value, *prev_distance_maps)
        p = distance.get(code, {"total": {}, "mt": {}, "ele": {}})
        # Previous current values into prior columns.
        for cur_col, prev_col in [(3, 4), (6, 7), (9, 10), (14, 15), (17, 18), (20, 21), (25, 26), (28, 29), (31, 32)]:
            write(ws.cell(r, prev_col), prev.cell(prev_r, cur_col).value if prev_r else 0)
        vals = [
            (3, p["total"].get("0_1", 0.0)),
            (6, p["total"].get("1_3", 0.0)),
            (9, p["total"].get("gt3", 0.0)),
            (14, p["mt"].get("0_1", 0.0)),
            (17, p["mt"].get("1_3", 0.0)),
            (20, p["mt"].get("gt3", 0.0)),
            (25, p["ele"].get("0_1", 0.0)),
            (28, p["ele"].get("1_3", 0.0)),
            (31, p["ele"].get("gt3", 0.0)),
        ]
        for col, val in vals:
            write(ws.cell(r, col), val)
        for current_col, prior_col, delta_col in [(3, 4, 5), (6, 7, 8), (9, 10, 11), (14, 15, 16), (17, 18, 19), (20, 21, 22), (25, 26, 27), (28, 29, 30), (31, 32, 33)]:
            write(ws.cell(r, delta_col), diff(ws.cell(r, current_col).value, ws.cell(r, prior_col).value))

        r2 = matched_row_by_store(store, *paid_maps)
        if not r2:
            continue
        paid_rows.append(r2)
        paid_code = store_code_by_sheet_row(ws, r2, stores, 2, 1) or code
        for label_col in (13, 24):
            ws.cell(r2, label_col).value = paid_code
        prev_r2 = matched_row_by_code_name(paid_code, ws.cell(r2, 1).value, *prev_paid_maps)
        q = paid.get(paid_code, {"total": {}, "mt": {}, "ele": {}})
        for cur_col, prev_col in [(3, 4), (6, 7), (9, 10), (14, 15), (17, 18), (20, 21), (25, 26), (28, 29), (31, 32)]:
            write(ws.cell(r2, prev_col), prev.cell(prev_r2, cur_col).value if prev_r2 else 0)
        vals2 = [
            (3, q["total"].get("0_20", 0.0)),
            (6, q["total"].get("20_30", 0.0)),
            (9, q["total"].get("gt30", 0.0)),
            (14, q["mt"].get("0_20", 0.0)),
            (17, q["mt"].get("20_30", 0.0)),
            (20, q["mt"].get("gt30", 0.0)),
            (25, q["ele"].get("0_20", 0.0)),
            (28, q["ele"].get("20_30", 0.0)),
            (31, q["ele"].get("gt30", 0.0)),
        ]
        for col, val in vals2:
            write(ws.cell(r2, col), val)
        for current_col, prior_col, delta_col in [(3, 4, 5), (6, 7, 8), (9, 10, 11), (14, 15, 16), (17, 18, 19), (20, 21, 22), (25, 26, 27), (28, 29, 30), (31, 32, 33)]:
            write(ws.cell(r2, delta_col), diff(ws.cell(r2, current_col).value, ws.cell(r2, prior_col).value))
    for row in distance_rows + paid_rows:
        for col in pct_cols:
            ws.cell(row, col).number_format = "0.0%"

    def total_row_for(sheet, title: str) -> int | None:
        title_row = find_text_row(sheet, [title], max_col=8)
        if not title_row:
            return None
        next_title = find_text_row(sheet, ["实付区间订单占比"], start_row=title_row + 1, max_col=8) if title == "订单距离分布" else None
        for row in range(title_row + 1, next_title or (sheet.max_row or title_row) + 1):
            if cell_text(sheet.cell(row, 1).value) == "总计":
                return row
        return None

    for title, source, buckets in (
        ("订单距离分布", distance, ("0_1", "1_3", "gt3")),
        ("实付区间订单占比", paid, ("0_20", "20_30", "gt30")),
    ):
        total_row = total_row_for(ws, title)
        if not total_row:
            continue
        prev_total_row = total_row_for(prev, title)
        for scope, start_col, label_col in (("total", 3, 1), ("mt", 14, 13), ("ele", 25, 24)):
            ws.cell(total_row, label_col).value = "总计"
            denominator = sum(source.get(store.code, {}).get(scope, {}).get("total_count", 0.0) for store in stores)
            for index, bucket in enumerate(buckets):
                current_col = start_col + index * 3
                prior_col = current_col + 1
                delta_col = current_col + 2
                numerator = sum(source.get(store.code, {}).get(scope, {}).get(f"{bucket}_count", 0.0) for store in stores)
                current = safe_div(numerator, denominator)
                previous = prev.cell(prev_total_row, current_col).value if prev_total_row else None
                for col, value in ((current_col, current), (prior_col, previous), (delta_col, diff(current, previous))):
                    write(ws.cell(total_row, col), value)
                    ws.cell(total_row, col).number_format = "0.0%"


def write_products(wb, prev_wb, single_rows, pkg_rows, prev_single_qty, prev_pkg_qty, total_store_days, new_packages) -> None:
    def set_num_formats(sheet, row_start: int, row_end: int, int_cols: list[int], pct_cols: list[int]) -> None:
        for row in range(row_start, row_end + 1):
            for col in int_cols:
                sheet.cell(row, col).number_format = "#,##0"
            for col in pct_cols:
                sheet.cell(row, col).number_format = "0.0%"

    ws = wb["商品销售排行-单品"]
    prev = prev_wb["商品销售排行-单品"]
    ws["G1"] = "上周销量"
    ws["H1"] = "环比"
    template_total_row = find_label_row(ws, "总计", None, 2) or 63
    prev_total_row = find_label_row(prev, "总计", None, 2) or 63
    existing_capacity = max(template_total_row - 2, 0)
    needed_capacity = len(single_rows)
    if needed_capacity > existing_capacity:
        rows_to_add = needed_capacity - existing_capacity
        ws.insert_rows(template_total_row, rows_to_add)
        for row in range(template_total_row, template_total_row + rows_to_add):
            copy_row_style(ws, template_total_row - 1, row, 13)
    elif needed_capacity < existing_capacity:
        ws.delete_rows(2 + needed_capacity, existing_capacity - needed_capacity)
    total_row = 2 + needed_capacity
    for row in range(2, total_row):
        for col in range(1, 9):
            ws.cell(row, col).value = None
        ws.cell(row, 12).value = None
        ws.cell(row, 13).value = None
    # Previous current product list as auxiliary.
    for idx, row in enumerate(range(2, prev_total_row)):
        previous_name = prev.cell(row, 3).value
        ws.cell(row, 12).value = clean_product_name(previous_name) if previous_name else None
        ws.cell(row, 13).value = prev.cell(row, 4).value
    for idx, item in enumerate(single_rows, start=2):
        prev_qty = prev_single_qty.get(item["name"], 0.0)
        values = [idx - 1, item["category"], item["name"], item["qty"], item["usd"], item["sales"], prev_qty, diff(item["qty"], prev_qty)]
        for col, value in enumerate(values, start=1):
            write(ws.cell(idx, col), value)
    qty_sum = sum(item["qty"] for item in single_rows)
    sales_sum = sum(item["sales"] for item in single_rows)
    prev_sum = sum(prev_single_qty.values())
    write(ws.cell(total_row, 1), "总计")
    for col, value in {4: qty_sum, 5: safe_div(qty_sum, total_store_days or PERIOD_DAYS), 6: sales_sum, 7: prev_sum, 8: diff(qty_sum, prev_sum), 13: prev_sum}.items():
        write(ws.cell(total_row, col), value)
    set_num_formats(ws, 2, total_row, [4, 5, 6, 7, 8, 13], [])
    ws.column_dimensions["L"].hidden = True
    ws.column_dimensions["M"].hidden = True

    ws2 = wb["商品销售排行-套餐"]
    ws2["F1"] = "上周销量"
    ws2["I1"] = "上周销量占比"
    needed_rows = len(pkg_rows)
    total_row = 2 + needed_rows
    existing_total = 9
    existing_capacity = max(existing_total - 2, 0)
    if needed_rows > existing_capacity:
        ws2.insert_rows(existing_total, needed_rows - existing_capacity)
        for r in range(existing_total, total_row):
            copy_row_style(ws2, existing_total - 1, r, 13)
    elif needed_rows < existing_capacity:
        ws2.delete_rows(2 + needed_rows, existing_capacity - needed_rows)
    ws2.cell(1, 12).value = "产品名"
    ws2.cell(1, 13).value = "销售量"
    for r in range(2, total_row):
        for c in range(1, 14):
            ws2.cell(r, c).value = None
    for i, (name, qty) in enumerate(prev_pkg_qty.items(), start=2):
        ws2.cell(i, 12).value = name
        ws2.cell(i, 13).value = qty
    total_qty = sum(item["qty"] for item in pkg_rows)
    total_sales = sum(item["sales"] for item in pkg_rows)
    prev_total = sum(prev_pkg_qty.values())
    for idx, item in enumerate(pkg_rows, start=2):
        prev_qty = prev_pkg_qty.get(item["name"], 0.0)
        share = safe_div(item["qty"], total_qty)
        prev_share = safe_div(prev_qty, prev_total)
        values = [
            idx - 1,
            item["name"],
            item["qty"],
            item["usd"],
            item["sales"],
            prev_qty,
            diff(item["qty"], prev_qty),
            share,
            prev_share,
            diff(share, prev_share),
        ]
        for col, value in enumerate(values, start=1):
            write(ws2.cell(idx, col), value)
    write(ws2.cell(total_row, 1), "总计")
    total_values = {3: total_qty, 4: safe_div(total_qty, total_store_days or PERIOD_DAYS), 5: total_sales, 6: prev_total, 7: diff(total_qty, prev_total), 8: 1, 9: 1, 10: 0}
    for col, value in total_values.items():
        write(ws2.cell(total_row, col), value)
    set_num_formats(ws2, 2, total_row, [3, 4, 5, 6, 7, 13], [8, 9, 10])
    ws2.column_dimensions["E"].width = max(float(ws2.column_dimensions["E"].width or 0), 12)
    ws2.column_dimensions["L"].hidden = True
    ws2.column_dimensions["M"].hidden = True


def write_complaints(wb, prev_wb, counts, top_rows) -> None:
    ws = wb["用户体验-客诉"]
    prev = prev_wb["用户体验-客诉"]
    ws.cell(2, 3).value = PREVIOUS_SHEET
    ws.cell(2, 4).value = CURRENT_SHEET
    cats = ["少餐具", "少菜品", "少酱料", "送错餐", "未看备注", "菜品口味", "菜品质量", "性价比低", "菜品异物", "客户原因", "物流问题", "服务态度差", "包装问题", "其他"]
    row_map = {ws.cell(r, 2).value: r for r in range(3, 17)}
    for cat in cats:
        r = row_map[cat]
        prev_val = prev.cell(r, 4).value
        cur_val = counts.get(cat, 0.0)
        write(ws.cell(r, 3), prev_val)
        write(ws.cell(r, 4), cur_val)
        write(ws.cell(r, 6), safe_div(cur_val, sum(counts.values())))
        write(ws.cell(r, 7), diff(cur_val, prev_val))
        ws.cell(r, 6).number_format = "0.0%"
    write(ws.cell(17, 3), sum((prev.cell(row_map[cat], 4).value or 0) for cat in cats))
    write(ws.cell(17, 4), sum(counts.values()))
    write(ws.cell(17, 7), diff(ws.cell(17, 4).value, ws.cell(17, 3).value))
    for row in range(3, 18):
        for col in (3, 4, 6, 7):
            cell = ws.cell(row, col)
            if not isinstance(cell.value, (int, float)):
                continue
            font = copy(cell.font)
            font.color = "FF0000" if col == 7 and cell.value < 0 else "000000"
            cell.font = font

    start = 23
    for r in range(start, 33):
        for c in range(1, 17):
            ws.cell(r, c).value = None
    for idx, item in enumerate(top_rows[:10], start=start):
        values = [item["store"], item["total"]] + [item.get(cat, 0.0) for cat in cats]
        for col, value in enumerate(values, start=1):
            write(ws.cell(idx, col), value)


def write_delivery(wb, prev_wb, mt_delivery, ele_delivery) -> None:
    ws = wb["用户体验-配送"]
    prev = prev_wb["用户体验-配送"]
    prev_maps = delivery_row_maps(prev)
    for row in range(3, 19):
        mt_id = norm_id(ws.cell(row, 4).value)
        ele_id = norm_id(ws.cell(row, 3).value)
        prev_row = matched_delivery_row(ws, row, prev_maps) or row
        # Map by IDs using ORA table indirectly from delivery rows.
        mt_value = None
        ele_value = None
        # Delivery dicts are keyed by store code, so lookup through row IDs.
        # The caller writes helper maps into hidden attributes via closures? Simpler: match below in main.
        write(ws.cell(row, 9), prev.cell(prev_row, 8).value)
        write(ws.cell(row, 16), prev.cell(prev_row, 15).value)
        # Current values are filled by main using ID-to-code maps after this function starts.


def fill_delivery_values(wb, prev_wb, mt_delivery, ele_delivery, mt_counts, ele_counts, mt_to_code, ele_to_code) -> None:
    ws = wb["用户体验-配送"]
    prev = prev_wb["用户体验-配送"]
    ws.cell(2, 8).value = f"{CURRENT_SHEET}日配送时长"
    ws.cell(2, 9).value = f"{PREVIOUS_SHEET}日配送时长"
    ws.cell(2, 15).value = f"{CURRENT_SHEET}日配送时长"
    ws.cell(2, 16).value = f"{PREVIOUS_SHEET}日配送时长"
    prev_start, prev_end = delivery_row_bounds(prev)
    prev_maps = delivery_row_maps(prev, prev_start, max(prev_end, prev_start - 1))
    start, end = delivery_row_bounds(ws)

    def write_delivery_number(row: int, col: int, value: Any) -> None:
        cell = ws.cell(row, col)
        write(cell, value)
        cell.number_format = "0.00"

    for row in range(start, end + 1):
        mt_code = mt_to_code.get(norm_id(ws.cell(row, 4).value))
        ele_code = ele_to_code.get(norm_id(ws.cell(row, 3).value))
        prev_row = matched_delivery_row(ws, row, prev_maps)
        if prev_row:
            # 配送配置以上周周报为准；本期只重新计算配送时长。
            for col in (*range(1, 8), *range(11, 15)):
                write(ws.cell(row, col), prev.cell(prev_row, col).value)
        for col in (3, 4):
            font = copy(ws.cell(row, col).font)
            font.color = "000000"
            ws.cell(row, col).font = font
        mt_cur = mt_delivery.get(mt_code) if mt_code else None
        ele_cur = ele_delivery.get(ele_code) if ele_code else None
        write_delivery_number(row, 8, mt_cur)
        write_delivery_number(row, 9, prev.cell(prev_row, 8).value if prev_row else None)
        write_delivery_number(row, 10, diff(mt_cur, ws.cell(row, 9).value))
        write_delivery_number(row, 15, ele_cur)
        write_delivery_number(row, 16, prev.cell(prev_row, 15).value if prev_row else None)
        write_delivery_number(row, 17, diff(ele_cur, ws.cell(row, 16).value))

    standard_height = ws.row_dimensions[start].height or 33
    for row in range(start, end + 1):
        ws.row_dimensions[row].height = standard_height
        for col in (8, 9, 10, 15, 16, 17):
            copy_cell_style(ws.cell(start, col), ws.cell(row, col))
            ws.cell(row, col).number_format = "0.00"

    for area in list(ws.conditional_formatting):
        columns = {col for cell_range in area.sqref.ranges for col in range(cell_range.min_col, cell_range.max_col + 1)}
        rules = ws.conditional_formatting._cf_rules[area]
        if columns <= {10, 17}:
            del ws.conditional_formatting[str(area.sqref)]
        elif 7 in columns:
            retained = [rule for rule in rules if rule.type != "duplicateValues"]
            if retained:
                ws.conditional_formatting._cf_rules[area] = retained
            else:
                del ws.conditional_formatting[str(area.sqref)]
    green_fill = PatternFill(fill_type="solid", fgColor="D9EAD3")
    red_fill = PatternFill(fill_type="solid", fgColor="F4CCCC")
    for col in (10, 17):
        area = f"{get_column_letter(col)}{start}:{get_column_letter(col)}{end}"
        ws.conditional_formatting.add(area, CellIsRule(operator="lessThan", formula=["0"], fill=green_fill))
        ws.conditional_formatting.add(area, CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill))

    def weighted_average(values: dict[str, float], counts: dict[str, int]) -> float | None:
        items = [(value, counts.get(code, 0)) for code, value in values.items() if value > 0 and math.isfinite(value)]
        return safe_div(sum(value * count for value, count in items), sum(count for _, count in items))

    total_row = end + 1
    if cell_text(ws.cell(total_row, 2).value) == "总计":
        prev_total_row = find_label_row(prev, "总计", None, 2)
        for current_col, prior_col, delta_col, values, counts in (
            (8, 9, 10, mt_delivery, mt_counts),
            (15, 16, 17, ele_delivery, ele_counts),
        ):
            current = weighted_average(values, counts)
            prior = prev.cell(prev_total_row, current_col).value if prev_total_row else None
            for col, value in ((current_col, current), (prior_col, prior), (delta_col, diff(current, prior))):
                write_delivery_number(total_row, col, value)


def copy_previous_week_to_previous_sheet(wb, prev_wb, prev_wb_format) -> None:
    ws = wb["上期"]
    prev_values = previous_period_sheet(prev_wb)
    prev_format = previous_period_sheet(prev_wb_format)
    layout = sheet_layout_from_xlsx(PREVIOUS, prev_format.title)

    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))

    source_max_row = max(prev_values.max_row, prev_format.max_row)
    source_max_col = max(prev_values.max_column, prev_format.max_column)
    max_row = max(ws.max_row, source_max_row)
    max_col = max(ws.max_column, source_max_col)
    blank_style = copy(ws.cell(1, 1)._style)
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell._style = copy(blank_style)

    def attr_bool(attrs: dict[str, str], key: str) -> bool:
        return str(attrs.get(key, "")).lower() in {"1", "true"}

    for col_attrs in layout["cols"]:
        min_col = int(float(col_attrs.get("min", "1")))
        max_col_attr = int(float(col_attrs.get("max", str(min_col))))
        for idx in range(min_col, max_col_attr + 1):
            target = ws.column_dimensions[get_column_letter(idx)]
            if "width" in col_attrs:
                target.width = float(col_attrs["width"])
            target.hidden = attr_bool(col_attrs, "hidden")
            if "outlineLevel" in col_attrs:
                target.outlineLevel = int(float(col_attrs["outlineLevel"]))
            target.collapsed = attr_bool(col_attrs, "collapsed")
            target.bestFit = attr_bool(col_attrs, "bestFit")

    for idx, row_attrs in layout["rows"].items():
        target = ws.row_dimensions[idx]
        if "ht" in row_attrs:
            target.height = float(row_attrs["ht"])
        target.hidden = attr_bool(row_attrs, "hidden")
        if "outlineLevel" in row_attrs:
            target.outlineLevel = int(float(row_attrs["outlineLevel"]))
        target.collapsed = attr_bool(row_attrs, "collapsed")

    value_rows = prev_values.iter_rows(min_row=1, max_row=source_max_row, min_col=1, max_col=source_max_col)
    format_rows = prev_format.iter_rows(min_row=1, max_row=source_max_row, min_col=1, max_col=source_max_col)
    for r, (value_row, format_row) in enumerate(zip(value_rows, format_rows), start=1):
        for c, (value_cell, src_fmt) in enumerate(zip(value_row, format_row), start=1):
            dst = ws.cell(r, c)
            dst.value = clean_error_value(value_cell.value)
            if getattr(src_fmt, "has_style", False):
                dst.font = copy(src_fmt.font)
                dst.fill = copy(src_fmt.fill)
                dst.border = copy(src_fmt.border)
                dst.alignment = copy(src_fmt.alignment)
                dst.protection = copy(src_fmt.protection)
                dst.number_format = src_fmt.number_format

    for merged_range in layout["merges"]:
        ws.merge_cells(str(merged_range))

    ws.freeze_panes = layout["freeze"]


def write_promotion_comparison_sheet(
    wb,
    prev_wb,
    stores: list[Store],
    metrics: dict[str, dict[str, Any]],
    totals: dict[str, Any],
) -> None:
    """Add a visible promotion comparison sheet before the previous-period sheet."""
    if PROMO_COMPARISON_SHEET in wb.sheetnames:
        wb.remove(wb[PROMO_COMPARISON_SHEET])
    insert_index = wb.sheetnames.index("上期") if "上期" in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet(PROMO_COMPARISON_SHEET, insert_index)
    cur_ws = wb[CURRENT_SHEET]
    prev = previous_period_sheet(prev_wb)

    prev_promo_by_code, prev_promo_by_name = section_store_row_maps(prev, "推广数据", 43, 58, 2, 3)
    prev_total_row = find_section_total_row(prev, "推广数据", 59)
    prev_promo_header = section_header(prev, "推广数据")
    promo_prev_cols: dict[str, dict[str, int | None]] = {}
    for scope, occurrence in {"total": 1, "mt": 2, "ele": 3}.items():
        promo_prev_cols[scope] = {
            "paid_exp": nth_header_col(prev, prev_promo_header, ["曝光次数"], occurrence, exact=False),
            "ad_share": nth_header_col(prev, prev_promo_header, ["广告曝光占比"], occurrence, exact=False),
            "ad_spend": nth_header_col(prev, prev_promo_header, ["消耗金额"], occurrence, exact=False),
            "ad_visits": nth_header_col(prev, prev_promo_header, ["进店数"], occurrence, exact=False),
            "ad_roi": nth_header_col(prev, prev_promo_header, PROMO_ROI_ALIASES, occurrence, exact=False),
            "ad_orig": nth_header_col(prev, prev_promo_header, PROMO_DEAL_AMOUNT_ALIASES, occurrence, exact=False),
            "ad_gmv_share": nth_header_col(prev, prev_promo_header, ["广告GMV占比"], occurrence, exact=False),
        }

    cur_promo_title = find_section_title_row(cur_ws, "推广数据") or 41
    cur_promo_header = section_header(cur_ws, "推广数据")
    cur_promo_total = find_section_total_row(cur_ws, "推广数据", 59)
    cur_store_template = cur_promo_header + 1
    for row in range(cur_promo_header + 1, max(cur_promo_total, cur_promo_header + 2)):
        if cell_text(cur_ws.cell(row, 2).value) not in {"", "店号", "总计"}:
            cur_store_template = row
            break

    fields = [
        ("paid_exp", "推广曝光次数", "growth", "#,##0", {"total": 4, "mt": 14, "ele": 24}),
        ("ad_share", "广告曝光占比", "diff", "0.0%", {"total": 6, "mt": 16, "ele": 26}),
        ("ad_spend", "消耗金额", "growth", "#,##0", {"total": 7, "mt": 17, "ele": 27}),
        ("ad_visits", "进店数", "growth", "#,##0", {"total": 8, "mt": 18, "ele": 28}),
        ("ad_orig", "订单交易额", "growth", "#,##0", {"total": 10, "mt": 20, "ele": 30}),
        ("ad_roi", "实付ROI", "diff", "#,##0.0", {"total": 9, "mt": 19, "ele": 29}),
        ("ad_gmv_share", "广告GMV占比", "diff", "0.0%", {"total": 11, "mt": 21, "ele": 31}),
    ]
    scopes = [
        ("total", "推广数据", 4),
        ("mt", "美团推广数据", 27),
        ("ele", "饿了么推广数据", 50),
    ]
    group_width = len(fields) * 3

    def previous_values(store: Store | None, scope: str) -> dict[str, Any]:
        row = prev_total_row if store is None else matched_row_by_store(store, prev_promo_by_code, prev_promo_by_name)
        if not row:
            return {}
        return {key: get_prev(prev, row, col) if col else 0.0 for key, col in promo_prev_cols[scope].items()}

    def set_from_template(dst_row: int, dst_col: int, src_row: int, src_col: int, value: Any, number_format: str | None = None) -> None:
        cell = ws.cell(dst_row, dst_col)
        copy_cell_style(cur_ws.cell(src_row, src_col), cell)
        write(cell, value)
        if number_format:
            cell.number_format = number_format
        cell.alignment = copy(cell.alignment)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = cur_ws.row_dimensions[cur_promo_title].height
    ws.row_dimensions[2].height = cur_ws.row_dimensions[cur_promo_header].height
    ws.column_dimensions["A"].width = 3
    for col in (2, 3):
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = cur_ws.column_dimensions[letter].width or (12 if col == 2 else 18)

    set_from_template(2, 2, cur_promo_header, 2, "店号")
    set_from_template(2, 3, cur_promo_header, 3, "店名")
    for key, scope_label, start_col in scopes:
        end_col = start_col + group_width - 1
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        title_cell = ws.cell(1, start_col)
        copy_cell_style(cur_ws.cell(cur_promo_title, 3), title_cell)
        title_cell.value = f"{scope_label}（本期 {CURRENT_SHEET} vs 上期 {PREVIOUS_SHEET}）"
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        col = start_col
        for field_key, label, mode, number_format, source_cols in fields:
            source_col = source_cols[key]
            metric_label = f"{scope_label}{label}" if field_key == "paid_exp" and key != "total" else label
            for header in (metric_label, "上期", "环比" if mode == "growth" else "差值"):
                set_from_template(2, col, cur_promo_header, source_col, header)
                ws.column_dimensions[get_column_letter(col)].width = cur_ws.column_dimensions[get_column_letter(source_col)].width or 12
                col += 1

    data_start = 3
    for offset, store in enumerate(stores):
        row = data_start + offset
        ws.row_dimensions[row].height = cur_ws.row_dimensions[cur_store_template].height
        set_from_template(row, 2, cur_store_template, 2, store.code)
        set_from_template(row, 3, cur_store_template, 3, store.name)
        for scope, _scope_label, start_col in scopes:
            cur = metrics.get(store.code, {}).get(scope, {})
            prev_values = previous_values(store, scope)
            col = start_col
            for key, _label, mode, number_format, source_cols in fields:
                source_col = source_cols[scope]
                cur_value = cur.get(key)
                prev_value = prev_values.get(key)
                comp_value = growth(cur_value, prev_value) if mode == "growth" else diff(cur_value, prev_value)
                values = [
                    (cur_value, number_format),
                    (prev_value, number_format),
                    (comp_value, "0.0%" if mode == "growth" else number_format),
                ]
                for value, fmt in values:
                    set_from_template(row, col, cur_store_template, source_col, value, fmt)
                    col += 1

    total_row = data_start + len(stores)
    ws.row_dimensions[total_row].height = cur_ws.row_dimensions[cur_promo_total].height
    set_from_template(total_row, 2, cur_promo_total, 2, "")
    set_from_template(total_row, 3, cur_promo_total, 3, "总计")
    for scope, _scope_label, start_col in scopes:
        total = totals[scope]
        prev_total_values = previous_values(None, scope)
        col = start_col
        for key, _label, mode, number_format, source_cols in fields:
            source_col = source_cols[scope]
            cur_value = total.get(key)
            prev_value = prev_total_values.get(key)
            comp_value = growth(cur_value, prev_value) if mode == "growth" else diff(cur_value, prev_value)
            values = [
                (cur_value, number_format),
                (prev_value, number_format),
                (comp_value, "0.0%" if mode == "growth" else number_format),
            ]
            for value, fmt in values:
                set_from_template(total_row, col, cur_promo_total, source_col, value, fmt)
                col += 1
    for cell in ws[total_row]:
        font = copy(cell.font)
        font.bold = True
        cell.font = font
    ws.freeze_panes = "D3"
    ws.sheet_view.showGridLines = False


def write_promotion_comparison_sheet_reference(
    wb,
    prev_wb,
    stores: list[Store],
    mt_to_code: dict[str, str],
    ele_to_code: dict[str, str],
    metrics: dict[str, dict[str, Any]],
    totals: dict[str, Any],
) -> None:
    """Fill the template promotion comparison sheet, falling back to generated layout."""
    current_ws = wb[CURRENT_SHEET]
    section_row = find_section_title_row(current_ws, "营业数据")
    order_by_code = {}
    order_by_name = {}
    if section_row:
        for header_row in range(section_row + 1, min(section_row + 6, current_ws.max_row + 1)):
            headers = {
                cell_text(current_ws.cell(header_row, col).value): col
                for col in range(1, current_ws.max_column + 1)
            }
            code_col = headers.get("店号") or headers.get("门店编号")
            name_col = headers.get("店名") or headers.get("门店名称")
            if not code_col or not name_col:
                continue
            end_row = find_section_total_row_or_none(current_ws, "营业数据") or current_ws.max_row + 1
            order_by_code, order_by_name = sheet_store_row_maps(
                current_ws, header_row + 1, end_row - 1, code_col, name_col
            )
            break
    # Both platform blocks follow the current report's actual store rows.
    stores = sorted(
        stores,
        key=lambda store: matched_row_by_store(store, order_by_code, order_by_name) or float("inf"),
    )
    using_template_sheet = PROMO_COMPARISON_SHEET in wb.sheetnames
    if using_template_sheet:
        ws = wb[PROMO_COMPARISON_SHEET]
        if "上期" in wb.sheetnames and wb.sheetnames.index(PROMO_COMPARISON_SHEET) > wb.sheetnames.index("上期"):
            wb.move_sheet(ws, offset=wb.sheetnames.index("上期") - wb.sheetnames.index(PROMO_COMPARISON_SHEET))
    else:
        insert_index = wb.sheetnames.index("上期") if "上期" in wb.sheetnames else len(wb.sheetnames)
        ws = wb.create_sheet(PROMO_COMPARISON_SHEET, insert_index)
    prev = previous_period_sheet(prev_wb)

    fields = [
        ("ad_spend", "推广消耗", "growth", "#,##0_ "),
        ("avg_ad_spend", "日均推广消耗", "growth", "#,##0_ "),
        ("ad_orig", "推广营业额", "growth", "#,##0_ "),
        ("ad_orders", "推广订单数", "growth", "#,##0_ "),
        ("ad_roi", "实付ROI", "diff", "0.0"),
        ("ad_bid", "出价", "diff", "0.0"),
        ("exp_count", "总曝光次数", "growth", "#,##0_ "),
        ("ad_share", "推广曝光占比", "diff", "0.0%"),
        ("paid_exp", "推广曝光次数", "growth", "#,##0_ "),
        ("natural_exp", "自然曝光次数", "growth", "#,##0_ "),
    ]
    period_width = len(fields)
    current_label = export_label(START, END)
    previous_label = export_label(PREV_START, PREV_END)

    def metric_values(source: dict[str, Any] | None, *, zero_fill: bool = False) -> dict[str, Any]:
        source = source or {}
        zero = 0.0 if zero_fill else None
        ad_spend = source.get("ad_spend", zero)
        avg_ad_spend = source.get("avg_ad_spend", zero)
        ad_orig = source.get("ad_orig", zero)
        ad_orders = source.get("ad_orders", zero)
        exp_count = scalar_num(source.get("exp_count", 0.0))
        paid_exp = scalar_num(source.get("paid_exp", 0.0))
        ad_roi = source.get("ad_roi", zero)
        if ad_roi in (None, "") and zero_fill:
            ad_roi = safe_div(ad_orig, ad_spend) or 0.0
        ad_bid = source.get("ad_bid")
        if ad_bid in (None, ""):
            ad_bid = safe_div(ad_spend, source.get("ad_visits"))
        if ad_bid in (None, "") and zero_fill:
            ad_bid = 0.0
        ad_share = source.get("ad_share", zero)
        if ad_share in (None, "") and zero_fill:
            ad_share = safe_div(paid_exp, exp_count) or 0.0
        return {
            "ad_spend": ad_spend,
            "avg_ad_spend": avg_ad_spend,
            "ad_orig": ad_orig,
            "ad_orders": ad_orders,
            "ad_roi": ad_roi,
            "ad_bid": ad_bid,
            "exp_count": exp_count,
            "ad_share": ad_share,
            "paid_exp": paid_exp,
            "natural_exp": max(exp_count - paid_exp, 0.0),
        }

    def find_prev_promo_sheet():
        for title in (PROMO_COMPARISON_SHEET, "双平台推广"):
            if title in prev_wb.sheetnames:
                return prev_wb[title]
        return None

    def previous_block_values(sheet, keyword: str) -> tuple[dict[str, dict[str, Any]], dict[str, Any]]:
        title_row = None
        for row in range(1, (sheet.max_row or 1) + 1):
            if keyword in cell_text(sheet.cell(row, 1).value):
                title_row = row
                break

        header_row = None
        if title_row:
            for row in range(title_row + 1, min(sheet.max_row or title_row + 1, title_row + 5) + 1):
                if "推广消耗" in cell_text(sheet.cell(row, 2).value) and (
                    "推广营业额" in cell_text(sheet.cell(row, 3).value)
                    or "推广营业额" in cell_text(sheet.cell(row, 4).value)
                ):
                    header_row = row
                    break
        else:
            header_rows = [
                row
                for row in range(1, (sheet.max_row or 1) + 1)
                if "推广消耗" in cell_text(sheet.cell(row, 2).value)
                and (
                    "推广营业额" in cell_text(sheet.cell(row, 3).value)
                    or "推广营业额" in cell_text(sheet.cell(row, 4).value)
                )
            ]
            if keyword == "美团" and header_rows:
                header_row = header_rows[0]
            elif keyword == "饿了么" and len(header_rows) > 1:
                header_row = header_rows[1]
        if not header_row:
            return {}, {}

        row_values: dict[str, dict[str, Any]] = {}
        total_values: dict[str, Any] = {}
        label_aliases = {
            "ad_roi": ["实付ROI", "营业额ROI", *PROMO_ROI_ALIASES],
            "avg_ad_spend": ["日均推广消耗"],
        }
        metric_col_by_key: dict[str, int | None] = {}
        header_text_by_key: dict[str, str] = {}
        for key, label, _mode, _fmt in fields:
            aliases = [label, *label_aliases.get(key, [])]
            found_col = None
            found_text = ""
            for col in range(2, min(sheet.max_column or 2, 40) + 1):
                text = cell_text(sheet.cell(header_row, col).value)
                if any(alias and alias in text for alias in aliases):
                    found_col = col
                    found_text = text
                    break
            metric_col_by_key[key] = found_col
            header_text_by_key[key] = found_text
        for row in range(header_row + 1, (sheet.max_row or header_row) + 1):
            label = cell_text(sheet.cell(row, 1).value)
            if not label:
                continue
            values = {
                key: get_prev(sheet, row, metric_col_by_key.get(key)) if metric_col_by_key.get(key) else None
                for key, _label, _mode, _fmt in fields
            }
            # Older generated reports used this position for "活动"; never treat that value as bid.
            if "出价" not in header_text_by_key.get("ad_bid", ""):
                values["ad_bid"] = None
            if label == "总计":
                total_values = values
                break
            row_values[norm_store_name(label)] = values
        return row_values, total_values

    comparison_sheet = find_prev_promo_sheet()
    prev_comparison: dict[str, dict[str, dict[str, Any]]] = {"mt": {}, "ele": {}}
    prev_comparison_totals: dict[str, dict[str, Any]] = {"mt": {}, "ele": {}}
    if comparison_sheet is not None:
        prev_comparison["mt"], prev_comparison_totals["mt"] = previous_block_values(comparison_sheet, "美团")
        prev_comparison["ele"], prev_comparison_totals["ele"] = previous_block_values(comparison_sheet, "饿了么")
    prev_source_by_code, prev_source_totals = promotion_raw_metrics_for_period(stores, mt_to_code, ele_to_code, PREV_START, PREV_END)

    prev_promo_by_code, prev_promo_by_name = section_store_row_maps(prev, "推广数据", 43, 58, 2, 3)
    prev_traffic_by_code, prev_traffic_by_name = section_store_row_maps(prev, "流量数据", 23, 38, 2, 3)
    prev_promo_total_row = find_section_total_row(prev, "推广数据", 59)
    prev_traffic_total_row = find_section_total_row(prev, "流量数据", 39)
    prev_promo_header = section_header(prev, "推广数据")
    prev_traffic_header = section_header(prev, "流量数据")
    fallback_cols: dict[str, dict[str, int | None]] = {}
    for scope, occurrence in {"mt": 2, "ele": 3}.items():
        fallback_cols[scope] = {
            "paid_exp": nth_header_col(prev, prev_promo_header, ["推广曝光次数", "曝光次数"], occurrence, exact=False),
            "ad_share": nth_header_col(prev, prev_promo_header, ["推广曝光占比", "广告曝光占比"], occurrence, exact=False),
            "ad_spend": nth_header_col(prev, prev_promo_header, ["消耗金额", "推广消耗"], occurrence, exact=False),
            "ad_roi": nth_header_col(prev, prev_promo_header, ["营业额ROI", *PROMO_ROI_ALIASES], occurrence, exact=False),
            "ad_orig": nth_header_col(prev, prev_promo_header, ["推广营业额", *PROMO_DEAL_AMOUNT_ALIASES], occurrence, exact=False),
            "ad_visits": nth_header_col(prev, prev_promo_header, ["进店数", "访问提升数", "访问提升数(次)", "进店提升数"], occurrence, exact=False),
            "exp_count": nth_header_col(prev, prev_traffic_header, ["总曝光次数"], occurrence, exact=False),
        }

    def comparison_lookup(store: Store, scope: str) -> dict[str, Any] | None:
        block = prev_comparison.get(scope, {})
        keys = [norm_store_name(store.name), norm_store_name(store.name_full)]
        for key in keys:
            if key in block:
                return block[key]
        for key in keys:
            if not key:
                continue
            for existing, values in block.items():
                if existing and (key in existing or existing in key):
                    return values
        return None

    def fallback_previous_values(store: Store | None, scope: str) -> dict[str, Any]:
        promo_row = prev_promo_total_row if store is None else matched_row_by_store(store, prev_promo_by_code, prev_promo_by_name)
        traffic_row = prev_traffic_total_row if store is None else matched_row_by_store(store, prev_traffic_by_code, prev_traffic_by_name)
        cols = fallback_cols.get(scope, {})
        values = {
            "ad_spend": get_prev(prev, promo_row, cols.get("ad_spend")) if promo_row and cols.get("ad_spend") else None,
            "ad_orig": get_prev(prev, promo_row, cols.get("ad_orig")) if promo_row and cols.get("ad_orig") else None,
            "ad_orders": None,
            "ad_roi": get_prev(prev, promo_row, cols.get("ad_roi")) if promo_row and cols.get("ad_roi") else None,
            "ad_visits": get_prev(prev, promo_row, cols.get("ad_visits")) if promo_row and cols.get("ad_visits") else None,
            "exp_count": get_prev(prev, traffic_row, cols.get("exp_count")) if traffic_row and cols.get("exp_count") else None,
            "ad_share": get_prev(prev, promo_row, cols.get("ad_share")) if promo_row and cols.get("ad_share") else None,
            "paid_exp": get_prev(prev, promo_row, cols.get("paid_exp")) if promo_row and cols.get("paid_exp") else None,
        }
        if values.get("ad_spend") is not None and values.get("ad_visits") is not None:
            values["ad_bid"] = safe_div(values.get("ad_spend"), values.get("ad_visits"))
        else:
            values["ad_bid"] = None
        exp_count = scalar_num(values.get("exp_count", 0.0))
        paid_exp = scalar_num(values.get("paid_exp", 0.0))
        values["natural_exp"] = max(exp_count - paid_exp, 0.0) if values.get("exp_count") is not None else None
        return values

    def merge_promotion_sources(*sources: dict[str, Any] | None) -> dict[str, Any]:
        keys = [key for key, _label, _mode, _fmt in fields] + ["ad_visits", "business_days"]
        merged: dict[str, Any] = {}
        for key in keys:
            for source in sources:
                if source and has_value(source.get(key)):
                    merged[key] = source.get(key)
                    break
            else:
                merged[key] = None
        if not has_value(merged.get("ad_roi")) and has_value(merged.get("ad_orig")) and has_value(merged.get("ad_spend")):
            merged["ad_roi"] = safe_div(merged.get("ad_orig"), merged.get("ad_spend"))
        if not has_value(merged.get("avg_ad_spend")) and has_value(merged.get("ad_spend")) and has_value(merged.get("business_days")):
            merged["avg_ad_spend"] = safe_div(merged.get("ad_spend"), merged.get("business_days"))
        if not has_value(merged.get("ad_bid")) and has_value(merged.get("ad_spend")) and has_value(merged.get("ad_visits")):
            merged["ad_bid"] = safe_div(merged.get("ad_spend"), merged.get("ad_visits"))
        if not has_value(merged.get("ad_share")) and has_value(merged.get("paid_exp")) and has_value(merged.get("exp_count")):
            merged["ad_share"] = safe_div(merged.get("paid_exp"), merged.get("exp_count"))
        if not has_value(merged.get("natural_exp")) and has_value(merged.get("exp_count")) and has_value(merged.get("paid_exp")):
            merged["natural_exp"] = max(float(merged["exp_count"]) - float(merged["paid_exp"]), 0.0)
        return merged

    def raw_previous_values(store: Store | None, scope: str) -> dict[str, Any] | None:
        if store is None:
            return prev_source_totals.get(scope)
        return prev_source_by_code.get(store.code, {}).get(scope)

    def previous_values(store: Store | None, scope: str) -> dict[str, Any]:
        found: dict[str, Any] | None = None
        if store is None:
            found = prev_comparison_totals.get(scope) or None
        else:
            found = comparison_lookup(store, scope)

        return merge_promotion_sources(raw_previous_values(store, scope), found, fallback_previous_values(store, scope))

    def fill_template_promotion_sheet() -> bool:
        if not using_template_sheet:
            return False

        def find_template_block(keyword: str) -> dict[str, int] | None:
            title_row = None
            for row in range(1, (ws.max_row or 1) + 1):
                if keyword in cell_text(ws.cell(row, 1).value):
                    title_row = row
                    break
            if title_row is None:
                return None

            metric_row = None
            for row in range(title_row + 1, min(ws.max_row or title_row, title_row + 6) + 1):
                if (
                    "推广消耗" in cell_text(ws.cell(row, 2).value)
                    and "日均推广消耗" in cell_text(ws.cell(row, 3).value)
                    and "推广营业额" in cell_text(ws.cell(row, 4).value)
                ):
                    metric_row = row
                    break
            if metric_row is None:
                return None

            data_start = metric_row + 1
            total_row = None
            for row in range(data_start, (ws.max_row or data_start) + 1):
                label = cell_text(ws.cell(row, 1).value)
                if label == "总计":
                    total_row = row
                    break
                if row > data_start and ("美团" in label or "饿了么" in label):
                    break
            if total_row is None:
                return None

            return {
                "title_row": title_row,
                "period_row": metric_row - 1,
                "metric_row": metric_row,
                "data_start": data_start,
                "total_row": total_row,
            }

        def sync_template_header_style(source_block: dict[str, int], target_block: dict[str, int], max_col: int) -> None:
            """Make a lower template block header structurally match the upper block.

            The template may carry different merged cells or header labels for 美团/饿了么.
            Keep the target block's fill color, but copy the source block's layout, labels,
            borders, fonts, alignment, and number formats.
            """
            source_rows = [source_block["period_row"], source_block["metric_row"]]
            target_rows = [target_block["period_row"], target_block["metric_row"]]
            target_fill = copy(ws.cell(target_block["metric_row"], 2).fill)
            if not target_fill or target_fill.fill_type is None:
                target_fill = PatternFill("solid", fgColor="FF00B0F0")

            for merged in list(ws.merged_cells.ranges):
                if (
                    merged.max_row >= target_rows[0]
                    and merged.min_row <= target_rows[-1]
                    and merged.max_col >= 1
                    and merged.min_col <= max_col
                ):
                    ws.unmerge_cells(str(merged))

            row_offset = target_rows[0] - source_rows[0]
            source_merges = []
            for merged in list(ws.merged_cells.ranges):
                if (
                    merged.min_row >= source_rows[0]
                    and merged.max_row <= source_rows[-1]
                    and merged.min_col >= 1
                    and merged.max_col <= max_col
                ):
                    source_merges.append(
                        (merged.min_row, merged.min_col, merged.max_row, merged.max_col)
                    )

            for src_row, dst_row in zip(source_rows, target_rows):
                ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
                for col in range(1, max_col + 1):
                    src = ws.cell(src_row, col)
                    dst = ws.cell(dst_row, col)
                    copy_cell_style(src, dst)
                    dst.fill = copy(target_fill)
                    dst.value = src.value

            for min_row, min_col, max_row, max_col_ in source_merges:
                ws.merge_cells(
                    start_row=min_row + row_offset,
                    start_column=min_col,
                    end_row=max_row + row_offset,
                    end_column=max_col_,
                )

        def ensure_block_capacity(block: dict[str, int], required_rows: int) -> None:
            # Data and total rows must never retain template merges. Openpyxl does
            # not reliably move merged ranges when rows are inserted/deleted.
            for merged in list(ws.merged_cells.ranges):
                if merged.max_row >= block["data_start"] and merged.min_row <= block["total_row"]:
                    ws.unmerge_cells(str(merged))

            capacity = block["total_row"] - block["data_start"]
            if capacity < required_rows:
                rows_to_add = required_rows - capacity
                insert_at = block["total_row"]
                template_row = max(block["data_start"], block["total_row"] - 1)
                ws.insert_rows(insert_at, rows_to_add)
                for row in range(insert_at, insert_at + rows_to_add):
                    copy_row_template(ws, template_row, row, 1 + period_width * 3)
                block["total_row"] += rows_to_add
            elif capacity > required_rows:
                rows_to_delete = capacity - required_rows
                ws.delete_rows(block["data_start"] + required_rows, rows_to_delete)
                block["total_row"] -= rows_to_delete

            # The total row is a normal row: one metric per cell, no merges.
            for merged in list(ws.merged_cells.ranges):
                if merged.min_row <= block["total_row"] <= merged.max_row:
                    ws.unmerge_cells(str(merged))

        def rebuild_template_header_merges(block: dict[str, int]) -> None:
            header_start = block["period_row"]
            header_end = block["metric_row"]
            max_col = 1 + period_width * 3
            for merged in list(ws.merged_cells.ranges):
                if (
                    merged.max_row >= header_start
                    and merged.min_row <= header_end
                    and merged.max_col >= 1
                    and merged.min_col <= max_col
                ):
                    ws.unmerge_cells(str(merged))

            ws.merge_cells(
                start_row=header_start,
                start_column=1,
                end_row=header_end,
                end_column=1,
            )
            for start_col in (2, 2 + period_width, 2 + period_width * 2):
                ws.merge_cells(
                    start_row=header_start,
                    start_column=start_col,
                    end_row=header_start,
                    end_column=start_col + period_width - 1,
                )

        def write_template_value(row: int, col: int, value: Any, number_format: str | None = None) -> None:
            cell = ws.cell(row, col)
            write(cell, value)
            if number_format:
                cell.number_format = number_format

        def write_template_formula(row: int, col: int, formula: str, number_format: str | None = None, *, force: bool = False) -> None:
            cell = ws.cell(row, col)
            if force or not (isinstance(cell.value, str) and cell.value.startswith("=")):
                cell.value = formula
            if number_format:
                cell.number_format = number_format

        def write_total_formula(row: int, col: int, formula: str, number_format: str | None = None) -> None:
            write_template_formula(row, col, formula, number_format, force=True)

        def fill_block(keyword: str, scope: str) -> bool:
            current_start_col = 2
            previous_start_col = current_start_col + period_width
            comparison_start_col = previous_start_col + period_width
            clear_end_col = 1 + period_width * 3
            block = find_template_block(keyword)
            if not block:
                return False
            ensure_block_capacity(block, len(stores))
            write_template_value(block["period_row"], current_start_col, current_label)
            write_template_value(block["period_row"], previous_start_col, previous_label)
            write_template_value(block["period_row"], comparison_start_col, "环比")
            rebuild_template_header_merges(block)

            for offset, row in enumerate(range(block["data_start"], block["total_row"])):
                store = stores[offset] if offset < len(stores) else None
                if store is None:
                    for col in range(1, clear_end_col + 1):
                        ws.cell(row, col).value = None
                    continue

                write_template_value(row, 1, store.name)
                cur_values = metric_values(metrics.get(store.code, {}).get(scope, {}), zero_fill=True)
                prev_values = previous_values(store, scope)
                for idx, (key, _label, mode, number_format) in enumerate(fields):
                    cur_col = current_start_col + idx
                    prev_col = previous_start_col + idx
                    comp_col = comparison_start_col + idx
                    cur_value = cur_values.get(key)
                    prev_value = prev_values.get(key)
                    write_template_value(row, cur_col, cur_value, number_format)
                    write_template_value(row, prev_col, prev_value, number_format)
                    if mode == "growth":
                        formula = f"=IFERROR({ws.cell(row, cur_col).coordinate}/{ws.cell(row, prev_col).coordinate}-1,0)"
                        formula_format = "0.0%"
                    else:
                        formula = f"={ws.cell(row, cur_col).coordinate}-{ws.cell(row, prev_col).coordinate}"
                        formula_format = number_format
                    write_template_formula(row, comp_col, formula, formula_format)

            total_row = block["total_row"]
            write_template_value(total_row, 1, "总计")
            total_values = metric_values(totals.get(scope, {}))
            prev_total_values = previous_values(None, scope)
            for idx, (key, _label, mode, number_format) in enumerate(fields):
                cur_col = current_start_col + idx
                prev_col = previous_start_col + idx
                comp_col = comparison_start_col + idx
                data_first = block["data_start"]
                data_last = total_row - 1
                if data_last >= data_first and key in {"ad_spend", "ad_orig", "ad_orders", "exp_count", "paid_exp", "natural_exp"}:
                    write_total_formula(total_row, cur_col, f"=SUM({ws.cell(data_first, cur_col).coordinate}:{ws.cell(data_last, cur_col).coordinate})", number_format)
                    write_total_formula(total_row, prev_col, f"=SUM({ws.cell(data_first, prev_col).coordinate}:{ws.cell(data_last, prev_col).coordinate})", number_format)
                elif key == "ad_roi":
                    write_total_formula(total_row, cur_col, f"=IFERROR({ws.cell(total_row, current_start_col + 2).coordinate}/{ws.cell(total_row, current_start_col).coordinate},0)", number_format)
                    write_total_formula(total_row, prev_col, f"=IFERROR({ws.cell(total_row, previous_start_col + 2).coordinate}/{ws.cell(total_row, previous_start_col).coordinate},0)", number_format)
                elif key == "ad_share":
                    write_total_formula(total_row, cur_col, f"=IFERROR({ws.cell(total_row, current_start_col + 8).coordinate}/{ws.cell(total_row, current_start_col + 6).coordinate},0)", number_format)
                    write_total_formula(total_row, prev_col, f"=IFERROR({ws.cell(total_row, previous_start_col + 8).coordinate}/{ws.cell(total_row, previous_start_col + 6).coordinate},0)", number_format)
                else:
                    write_template_value(total_row, cur_col, total_values.get(key), number_format)
                    write_template_value(total_row, prev_col, prev_total_values.get(key), number_format)
                if mode == "growth":
                    formula = f"=IFERROR({ws.cell(total_row, cur_col).coordinate}/{ws.cell(total_row, prev_col).coordinate}-1,0)"
                    formula_format = "0.0%"
                else:
                    formula = f"={ws.cell(total_row, cur_col).coordinate}-{ws.cell(total_row, prev_col).coordinate}"
                    formula_format = number_format
                write_total_formula(total_row, comp_col, formula, formula_format)
            return True

        mt_block = find_template_block("美团")
        ele_block = find_template_block("饿了么")
        if mt_block and ele_block:
            sync_template_header_style(mt_block, ele_block, 1 + period_width * 3)
            # The lower block moves when the upper block gains or loses store
            # rows. Openpyxl moves cell values but leaves merged ranges at their
            # old coordinates, so remove those ranges before resizing and
            # rebuild them after each block reaches its final position.
            for merged in list(ws.merged_cells.ranges):
                if merged.min_row >= ele_block["period_row"]:
                    ws.unmerge_cells(str(merged))

        ok = fill_block("美团", "mt") and fill_block("饿了么", "ele")
        if ok:
            ws.sheet_view.showGridLines = False
        return ok

    if fill_template_promotion_sheet():
        return

    if using_template_sheet:
        wb.remove(ws)
        insert_index = wb.sheetnames.index("上期") if "上期" in wb.sheetnames else len(wb.sheetnames)
        ws = wb.create_sheet(PROMO_COMPARISON_SHEET, insert_index)

    thin = Side(style="thin", color="000000")
    medium = Side(style="medium", color="000000")
    yellow = PatternFill("solid", fgColor="FFFFC000")
    blue = PatternFill("solid", fgColor="FF00B0F0")
    default_font = Font(name="微软雅黑", size=11)
    bold_font = Font(name="微软雅黑", size=11, bold=True)

    widths = {
        "A": 20.8181818181818,
        "B": 9.72727272727273,
        "C": 11.9090909090909,
        "D": 13,
        "E": 11.4545454545455,
        "F": 5.81818181818182,
        "G": 11.9090909090909,
        "H": 14.0909090909091,
        "I": 13,
        "J": 13,
        "K": 13,
    }
    ws.column_dimensions["A"].width = widths["A"]
    for offset in (0, period_width, period_width * 2):
        for idx in range(1, period_width + 1):
            source_letter = get_column_letter(idx + 1)
            target_letter = get_column_letter(idx + 1 + offset)
            ws.column_dimensions[target_letter].width = widths[source_letter]

    def set_cell(row: int, col: int, value: Any, number_format: str | None = None, bold: bool = False, fill: PatternFill | None = None) -> None:
        cell = ws.cell(row, col)
        write(cell, value)
        if number_format:
            cell.number_format = number_format
        cell.font = copy(bold_font if bold else default_font)
        if isinstance(value, (int, float)) and value < 0 and number_format and "%" in number_format:
            cell.font = copy(cell.font)
            cell.font = Font(name=cell.font.name, size=cell.font.sz, bold=cell.font.bold, color="FF0000")
        if fill is not None:
            cell.fill = copy(fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def apply_block_borders(start_row: int, data_start: int, total_row: int) -> None:
        end_col = 1 + period_width * 3
        current_start_col = 2
        previous_start_col = current_start_col + period_width
        comparison_start_col = previous_start_col + period_width
        current_end_col = previous_start_col - 1
        previous_end_col = comparison_start_col - 1
        comparison_end_col = end_col
        for row in range(start_row, total_row + 1):
            for col in range(1, end_col + 1):
                left = medium if col in (1, current_start_col, previous_start_col, comparison_start_col) else thin
                right = medium if col in (1, current_end_col, previous_end_col, comparison_end_col) else thin
                top = medium if row in (start_row, data_start) else thin
                bottom = medium if row == total_row else thin
                ws.cell(row, col).border = Border(left=left, right=right, top=top, bottom=bottom)

    def render_block(title_row: int, title: str, scope: str, fill: PatternFill) -> int:
        header_row = title_row + 1
        metric_row = title_row + 2
        data_start = title_row + 3
        total_row = data_start + len(stores)
        current_start_col = 2
        previous_start_col = current_start_col + period_width
        comparison_start_col = previous_start_col + period_width
        current_end_col = previous_start_col - 1
        previous_end_col = comparison_start_col - 1
        comparison_end_col = 1 + period_width * 3

        ws.row_dimensions[title_row].height = 17.25
        ws.row_dimensions[metric_row].height = 17.25
        ws.row_dimensions[total_row].height = 17.25

        set_cell(title_row, 1, title, bold=True)
        ws.cell(title_row, 1).alignment = Alignment(vertical="center")

        ws.merge_cells(start_row=header_row, start_column=1, end_row=metric_row, end_column=1)
        ws.merge_cells(start_row=header_row, start_column=current_start_col, end_row=header_row, end_column=current_end_col)
        ws.merge_cells(start_row=header_row, start_column=previous_start_col, end_row=header_row, end_column=previous_end_col)
        ws.merge_cells(start_row=header_row, start_column=comparison_start_col, end_row=header_row, end_column=comparison_end_col)
        set_cell(header_row, 1, "门店名称", bold=True, fill=fill)
        set_cell(header_row, current_start_col, current_label, bold=True, fill=fill)
        set_cell(header_row, previous_start_col, previous_label, bold=True, fill=fill)
        set_cell(header_row, comparison_start_col, "环比", bold=True, fill=fill)
        for start_col in (current_start_col, previous_start_col, comparison_start_col):
            for idx, (_key, label, _mode, _fmt) in enumerate(fields):
                set_cell(metric_row, start_col + idx, label, bold=True, fill=fill)

        for offset, store in enumerate(stores):
            row = data_start + offset
            set_cell(row, 1, store.name)
            cur_values = metric_values(metrics.get(store.code, {}).get(scope, {}), zero_fill=True)
            prev_values = previous_values(store, scope)
            for idx, (key, _label, mode, number_format) in enumerate(fields):
                cur_value = cur_values.get(key)
                prev_value = prev_values.get(key)
                comp_value = growth(cur_value, prev_value) if mode == "growth" else diff(cur_value, prev_value)
                set_cell(row, current_start_col + idx, cur_value, number_format)
                set_cell(row, previous_start_col + idx, prev_value, number_format)
                set_cell(row, comparison_start_col + idx, comp_value, "0.0%" if mode == "growth" else number_format)

        set_cell(total_row, 1, "总计", bold=True)
        total_values = metric_values(totals.get(scope, {}))
        prev_total_values = previous_values(None, scope)
        for idx, (key, _label, mode, number_format) in enumerate(fields):
            cur_value = total_values.get(key)
            prev_value = prev_total_values.get(key)
            comp_value = growth(cur_value, prev_value) if mode == "growth" else diff(cur_value, prev_value)
            set_cell(total_row, current_start_col + idx, cur_value, number_format, bold=True)
            set_cell(total_row, previous_start_col + idx, prev_value, number_format, bold=True)
            set_cell(total_row, comparison_start_col + idx, comp_value, "0.0%" if mode == "growth" else number_format, bold=True)

        apply_block_borders(header_row, data_start, total_row)
        return total_row

    top_total = render_block(1, "美团：", "mt", yellow)
    render_block(top_total + 2, "饿了么：", "ele", blue)


def validate_output(path: Path, stores: list[Store], metrics, totals, new_packages, paid_audit) -> dict[str, Any]:
    validation: dict[str, Any] = {}
    with zipfile.ZipFile(path) as zf:
        bad = zf.testzip()
        sheets = [name for name in zf.namelist() if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")]
        validation["zip_test"] = "ok" if bad is None else f"bad:{bad}"
        validation["worksheet_xml_count"] = len(sheets)
        validation["worksheet_xml_unique"] = len(sheets) == len(set(sheets))

    wb_formula = load_workbook(path, data_only=False)
    validation["visible_sheets"] = [ws.title for ws in wb_formula.worksheets if ws.sheet_state == "visible"]
    validation["promotion_comparison_before_previous"] = (
        PROMO_COMPARISON_SHEET in wb_formula.sheetnames
        and "上期" in wb_formula.sheetnames
        and wb_formula.sheetnames.index(PROMO_COMPARISON_SHEET) < wb_formula.sheetnames.index("上期")
    )
    v2_refs = []
    for row in range(1, (wb_formula["V2"].max_row or 1) + 1):
        value = wb_formula["V2"].cell(row, 3).value
        if isinstance(value, str) and CURRENT_SHEET in value:
            v2_refs.append(row)
    validation["v2_refs_current_sheet_rows"] = v2_refs
    validation["previous_sheet_has_formulas"] = any(
        isinstance(wb_formula["上期"].cell(r, c).value, str) and wb_formula["上期"].cell(r, c).value.startswith("=")
        for r in range(1, 79)
        for c in range(1, 51)
    )
    validation["store_presence"] = {}
    expected_codes = set(s.code for s in stores)
    cur_ws = wb_formula[CURRENT_SHEET]
    v2_ws = wb_formula["V2"]
    dist_ws = wb_formula["订单距离及实付区间"]
    current_codes = set()
    for title in ("营业数据", "流量数据", "推广数据", "门店评分"):
        current_codes.update(section_store_row_maps(cur_ws, title, 3, cur_ws.max_row or 3, 2, 3)[0].keys())
    v2_codes = set()
    for title in ("业绩", "客单折扣", "流量数据", "推广数据", "门店评分"):
        v2_codes.update(section_store_row_maps(v2_ws, title, 3, v2_ws.max_row or 3, 1, 2)[0].keys())
    distance_codes = set(titled_store_row_maps(dist_ws, ["订单距离分布"], 5, 20, 2, 1)[0].keys())
    distance_codes.update(titled_store_row_maps(dist_ws, ["实付区间订单占比"], 24, 39, 2, 1)[0].keys())
    validation["store_presence"][CURRENT_SHEET] = sorted(expected_codes - current_codes)
    validation["store_presence"]["V2"] = sorted(expected_codes - v2_codes)
    validation["store_presence"]["订单距离及实付区间"] = sorted(expected_codes - distance_codes)
    current_total_row = find_section_total_row(cur_ws, "营业数据", 19)
    promo_total_row = find_section_total_row(cur_ws, "推广数据", 59)
    current_schema = period_value_schema(cur_ws)

    def schema_cell(section: str, scope: str, key: str, row: int) -> Any:
        col_idx = current_schema.get(section, {}).get(scope, {}).get(key)
        return cur_ws.cell(row, col_idx).value if col_idx else None

    package_total_row = find_label_row(wb_formula["商品销售排行-套餐"], "总计", None, 1) or 9
    validation["key_cells"] = {
        "current_total_sales": schema_cell("营业数据", "total", "sales", current_total_row),
        "current_total_orders": (
            schema_cell("营业数据", "total", "orders", current_total_row)
            or schema_cell("营业数据", "total", "orders_daily", current_total_row)
        ),
        "current_mt_ad_spend": schema_cell("推广数据", "mt", "ad_spend", promo_total_row),
        "current_ele_ad_spend": schema_cell("推广数据", "ele", "ad_spend", promo_total_row),
        "single_top_product": wb_formula["商品销售排行-单品"]["C2"].value,
        "package_total_qty": wb_formula["商品销售排行-套餐"][f"C{package_total_row}"].value,
        "complaint_total": wb_formula["用户体验-客诉"]["D17"].value,
        "delivery_mt_first": wb_formula["用户体验-配送"]["H3"].value,
        "delivery_ele_first": wb_formula["用户体验-配送"]["O3"].value,
    }
    validation["new_packages"] = new_packages
    if PROMO_COMPARISON_SHEET in wb_formula.sheetnames:
        promo_ws = wb_formula[PROMO_COMPARISON_SHEET]
        expected_names = [store.name for store in stores]
        validation["promotion_store_order_head"] = {
            "expected": expected_names[:5],
            "actual": [promo_ws.cell(row, 1).value for row in range(4, min(4 + len(expected_names), 9))],
        }
    validation["paid_audit"] = paid_audit
    wb_formula.close()
    return validation


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    stores, mt_to_code, ele_to_code = build_store_list()
    metrics, totals = compute_metrics(stores, mt_to_code, ele_to_code)
    distance = compute_distance(mt_to_code, ele_to_code)
    paid, paid_audit = compute_paid_intervals(mt_to_code, ele_to_code, stores)

    prev_wb = CachedWorkbook(load_workbook(PREVIOUS, data_only=True, read_only=True))
    prev_wb_format = load_workbook(PREVIOUS, data_only=False, read_only=True)
    single_rows, pkg_rows, prev_single_qty, prev_pkg_qty, new_packages = compute_products(prev_wb, totals["biz_days"] or PERIOD_DAYS)
    complaints, complaint_top = compute_complaints()
    mt_delivery, ele_delivery, mt_delivery_counts, ele_delivery_counts = compute_delivery(mt_to_code, ele_to_code)

    wb = load_workbook(TEMPLATE)
    ensure_current_sheet(wb)
    copy_previous_week_to_previous_sheet(wb, prev_wb, prev_wb_format)
    ensure_report_store_rows(wb, stores)
    write_main_sheet(wb, prev_wb, stores, metrics, totals)
    write_promotion_comparison_sheet_reference(wb, prev_wb, stores, mt_to_code, ele_to_code, metrics, totals)
    write_v2(wb, prev_wb, stores, metrics, totals)
    write_distance_and_paid(wb, prev_wb, distance, paid, stores)
    write_products(wb, prev_wb, single_rows, pkg_rows, prev_single_qty, prev_pkg_qty, totals["biz_days"] or PERIOD_DAYS, new_packages)
    write_complaints(wb, prev_wb, complaints, complaint_top)
    fill_delivery_values(wb, prev_wb, mt_delivery, ele_delivery, mt_delivery_counts, ele_delivery_counts, mt_to_code, ele_to_code)
    write_business_analysis(wb)
    write_email_content_sheet(wb)
    refresh_period_labels(wb)
    normalize_generated_metric_labels(wb)
    apply_total_row_bold(wb)
    apply_negative_growth_red(wb)
    apply_score_formatting(wb)

    if hasattr(wb, "calculation"):
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    output = OUT_DIR / os.environ.get("ORA_OUTPUT_NAME", f"ORA外送周报_{export_label(START, END)}.xlsx")
    wb.save(output)
    wb.close()
    prev_wb.close()
    prev_wb_format.close()

    expected_codes = set(s.code for s in stores)
    audit = {
        "output": str(output),
        "period": f"{START.date()}~{END.date()}",
        "stores": [{"code": s.code, "name": s.name, "mt_id": s.mt_id, "ele_id": s.ele_id} for s in stores],
        "new_stores": [],
        "missing_source_data": {
            "美团推广": sorted(expected_codes - totals["mt_promo_codes"]),
            "饿了么推广": sorted(expected_codes - totals["ele_promo_codes"]),
            "美团订单数据_匹配美团ID": "no matched rows" if paid_audit["mt_order_matched_rows"] == 0 else paid_audit["mt_order_matched_rows"],
            "饿了么订单数据_匹配饿了么ID": paid_audit["ele_order_matched_rows"],
        },
        "business_store_days": {code: metrics[code]["biz_days"] for code in expected_codes},
        "total_business_store_days": totals["biz_days"],
        "paid_exp_source": totals["paid_exp_source"],
        "new_packages": new_packages,
    }
    audit["validation"] = validate_output(output, stores, metrics, totals, new_packages, paid_audit)
    audit_path = WORK / "ora_report_audit.json"
    audit_path.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(audit, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
