"""Inspect .xlsx/.xlsm/.xltx/.csv/.tsv/.xls spreadsheets safely with summary, unmerge-fill, and resilient fallbacks."""

from __future__ import annotations

import argparse
from contextlib import redirect_stdout
import csv
import datetime
from html.parser import HTMLParser
import io
import json
import math
from pathlib import Path
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from office.runtime import check_runtime
from xlsx_delivery import (
    EXCEL_SUFFIXES,
    TABULAR_SUFFIXES,
    host_desktop_path_hint,
    inspect_ooxml_features,
    normalize_punctuation_name,
    resolve_task_input_path,
)

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
UNSUPPORTED_WPS_SUFFIXES = {".wps", ".et", ".ett"}
CSV_ENCODINGS = ("utf-8-sig", "gb18030", "gbk")
_MAX_DEFAULT_SLICE_COLS = 200
_CELL_COORD_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False) + "\n")
    return exit_code


def _format_cell_value(value: object, max_cell_len: int) -> object:
    if value is None:
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return None if (math.isnan(value) or math.isinf(value)) else value
    if hasattr(value, "text"):
        txt = value.text
        text = txt if isinstance(txt, str) else ("" if txt is None else str(txt))
    else:
        text = str(value)
    if max_cell_len > 0 and len(text) > max_cell_len:
        return text[:max_cell_len] + "..."
    return text


def _trim_preview_values(vals: list[object]) -> list[object]:
    end = len(vals)
    while end > 0 and (vals[end - 1] is None or (isinstance(vals[end - 1], str) and vals[end - 1].strip() == "")):
        end -= 1
    return vals[:end]


def _col_to_index(col_str: str) -> int:
    idx = 0
    for ch in col_str.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _index_to_col(idx: int) -> str:
    letters: list[str] = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def _parse_rows_spec(rows_spec: str, max_row: int) -> tuple[int, int]:
    single = re.fullmatch(r"\s*(\d+)\s*", rows_spec)
    if single:
        r = int(single.group(1))
        if r < 1:
            raise ValueError(f"Invalid --rows bounds {rows_spec!r}; row must be >= 1")
        if max_row <= 0 or r > max_row:
            return r, r - 1
        return r, r
    match = re.fullmatch(r"\s*(\d+)\s*:\s*(\d+)\s*", rows_spec)
    if not match:
        raise ValueError(f"Invalid --rows range {rows_spec!r}; expected START:END (1-based)")
    start_r, end_r = int(match.group(1)), int(match.group(2))
    if start_r < 1 or end_r < start_r:
        raise ValueError(f"Invalid --rows bounds {rows_spec!r}; start must be >= 1 and <= end")
    if max_row <= 0 or start_r > max_row:
        return start_r, start_r - 1
    return start_r, min(end_r, max_row)


def _parse_cols_spec(cols_spec: str | None, max_col: int) -> tuple[int, int]:
    if not cols_spec:
        return (1, max_col) if max_col > 0 else (1, 0)
    parts = [p.strip().upper() for p in cols_spec.split(":")]
    if len(parts) == 1 and parts[0] and parts[0].isalpha():
        idx = _col_to_index(parts[0])
        return idx, idx
    if len(parts) == 2 and parts[0] and parts[1] and parts[0].isalpha() and parts[1].isalpha():
        start_c = _col_to_index(parts[0])
        end_c = _col_to_index(parts[1])
        if end_c < start_c:
            raise ValueError(f"Invalid --cols bounds {cols_spec!r}")
        return start_c, end_c
    raise ValueError(f"Invalid --cols range {cols_spec!r}; expected A:Z")


def _resolve_sheet_name(sheet_names: list[str], requested: str | None) -> str:
    if not sheet_names:
        raise ValueError("Workbook contains no readable worksheets")
    if requested is None:
        return sheet_names[0]
    if requested in sheet_names:
        return requested
    stripped = requested.strip()
    for name in sheet_names:
        if name.strip() == stripped:
            return name
    target_norm = normalize_punctuation_name(stripped)
    norm_matches = [name for name in sheet_names if normalize_punctuation_name(name.strip()) == target_norm]
    if len(norm_matches) == 1:
        return norm_matches[0]
    raise ValueError(f"Worksheet not found: {requested!r}; available sheets: {sheet_names}")


def _decode_text_bytes(raw: bytes) -> tuple[str, str]:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    for encoding in CSV_ENCODINGS:
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    for encoding in ("utf-16-le", "utf-16-be"):
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Failed to decode text using encodings: {', '.join((*CSV_ENCODINGS, 'utf-16'))}")


def _read_csv_rows(path: Path) -> tuple[list[list[str]], str]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    raw = path.read_bytes()
    text, encoding = _decode_text_bytes(raw)
    lines = text.splitlines()
    if path.suffix.lower() == ".xls" and lines and "\t" in lines[0]:
        delimiter = "\t"
    rows = list(csv.reader(lines, delimiter=delimiter))
    return rows, encoding


def _build_grid_summary_and_slice(
    *,
    file_name: str,
    fmt: str,
    sheet_names: list[str],
    sheets_meta: list[dict],
    mode: str,
    target_sheet: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
    extra_top: dict | None = None,
) -> dict:
    if mode == "summary":
        payload = {
            "file": file_name,
            "format": fmt,
            "sheet_names": sheet_names,
            **(extra_top or {}),
            "sheets": [
                {
                    "name": m["name"],
                    **({"sheet_type": m["sheet_type"]} if "sheet_type" in m else {}),
                    "max_row": m["max_row"],
                    "max_col": m["max_col"],
                    "merged_cells_total": len(m["merges"]),
                    "merged_cells": m["merges"][:50],
                    "has_formulas": m["formula_count"] > 0,
                    **({"formula_count": m["formula_count"]} if m.get("include_formula_count", True) else {}),
                    "preview_rows": m["preview_rows"],
                }
                for m in sheets_meta
            ],
        }
        return payload

    target_name = _resolve_sheet_name(sheet_names, target_sheet)
    meta = next(m for m in sheets_meta if m["name"] == target_name)
    if meta.get("sheet_type") == "chartsheet":
        raise ValueError(f"Sheet {target_name!r} is a chartsheet and has no cell grid")

    max_row = meta["data_max_row"] if meta.get("data_max_row") is not None else meta["max_row"]
    reported_max_col = meta["max_col"]
    data_max_col = meta.get("data_max_col", reported_max_col)
    effective_max_col = data_max_col if (cols_spec is None and reported_max_col > _MAX_DEFAULT_SLICE_COLS) else reported_max_col

    start_r, end_r = _parse_rows_spec(rows_spec, max_row)
    start_c, end_c = _parse_cols_spec(cols_spec, effective_max_col)

    cell_getter = meta["cell_getter"]
    merge_fill_map: dict[tuple[int, int], object] = {}
    if unmerge_fill:
        for r1, r2, c1, c2 in meta["merge_bounds"]:
            anchor_val = cell_getter(r1, c1)
            for rr in range(max(r1, start_r), min(r2, end_r) + 1):
                for cc in range(max(c1, start_c), min(c2, end_c) + 1):
                    merge_fill_map[(rr, cc)] = anchor_val

    if cols_spec is None and end_c > start_c and end_r >= start_r:
        slice_max_c = 1
        for r_idx in range(start_r, end_r + 1):
            for c_idx in range(end_c, 0, -1):
                raw_val = merge_fill_map[(r_idx, c_idx)] if (r_idx, c_idx) in merge_fill_map else cell_getter(r_idx, c_idx)
                if raw_val is not None and (not isinstance(raw_val, str) or raw_val != ""):
                    if c_idx > slice_max_c:
                        slice_max_c = c_idx
                    break
        for r1, r2, _c1, c2 in meta["merge_bounds"]:
            if not (r2 < start_r or r1 > end_r):
                slice_max_c = max(slice_max_c, min(c2, end_c))
        end_c = max(start_c, slice_max_c)

    col_letters = [_index_to_col(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []

    sliced_rows = []
    for r_idx in range(start_r, end_r + 1):
        cells = {}
        for c_idx, letter in zip(range(start_c, end_c + 1), col_letters):
            raw_val = merge_fill_map[(r_idx, c_idx)] if (r_idx, c_idx) in merge_fill_map else cell_getter(r_idx, c_idx)
            cells[letter] = _format_cell_value(raw_val, max_cell_len)
        sliced_rows.append({"row": r_idx, "cells": cells})

    return {
        "file": file_name,
        "format": fmt,
        "sheet": target_name,
        "sheet_max_row": max_row,
        "sheet_max_col": reported_max_col,
        "unmerge_fill": unmerge_fill,
        "rows_range": [start_r, end_r] if end_r >= start_r else [],
        "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
        "columns": col_letters,
        "rows": sliced_rows,
    }


def _inspect_csv(
    path: Path,
    *,
    mode: str,
    rows_spec: str,
    cols_spec: str | None,
    max_cell_len: int,
) -> dict:
    rows, encoding = _read_csv_rows(path)
    max_row = len(rows)
    max_col = max((len(r) for r in rows), default=0)

    if mode == "summary":
        preview = []
        for idx, r in enumerate(rows, start=1):
            if any(str(c).strip() for c in r):
                preview.append({
                    "row": idx,
                    "values": [_format_cell_value(c, max_cell_len) for c in r],
                })
                if len(preview) >= 5:
                    break
        return {
            "file": path.name,
            "format": path.suffix.lower().lstrip("."),
            "encoding": encoding,
            "sheet_names": ["Sheet1"],
            "sheets": [{
                "name": "Sheet1",
                "max_row": max_row,
                "max_col": max_col,
                "merged_cells_total": 0,
                "merged_cells": [],
                "has_formulas": False,
                "preview_rows": preview,
            }],
        }

    start_r, end_r = _parse_rows_spec(rows_spec, max_row)
    start_c, end_c = _parse_cols_spec(cols_spec, max_col)
    col_letters = [_index_to_col(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []
    sliced_rows = []
    for r_idx in range(start_r, end_r + 1):
        row_vals = rows[r_idx - 1]
        cells = {}
        for c_idx, letter in zip(range(start_c, end_c + 1), col_letters):
            raw_val = row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else None
            cells[letter] = _format_cell_value(raw_val, max_cell_len)
        sliced_rows.append({"row": r_idx, "cells": cells})
    return {
        "file": path.name,
        "format": path.suffix.lower().lstrip("."),
        "encoding": encoding,
        "sheet": "Sheet1",
        "rows_range": [start_r, end_r] if end_r >= start_r else [],
        "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
        "columns": col_letters,
        "rows": sliced_rows,
    }


class _HTMLTableParser(HTMLParser):
    """Minimal stdlib parser for HTML-disguised .xls exports with colspan/rowspan."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[tuple[str, int, int]]]] = []
        self._in_table = False
        self._in_row = False
        self._in_cell = False
        self._curr_table: list[list[tuple[str, int, int]]] = []
        self._curr_row: list[tuple[str, int, int]] = []
        self._curr_buf: list[str] = []
        self._colspan = 1
        self._rowspan = 1

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        if t == "table":
            if not self._in_table:
                self._in_table = True
                self._curr_table = []
        elif t == "tr" and self._in_table:
            self._in_row = True
            self._curr_row = []
        elif t in ("td", "th") and self._in_row:
            self._in_cell = True
            self._curr_buf = []
            try:
                self._colspan = max(1, int(attr_map.get("colspan") or 1))
            except ValueError:
                self._colspan = 1
            try:
                self._rowspan = max(1, int(attr_map.get("rowspan") or 1))
            except ValueError:
                self._rowspan = 1
        elif t == "br" and self._in_cell:
            self._curr_buf.append("\n")

    def handle_data(self, data: str) -> None:
        if self._in_cell:
            self._curr_buf.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("td", "th") and self._in_cell:
            text = re.sub(r"[ \t\r\n]+", " ", "".join(self._curr_buf)).strip()
            self._curr_row.append((text, self._rowspan, self._colspan))
            self._in_cell = False
        elif t == "tr" and self._in_row:
            if self._curr_row:
                self._curr_table.append(self._curr_row)
            self._in_row = False
        elif t == "table" and self._in_table:
            if self._curr_table:
                self.tables.append(self._curr_table)
            self._in_table = False


def _coerce_text_number(text: str) -> object:
    if not text:
        return None
    if re.fullmatch(r"-?(?:0|[1-9]\d*)", text):
        return int(text)
    if re.fullmatch(r"-?(?:0|[1-9]\d*)\.\d+", text):
        return float(text)
    return text


def _inspect_html_xls(
    path: Path,
    text: str,
    *,
    mode: str,
    sheet_name: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
) -> dict:
    parser = _HTMLTableParser()
    parser.feed(text)
    parser.close()
    if not parser.tables:
        raise ValueError(f"HTML-formatted .xls file {path.name} contains no <table> data")

    sheets_meta: list[dict] = []
    sheet_names: list[str] = []
    for idx, raw_rows in enumerate(parser.tables, start=1):
        sname = f"Table{idx}"
        sheet_names.append(sname)
        grid: dict[tuple[int, int], object] = {}
        occupied: set[tuple[int, int]] = set()
        merges: list[str] = []
        merge_bounds: list[tuple[int, int, int, int]] = []
        max_r = 0
        max_c = 0
        for r_idx, row_cells in enumerate(raw_rows, start=1):
            c_idx = 1
            for val_text, rspan, cspan in row_cells:
                while (r_idx, c_idx) in occupied:
                    c_idx += 1
                grid[(r_idx, c_idx)] = _coerce_text_number(val_text)
                if rspan > 1 or cspan > 1:
                    r2 = r_idx + rspan - 1
                    c2 = c_idx + cspan - 1
                    merge_bounds.append((r_idx, r2, c_idx, c2))
                    merges.append(f"{_index_to_col(c_idx)}{r_idx}:{_index_to_col(c2)}{r2}")
                for rr in range(r_idx, r_idx + rspan):
                    for cc in range(c_idx, c_idx + cspan):
                        occupied.add((rr, cc))
                        max_r = max(max_r, rr)
                        max_c = max(max_c, cc)
                c_idx += cspan

        preview = []
        for r_idx in range(1, max_r + 1):
            vals = _trim_preview_values([_format_cell_value(grid.get((r_idx, c_idx)), max_cell_len) for c_idx in range(1, max_c + 1)])
            if vals:
                preview.append({"row": r_idx, "values": vals})
                if len(preview) >= 5:
                    break

        sheets_meta.append({
            "name": sname,
            "max_row": max_r,
            "max_col": max_c,
            "data_max_row": max_r,
            "data_max_col": max_c,
            "merges": merges,
            "merge_bounds": merge_bounds,
            "formula_count": 0,
            "preview_rows": preview,
            "cell_getter": (lambda g: lambda r, c: g.get((r, c)))(grid),
        })

    return _build_grid_summary_and_slice(
        file_name=path.name,
        fmt="xls-html",
        sheet_names=sheet_names,
        sheets_meta=sheets_meta,
        mode=mode,
        target_sheet=sheet_name,
        rows_spec=rows_spec,
        cols_spec=cols_spec,
        unmerge_fill=unmerge_fill,
        max_cell_len=max_cell_len,
    )


def _inspect_xml2003_xls(
    path: Path,
    text: str,
    *,
    mode: str,
    sheet_name: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
) -> dict:
    root = ET.fromstring(text)
    ss_ns = "urn:schemas-microsoft-com:office:spreadsheet"
    sheets_meta: list[dict] = []
    sheet_names: list[str] = []

    for ws in root.iter():
        if ws.tag.rsplit("}", 1)[-1] != "Worksheet":
            continue
        sname = ws.get(f"{{{ss_ns}}}Name") or ws.get("Name") or f"Sheet{len(sheet_names) + 1}"
        sheet_names.append(sname)
        grid: dict[tuple[int, int], object] = {}
        merges: list[str] = []
        merge_bounds: list[tuple[int, int, int, int]] = []
        max_r = 0
        max_c = 0
        table = next((child for child in ws if child.tag.rsplit("}", 1)[-1] == "Table"), None)
        if table is not None:
            r_idx = 0
            for row_el in table:
                if row_el.tag.rsplit("}", 1)[-1] != "Row":
                    continue
                explicit_r = row_el.get(f"{{{ss_ns}}}Index") or row_el.get("Index")
                r_idx = int(explicit_r) if explicit_r else (r_idx + 1)
                c_idx = 0
                for cell_el in row_el:
                    if cell_el.tag.rsplit("}", 1)[-1] != "Cell":
                        continue
                    explicit_c = cell_el.get(f"{{{ss_ns}}}Index") or cell_el.get("Index")
                    c_idx = int(explicit_c) if explicit_c else (c_idx + 1)
                    ma = int(cell_el.get(f"{{{ss_ns}}}MergeAcross") or cell_el.get("MergeAcross") or 0)
                    md = int(cell_el.get(f"{{{ss_ns}}}MergeDown") or cell_el.get("MergeDown") or 0)
                    data_el = next((d for d in cell_el if d.tag.rsplit("}", 1)[-1] == "Data"), None)
                    val_text = "".join(data_el.itertext()) if data_el is not None else ""
                    dtype = (data_el.get(f"{{{ss_ns}}}Type") or data_el.get("Type") or "") if data_el is not None else ""
                    if dtype == "Number" and val_text:
                        try:
                            val: object = int(val_text) if re.fullmatch(r"-?\d+", val_text) else float(val_text)
                        except ValueError:
                            val = val_text
                    elif dtype == "Boolean":
                        val = val_text in ("1", "true", "True")
                    else:
                        val = val_text if val_text != "" else None
                    if val is not None:
                        grid[(r_idx, c_idx)] = val
                    if ma > 0 or md > 0:
                        r2, c2 = r_idx + md, c_idx + ma
                        merge_bounds.append((r_idx, r2, c_idx, c2))
                        merges.append(f"{_index_to_col(c_idx)}{r_idx}:{_index_to_col(c2)}{r2}")
                        max_r = max(max_r, r2)
                        max_c = max(max_c, c2)
                    max_r = max(max_r, r_idx)
                    max_c = max(max_c, c_idx)
                    c_idx += ma

        preview = []
        for r_i in range(1, max_r + 1):
            vals = _trim_preview_values([_format_cell_value(grid.get((r_i, c_i)), max_cell_len) for c_i in range(1, max_c + 1)])
            if vals:
                preview.append({"row": r_i, "values": vals})
                if len(preview) >= 5:
                    break

        sheets_meta.append({
            "name": sname,
            "max_row": max_r,
            "max_col": max_c,
            "data_max_row": max_r,
            "data_max_col": max_c,
            "merges": merges,
            "merge_bounds": merge_bounds,
            "formula_count": 0,
            "preview_rows": preview,
            "cell_getter": (lambda g: lambda r, c: g.get((r, c)))(grid),
        })

    return _build_grid_summary_and_slice(
        file_name=path.name,
        fmt="xls-xml",
        sheet_names=sheet_names,
        sheets_meta=sheets_meta,
        mode=mode,
        target_sheet=sheet_name,
        rows_spec=rows_spec,
        cols_spec=cols_spec,
        unmerge_fill=unmerge_fill,
        max_cell_len=max_cell_len,
    )


def _inspect_xls(
    path: Path,
    *,
    mode: str,
    sheet_name: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
) -> dict:
    raw = path.read_bytes()
    if not raw.startswith(CFB_SIGNATURE):
        try:
            text, _ = _decode_text_bytes(raw)
        except ValueError:
            text = ""
        head = text.lstrip()[:512].lower()
        if any(tok in head for tok in ("<html", "<!doctype", "<table", "<meta", "<thead", "<tbody")):
            return _inspect_html_xls(
                path, text, mode=mode, sheet_name=sheet_name, rows_spec=rows_spec,
                cols_spec=cols_spec, unmerge_fill=unmerge_fill, max_cell_len=max_cell_len,
            )
        if "<workbook" in head and "spreadsheet" in head:
            return _inspect_xml2003_xls(
                path, text, mode=mode, sheet_name=sheet_name, rows_spec=rows_spec,
                cols_spec=cols_spec, unmerge_fill=unmerge_fill, max_cell_len=max_cell_len,
            )
        if text:
            return _inspect_csv(path, mode=mode, rows_spec=rows_spec, cols_spec=cols_spec, max_cell_len=max_cell_len)

    try:
        xlrd = require_package("xlrd")
    except DependencyError as exc:
        raise DependencyError(
            "DEPENDENCY_ERROR: 缺少可选依赖 `xlrd`，无法直接读取旧版二进制 .xls 文件；请安装 xlrd 或先转换为 .xlsx 后再处理"
        ) from exc

    book = xlrd.open_workbook(str(path), formatting_info=False)

    def _xls_val(ws, r0: int, c0: int):
        cell = ws.cell(r0, c0)
        if cell.ctype == xlrd.XL_CELL_DATE:
            dt = xlrd.xldate_as_datetime(cell.value, book.datemode)
            return dt.strftime("%Y-%m-%d")
        if cell.ctype == xlrd.XL_CELL_EMPTY:
            return None
        if cell.ctype == xlrd.XL_CELL_BOOLEAN:
            return bool(cell.value)
        return cell.value

    sheets_meta: list[dict] = []
    sheet_names = list(book.sheet_names())
    for ws in book.sheets():
        merge_bounds = [(r1 + 1, r2, c1 + 1, c2) for (r1, r2, c1, c2) in ws.merged_cells]
        merges = [f"{_index_to_col(c1)}{r1}:{_index_to_col(c2)}{r2}" for (r1, r2, c1, c2) in merge_bounds]
        preview = []
        for r0 in range(ws.nrows):
            vals = _trim_preview_values([_format_cell_value(_xls_val(ws, r0, c0), max_cell_len) for c0 in range(ws.ncols)])
            if vals:
                preview.append({"row": r0 + 1, "values": vals})
                if len(preview) >= 5:
                    break
        sheets_meta.append({
            "name": ws.name,
            "max_row": ws.nrows,
            "max_col": ws.ncols,
            "data_max_row": ws.nrows,
            "data_max_col": ws.ncols,
            "merges": merges,
            "merge_bounds": merge_bounds,
            "formula_count": 0,
            "include_formula_count": False,
            "preview_rows": preview,
            "cell_getter": (lambda s: lambda r, c: _xls_val(s, r - 1, c - 1))(ws),
        })

    return _build_grid_summary_and_slice(
        file_name=path.name,
        fmt="xls",
        sheet_names=sheet_names,
        sheets_meta=sheets_meta,
        mode=mode,
        target_sheet=sheet_name,
        rows_spec=rows_spec,
        cols_spec=cols_spec,
        unmerge_fill=unmerge_fill,
        max_cell_len=max_cell_len,
    )


def _parse_merge_ref(ref: str) -> tuple[int, int, int, int] | None:
    parts = ref.split(":")
    if len(parts) == 1:
        m = _CELL_COORD_RE.match(parts[0].strip())
        if not m:
            return None
        r = int(m.group(2))
        c = _col_to_index(m.group(1))
        return (r, r, c, c)
    if len(parts) == 2:
        m1 = _CELL_COORD_RE.match(parts[0].strip())
        m2 = _CELL_COORD_RE.match(parts[1].strip())
        if not m1 or not m2:
            return None
        return (
            int(m1.group(2)),
            int(m2.group(2)),
            _col_to_index(m1.group(1)),
            _col_to_index(m2.group(1)),
        )
    return None


def _inspect_xlsx_xml_fallback(
    path: Path,
    features: dict,
    *,
    mode: str,
    sheet_name: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
) -> dict:
    """Stdlib OOXML parser fallback when openpyxl fails on corrupt styles/drawings/NaN cells."""
    with zipfile.ZipFile(path, "r") as zf:
        norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}

        shared_strings: list[str] = []
        if "xl/sharedstrings.xml" in norm_to_raw:
            sst_root = ET.fromstring(zf.read(norm_to_raw["xl/sharedstrings.xml"]))
            for si in sst_root:
                if si.tag.rsplit("}", 1)[-1] == "si":
                    parts: list[str] = []
                    for child in si:
                        ctag = child.tag.rsplit("}", 1)[-1]
                        if ctag == "rPh":
                            continue
                        if ctag == "t":
                            parts.append(child.text or "")
                        elif ctag == "r":
                            for sub in child:
                                if sub.tag.rsplit("}", 1)[-1] == "t":
                                    parts.append(sub.text or "")
                    shared_strings.append("".join(parts))

        rels_map: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in norm_to_raw:
            rels_root = ET.fromstring(zf.read(norm_to_raw["xl/_rels/workbook.xml.rels"]))
            for rel in rels_root:
                rid = rel.get("Id")
                tgt = (rel.get("Target") or "").replace("\\", "/").lstrip("/")
                if rid and tgt:
                    if not tgt.startswith("xl/"):
                        tgt = f"xl/{tgt}"
                    rels_map[rid] = tgt.lower()

        wb_root = ET.fromstring(zf.read(norm_to_raw["xl/workbook.xml"]))
        sheet_entries: list[tuple[str, str | None]] = []
        for elem in wb_root.iter():
            if elem.tag.rsplit("}", 1)[-1] == "sheet":
                sname = elem.get("name", "")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "id"), None)
                sheet_entries.append((sname, rels_map.get(rid or "")))

        sheets_meta: list[dict] = []
        sheet_names = [s for s, _ in sheet_entries]
        for idx, (sname, tgt_norm) in enumerate(sheet_entries, start=1):
            if not tgt_norm or tgt_norm not in norm_to_raw:
                guess = f"xl/worksheets/sheet{idx}.xml"
                tgt_norm = guess if guess in norm_to_raw else None
            if tgt_norm and "chartsheet" in tgt_norm:
                sheets_meta.append({
                    "name": sname, "sheet_type": "chartsheet", "max_row": 0, "max_col": 0,
                    "data_max_row": 0, "data_max_col": 0, "merges": [], "merge_bounds": [],
                    "formula_count": 0, "preview_rows": [], "cell_getter": lambda r, c: None,
                })
                continue

            grid: dict[tuple[int, int], object] = {}
            merges: list[str] = []
            merge_bounds: list[tuple[int, int, int, int]] = []
            formula_count = 0
            max_r = 0
            max_c = 0

            if tgt_norm and tgt_norm in norm_to_raw:
                ws_root = ET.fromstring(zf.read(norm_to_raw[tgt_norm]))
                for elem in ws_root.iter():
                    tag = elem.tag.rsplit("}", 1)[-1]
                    if tag == "mergeCell":
                        ref = elem.get("ref")
                        if ref:
                            merges.append(ref)
                            bounds = _parse_merge_ref(ref)
                            if bounds:
                                merge_bounds.append(bounds)
                                max_r = max(max_r, bounds[1])
                                max_c = max(max_c, bounds[3])
                    elif tag == "c":
                        coord = elem.get("r", "")
                        m = _CELL_COORD_RE.match(coord)
                        if not m:
                            continue
                        c_idx = _col_to_index(m.group(1))
                        r_idx = int(m.group(2))
                        ctype = elem.get("t", "")
                        f_el = None
                        v_el = None
                        is_el = None
                        for child in elem:
                            ctag = child.tag.rsplit("}", 1)[-1]
                            if ctag == "f":
                                f_el = child
                            elif ctag == "v":
                                v_el = child
                            elif ctag == "is":
                                is_el = child
                        if f_el is not None and (f_el.text or "").strip():
                            formula_count += 1
                        val: object = None
                        if ctype == "s" and v_el is not None and v_el.text is not None:
                            try:
                                val = shared_strings[int(v_el.text)]
                            except (ValueError, IndexError):
                                val = v_el.text
                        elif ctype == "inlineStr" and is_el is not None:
                            val = "".join(el.text or "" for el in is_el.iter() if el.tag.rsplit("}", 1)[-1] == "t")
                        elif ctype == "b" and v_el is not None and v_el.text is not None:
                            val = v_el.text.strip() in ("1", "true", "True")
                        elif v_el is not None and v_el.text is not None:
                            raw_txt = v_el.text.strip()
                            if ctype in ("str", "e"):
                                val = raw_txt
                            else:
                                try:
                                    num = int(raw_txt) if re.fullmatch(r"-?\d+", raw_txt) else float(raw_txt)
                                    val = None if (isinstance(num, float) and (math.isnan(num) or math.isinf(num))) else num
                                except ValueError:
                                    val = raw_txt
                        elif f_el is not None and f_el.text:
                            val = "=" + f_el.text

                        if val is not None:
                            grid[(r_idx, c_idx)] = val
                            max_r = max(max_r, r_idx)
                            max_c = max(max_c, c_idx)

            preview = []
            for r_i in range(1, max_r + 1):
                vals = _trim_preview_values([_format_cell_value(grid.get((r_i, c_i)), max_cell_len) for c_i in range(1, max_c + 1)])
                if vals:
                    preview.append({"row": r_i, "values": vals})
                    if len(preview) >= 5:
                        break

            sheets_meta.append({
                "name": sname,
                "max_row": max_r,
                "max_col": max_c,
                "data_max_row": max_r,
                "data_max_col": max_c,
                "merges": merges,
                "merge_bounds": merge_bounds,
                "formula_count": formula_count,
                "preview_rows": preview,
                "cell_getter": (lambda g: lambda r, c: g.get((r, c)))(grid),
            })

    return _build_grid_summary_and_slice(
        file_name=path.name,
        fmt=path.suffix.lower().lstrip("."),
        sheet_names=sheet_names,
        sheets_meta=sheets_meta,
        mode=mode,
        target_sheet=sheet_name,
        rows_spec=rows_spec,
        cols_spec=cols_spec,
        unmerge_fill=unmerge_fill,
        max_cell_len=max_cell_len,
        extra_top={
            "has_drawings_shapes": features["has_drawings_shapes"],
            "has_slicers": features["has_slicers"],
        },
    )


_ZIP_MERGE_RE = re.compile(rb'<(?:\w+:)?mergeCell\b[^>]*\bref="([^"]+)"')
_ZIP_DIM_RE = re.compile(rb'<(?:\w+:)?dimension\b[^>]*\bref="([^"]+)"')
_ZIP_FORMULA_RE = re.compile(rb'<(?:\w+:)?f[\s/>]')


def _scan_xlsx_zip_sheets(path: Path) -> dict[str, dict]:
    """Read merge ranges, dimensions, and formula counts directly from .xlsx worksheet XML."""
    info_map: dict[str, dict] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
            rels_map: dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in norm_to_raw:
                rels_root = ET.fromstring(zf.read(norm_to_raw["xl/_rels/workbook.xml.rels"]))
                for rel in rels_root:
                    rid = rel.get("Id")
                    tgt = (rel.get("Target") or "").replace("\\", "/").lstrip("/")
                    if rid and tgt:
                        if not tgt.startswith("xl/"):
                            tgt = f"xl/{tgt}"
                        rels_map[rid] = tgt.lower()
            if "xl/workbook.xml" not in norm_to_raw:
                return info_map
            wb_root = ET.fromstring(zf.read(norm_to_raw["xl/workbook.xml"]))
            idx = 0
            for elem in wb_root.iter():
                if elem.tag.rsplit("}", 1)[-1] != "sheet":
                    continue
                idx += 1
                sname = elem.get("name", "")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "id"), None)
                tgt_norm = rels_map.get(rid or "")
                if not tgt_norm or tgt_norm not in norm_to_raw:
                    guess = f"xl/worksheets/sheet{idx}.xml"
                    tgt_norm = guess if guess in norm_to_raw else None
                is_chart = bool(tgt_norm and "chartsheet" in tgt_norm)
                merges: list[str] = []
                merge_bounds: list[tuple[int, int, int, int]] = []
                formula_count = 0
                dim_max_row = 0
                dim_max_col = 0
                if not is_chart and tgt_norm and tgt_norm in norm_to_raw:
                    raw_xml = zf.read(norm_to_raw[tgt_norm])
                    for m in _ZIP_MERGE_RE.findall(raw_xml):
                        ref = m.decode("utf-8", "replace")
                        merges.append(ref)
                        b = _parse_merge_ref(ref)
                        if b:
                            merge_bounds.append(b)
                    formula_count = len(_ZIP_FORMULA_RE.findall(raw_xml))
                    dim_m = _ZIP_DIM_RE.search(raw_xml[:4096])
                    if dim_m:
                        dim_b = _parse_merge_ref(dim_m.group(1).decode("utf-8", "replace"))
                        if dim_b:
                            dim_max_row, dim_max_col = dim_b[1], dim_b[3]
                info_map[sname] = {
                    "is_chartsheet": is_chart,
                    "merges": merges,
                    "merge_bounds": merge_bounds,
                    "formula_count": formula_count,
                    "dim_max_row": dim_max_row,
                    "dim_max_col": dim_max_col,
                }
    except Exception:
        return {}
    return info_map


def _inspect_excel(
    path: Path,
    *,
    mode: str,
    sheet_name: str | None,
    rows_spec: str,
    cols_spec: str | None,
    unmerge_fill: bool,
    max_cell_len: int,
) -> dict:
    openpyxl = require_package("openpyxl")
    features = inspect_ooxml_features(path)
    zip_sheet_info = _scan_xlsx_zip_sheets(path) if path.suffix.lower() in EXCEL_SUFFIXES else {}

    wb_f = None
    wb_v = None
    try:
        wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
        wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        if wb_f is not None:
            wb_f.close()
        if wb_v is not None:
            wb_v.close()
        return _inspect_xlsx_xml_fallback(
            path,
            features,
            mode=mode,
            sheet_name=sheet_name,
            rows_spec=rows_spec,
            cols_spec=cols_spec,
            unmerge_fill=unmerge_fill,
            max_cell_len=max_cell_len,
        )

    try:
        def _is_worksheet(ws) -> bool:
            return hasattr(ws, "iter_rows")

        def _stream_grid(sname: str, min_r: int, max_r: int, max_c: int) -> dict[tuple[int, int], object]:
            grid: dict[tuple[int, int], object] = {}
            if max_r < min_r or max_c < 1 or sname not in wb_f.sheetnames:
                return grid
            ws_f = wb_f[sname]
            if not _is_worksheet(ws_f):
                return grid
            ws_v = wb_v[sname] if sname in wb_v.sheetnames else None
            if ws_v is not None and hasattr(ws_v, "iter_rows"):
                for r_idx, row_vals in enumerate(
                    ws_v.iter_rows(min_row=min_r, max_row=max_r, min_col=1, max_col=max_c, values_only=True),
                    start=min_r,
                ):
                    for c_idx, val in enumerate(row_vals, start=1):
                        if val is not None:
                            grid[(r_idx, c_idx)] = val
            for r_idx, row_vals in enumerate(
                ws_f.iter_rows(min_row=min_r, max_row=max_r, min_col=1, max_col=max_c, values_only=True),
                start=min_r,
            ):
                for c_idx, fval in enumerate(row_vals, start=1):
                    if (r_idx, c_idx) not in grid and fval is not None:
                        grid[(r_idx, c_idx)] = fval
            return grid

        def _make_meta(sname: str, *, need_preview: bool) -> dict:
            ws_f = wb_f[sname]
            zmeta = zip_sheet_info.get(sname, {})
            if not _is_worksheet(ws_f) or zmeta.get("is_chartsheet"):
                return {
                    "name": sname,
                    "sheet_type": "chartsheet",
                    "max_row": 0,
                    "max_col": 0,
                    "data_max_row": 0,
                    "data_max_col": 0,
                    "merges": [],
                    "merge_bounds": [],
                    "formula_count": 0,
                    "preview_rows": [],
                    "cell_getter": lambda r, c: None,
                }

            max_row = ws_f.max_row or zmeta.get("dim_max_row") or 0
            max_col = ws_f.max_column or zmeta.get("dim_max_col") or 0
            if (max_row == 0 or max_col == 0) and hasattr(ws_f, "calculate_dimension"):
                try:
                    ws_f.calculate_dimension(force=True)
                except Exception:
                    pass
                max_row = ws_f.max_row or max_row or 0
                max_col = ws_f.max_column or max_col or 0

            merges = list(zmeta.get("merges") or [])
            merge_bounds = list(zmeta.get("merge_bounds") or [])
            for (_, r2, _, c2) in merge_bounds:
                max_row = max(max_row, r2)
                max_col = max(max_col, c2)
            formula_count = int(zmeta.get("formula_count") or 0)

            if need_preview:
                scan_max_col = min(max_col or _MAX_DEFAULT_SLICE_COLS, _MAX_DEFAULT_SLICE_COLS)
                scan_max_row = min(max_row, 80) if max_row > 0 else 80
                preview_grid = _stream_grid(sname, 1, scan_max_row, scan_max_col)
                data_max_col = 0
                preview: list[dict] = []
                for r_idx in range(1, scan_max_row + 1):
                    row_non_empty = [
                        _format_cell_value(preview_grid.get((r_idx, c_idx)), max_cell_len)
                        for c_idx in range(1, scan_max_col + 1)
                    ]
                    vals = _trim_preview_values(row_non_empty)
                    if vals:
                        data_max_col = max(data_max_col, len(vals))
                        preview.append({"row": r_idx, "values": vals})
                        if len(preview) >= 5:
                            break
                return {
                    "name": sname,
                    "max_row": max_row,
                    "max_col": max_col,
                    "data_max_row": max_row,
                    "data_max_col": data_max_col if data_max_col > 0 else max_col,
                    "merges": merges,
                    "merge_bounds": merge_bounds,
                    "formula_count": formula_count,
                    "preview_rows": preview,
                    "cell_getter": lambda r, c: None,
                }

            # Slice mode: stream ONLY requested row window & column ceiling
            req_r_start, req_r_end = _parse_rows_spec(rows_spec, max_row)
            eff_max_c = min(max_col, _MAX_DEFAULT_SLICE_COLS) if (cols_spec is None and max_col > _MAX_DEFAULT_SLICE_COLS) else max_col
            _, req_c_end = _parse_cols_spec(cols_spec, eff_max_c)
            stream_max_r = max(req_r_end, 1)
            stream_max_c = max(req_c_end, 1)

            slice_grid = _stream_grid(sname, 1, stream_max_r, stream_max_c) if stream_max_r >= req_r_start else {}
            # Include merge anchors that start above req_r_start when unmerge_fill=True
            merge_extra: dict[tuple[int, int], object] = {}
            if unmerge_fill and merge_bounds:
                for (r1, r2, c1, c2) in merge_bounds:
                    if not (r2 < req_r_start or r1 > req_r_end):
                        if (r1, c1) in slice_grid:
                            merge_extra[(r1, c1)] = slice_grid[(r1, c1)]

            def _cell_getter(r: int, c: int, _sg=slice_grid, _me=merge_extra):
                if (r, c) in _sg:
                    return _sg[(r, c)]
                return _me.get((r, c))

            data_max_col = max((c for (_r, c) in slice_grid), default=0)
            if data_max_col == 0:
                data_max_col = max_col

            return {
                "name": sname,
                "max_row": max_row,
                "max_col": max_col,
                "data_max_row": max_row,
                "data_max_col": data_max_col,
                "merges": merges,
                "merge_bounds": merge_bounds,
                "formula_count": formula_count,
                "preview_rows": [],
                "cell_getter": _cell_getter,
            }

        sheet_names = list(wb_f.sheetnames)
        if mode == "summary":
            sheets_meta = [_make_meta(sname, need_preview=True) for sname in sheet_names]
        else:
            target_name = _resolve_sheet_name(sheet_names, sheet_name)
            sheets_meta = [_make_meta(target_name, need_preview=False)]

        return _build_grid_summary_and_slice(
            file_name=path.name,
            fmt=path.suffix.lower().lstrip("."),
            sheet_names=sheet_names,
            sheets_meta=sheets_meta,
            mode=mode,
            target_sheet=sheet_name,
            rows_spec=rows_spec,
            cols_spec=cols_spec,
            unmerge_fill=unmerge_fill,
            max_cell_len=max_cell_len,
            extra_top={
                "has_drawings_shapes": features["has_drawings_shapes"],
                "has_slicers": features["has_slicers"],
            },
        )
    finally:
        wb_f.close()
        wb_v.close()


def inspect_file(
    file_path: str | Path,
    *,
    mode: str = "summary",
    sheet: str | None = None,
    rows: str = "1:20",
    cols: str | None = None,
    unmerge_fill: bool = False,
    max_cell_len: int = 100,
) -> dict:
    path, resolved_file = resolve_task_input_path(file_path, "--file")
    try:
        is_file = path.is_file()
    except OSError:
        is_file = False
    if not is_file:
        raise ValueError(f"Input file not found or not a regular file: {file_path}{host_desktop_path_hint(file_path)}")
    suffix = path.suffix.lower()
    if suffix in UNSUPPORTED_WPS_SUFFIXES:
        raise ValueError(
            "不支持读取 WPS 格式：.wps 使用 wps skill，.et/.ett 使用 et skill"
        )

    if suffix == ".xls":
        result = _inspect_xls(
            path,
            mode=mode,
            sheet_name=sheet,
            rows_spec=rows,
            cols_spec=cols,
            unmerge_fill=unmerge_fill,
            max_cell_len=max_cell_len,
        )
    else:
        with path.open("rb") as fh:
            if fh.read(8) == CFB_SIGNATURE:
                raise ValueError(
                    "输入文件为 CFB 二进制容器（非原生 OOXML）；若为旧版 .xls 请使用 .xls 扩展名，若为加密文件请先解密，若为 WPS/ET 请交给对应技能处理"
                )
        if suffix in TABULAR_SUFFIXES:
            result = _inspect_csv(
                path,
                mode=mode,
                rows_spec=rows,
                cols_spec=cols,
                max_cell_len=max_cell_len,
            )
        elif suffix in EXCEL_SUFFIXES:
            result = _inspect_excel(
                path,
                mode=mode,
                sheet_name=sheet,
                rows_spec=rows,
                cols_spec=cols,
                unmerge_fill=unmerge_fill,
                max_cell_len=max_cell_len,
            )
        else:
            raise ValueError(f"Unsupported file format: {suffix}")

    if resolved_file:
        result["resolved_file"] = resolved_file
    return result


# Compatibility alias for callers writing `from inspect_xlsx import inspect_xlsx`
inspect_xlsx = inspect_file


def _parse_range_arg(range_spec: str) -> tuple[str | None, str | None, str | None]:
    """Parse A1:Z30, 'Sheet 1'!A1:Z30, or B5 into (sheet, rows_spec, cols_spec)."""
    raw = range_spec.strip()
    sheet_part: str | None = None
    ref = raw
    if "!" in raw:
        sp, ref = raw.split("!", 1)
        sp = sp.strip()
        if sp.startswith("'") and sp.endswith("'") and len(sp) >= 2:
            sp = sp[1:-1].replace("''", "'")
        sheet_part = sp or None
    ref = ref.strip().replace("$", "")
    parts = [p.strip() for p in ref.split(":")]
    if len(parts) == 1:
        m = _CELL_COORD_RE.match(parts[0])
        if m:
            col = m.group(1).upper()
            row = m.group(2)
            return sheet_part, row, col
        if parts[0].isalpha():
            return sheet_part, None, parts[0].upper()
        if parts[0].isdigit():
            return sheet_part, parts[0], None
        raise ValueError(f"Invalid --range specification: {range_spec!r}")
    if len(parts) == 2:
        m1 = _CELL_COORD_RE.match(parts[0])
        m2 = _CELL_COORD_RE.match(parts[1])
        if m1 and m2:
            c1, r1 = m1.group(1).upper(), int(m1.group(2))
            c2, r2 = m2.group(1).upper(), int(m2.group(2))
            if r2 < r1:
                raise ValueError(f"Invalid --range row bounds: {range_spec!r}")
            return sheet_part, f"{r1}:{r2}", f"{c1}:{c2}"
        if parts[0].isalpha() and parts[1].isalpha():
            return sheet_part, None, f"{parts[0].upper()}:{parts[1].upper()}"
        if parts[0].isdigit() and parts[1].isdigit():
            return sheet_part, f"{parts[0]}:{parts[1]}", None
    raise ValueError(f"Invalid --range specification: {range_spec!r}")


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file_pos", nargs="?", help="target .xlsx/.xlsm/.xltx/.csv/.tsv/.xls file path")
    parser.add_argument("--file", type=str, help="target .xlsx/.xlsm/.xltx/.csv/.tsv/.xls file path")
    parser.add_argument("--mode", choices=("summary", "slice"), default=None)
    parser.add_argument("--sheet", help="target sheet name (defaults to first sheet)")
    parser.add_argument("--rows", default=None, help="1-based inclusive row range, e.g. 1:20")
    parser.add_argument("--cols", help="column letter range, e.g. A:Z")
    parser.add_argument("--range", dest="cell_range", help="Excel range alias such as A1:Z30 (implies slice mode)")
    parser.add_argument("--max-rows", type=int, default=None, help="alias for --rows 1:N")
    parser.add_argument("--unmerge-fill", action="store_true", help="forward-fill merged cell values in slice mode")
    parser.add_argument("--max-cell-len", type=int, default=100, help="truncate single cell preview beyond N chars")
    parser.add_argument("--max-output-chars", type=int, default=20000, help="stdout JSON char limit (default: 20000; 0 = unlimited)")
    parser.add_argument("--check", action="store_true", help="run read-only runtime self-check")

    args = parser.parse_args(argv)
    if args.check:
        buf = io.StringIO()
        with redirect_stdout(buf):
            ok = check_runtime(require_openpyxl=True)
        diag_lines = [line for line in buf.getvalue().splitlines() if line.strip()]
        if not ok:
            print("check_kind=environment artifact_validation=not_run", file=sys.stderr)
            return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR", "diagnostics": diag_lines}, "message": "DEPENDENCY_ERROR: runtime environment check failed"}, 1)
        return _emit({
            "status": "ok",
            "data": {"read_check": "read-check-ok", "check_kind": "environment", "artifact_validation": "not_run", "diagnostics": diag_lines},
            "message": "read-check-ok",
        }, 0)

    target_file = args.file if args.file is not None else args.file_pos
    if not target_file:
        return _emit({"status": "error", "data": None, "message": "--file is required unless --check is passed"}, 2)

    try:
        sheet = args.sheet
        rows_spec = args.rows
        cols_spec = args.cols
        if args.cell_range:
            r_sheet, r_rows, r_cols = _parse_range_arg(args.cell_range)
            if sheet is None and r_sheet is not None:
                sheet = r_sheet
            if rows_spec is None and r_rows is not None:
                rows_spec = r_rows
            if cols_spec is None and r_cols is not None:
                cols_spec = r_cols
        if rows_spec is None and args.max_rows is not None:
            if args.max_rows < 1:
                raise ValueError("--max-rows must be >= 1")
            rows_spec = f"1:{args.max_rows}"
        mode = args.mode or (
            "slice"
            if (args.cell_range or args.rows is not None or args.cols is not None or args.max_rows is not None)
            else "summary"
        )
        if rows_spec is None:
            rows_spec = "1:20"

        data = inspect_file(
            target_file,
            mode=mode,
            sheet=sheet,
            rows=rows_spec,
            cols=cols_spec,
            unmerge_fill=args.unmerge_fill,
            max_cell_len=args.max_cell_len,
        )
        payload = {"status": "ok", "data": data, "message": "inspect ok"}
        if args.max_output_chars and args.max_output_chars > 0:
            encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
            if len(encoded) > args.max_output_chars and mode == "summary":
                for merge_cap, prev_cap, col_cap, str_cap in ((10, 4, 20, 40), (3, 2, 12, 24), (0, 1, 8, 20)):
                    for sheet_entry in data.get("sheets", []):
                        if isinstance(sheet_entry.get("merged_cells"), list):
                            sheet_entry["merged_cells"] = sheet_entry["merged_cells"][:merge_cap]
                        if isinstance(sheet_entry.get("preview_rows"), list):
                            trimmed_prev = []
                            for pr in sheet_entry["preview_rows"][:prev_cap]:
                                vals = [
                                    (v[:str_cap] + "...") if isinstance(v, str) and len(v) > str_cap else v
                                    for v in pr.get("values", [])[:col_cap]
                                ]
                                trimmed_prev.append({"row": pr.get("row"), "values": vals})
                            sheet_entry["preview_rows"] = trimmed_prev
                    data["summary_compacted"] = True
                    encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
                    if len(encoded) <= args.max_output_chars:
                        break
            if len(encoded) > args.max_output_chars:
                dim_hint = (
                    f" (sheet={data.get('sheet')!r} size={data.get('sheet_max_row')}x{data.get('sheet_max_col')})"
                    if mode == "slice"
                    else ""
                )
                raise ValueError(
                    f"Output ({len(encoded)} chars) exceeds --max-output-chars={args.max_output_chars}{dim_hint}; "
                    "narrow --rows 1:15 --cols A:N, use --mode summary, or process full tables via run_py.py"
                )
        return _emit(payload, 0)
    except DependencyError as exc:
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
