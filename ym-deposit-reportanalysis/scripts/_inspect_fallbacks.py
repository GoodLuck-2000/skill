"""Grid formatting, CSV/TSV, HTML-.xls, XML2003-.xls, and legacy .xls inspection helpers."""

from __future__ import annotations

import csv
from dataclasses import dataclass
import datetime
from functools import partial
from html.parser import HTMLParser
import math
from pathlib import Path
import re
from xml.etree import ElementTree as ET

from _biff_compat import BiffEncryptedError, read_cfb_biff_auto
from _bootstrap import DependencyError, require_package
from artifact_files import normalize_punctuation_name

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
CSV_ENCODINGS = ("utf-8-sig", "gb18030", "gbk")
MAX_DEFAULT_SLICE_COLS = 200
CELL_COORD_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


@dataclass(frozen=True)
class InspectQuery:
    """Normalized query configuration shared across inspect backends."""

    mode: str = "summary"
    sheet_name: str | None = None
    rows_spec: str = "1:20"
    cols_spec: str | None = None
    unmerge_fill: bool = False
    max_cell_len: int = 100


def format_cell_value(value: object, max_cell_len: int) -> object:
    """Format cell values into JSON-safe primitives with optional string truncation."""
    if value is None or isinstance(value, (bool, int)):
        return value
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.strftime("%H:%M:%S" if isinstance(value, datetime.time) else "%Y-%m-%d")
    if isinstance(value, float):
        return None if (math.isnan(value) or math.isinf(value)) else value
    if hasattr(value, "text"):
        txt = value.text
        text = txt if isinstance(txt, str) else ("" if txt is None else str(txt))
    else:
        text = str(value)
    if 0 < max_cell_len < len(text):
        return text[:max_cell_len] + "..."
    return text


def trim_preview_values(vals: list[object]) -> list[object]:
    """Strip trailing None and whitespace-only cells from a preview row."""
    end = len(vals)
    while end > 0 and (
        vals[end - 1] is None or (isinstance(vals[end - 1], str) and vals[end - 1].strip() == "")
    ):
        end -= 1
    return vals[:end]


def col_to_index(col_str: str) -> int:
    """Convert an Excel column letter sequence to a 1-based index."""
    idx = 0
    for ch in col_str.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def index_to_col(idx: int) -> str:
    """Convert a 1-based column index into Excel column letters."""
    letters: list[str] = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def parse_rows_spec(rows_spec: str, max_row: int) -> tuple[int, int]:
    """Parse --rows bounds into 1-based inclusive row indices."""
    single = re.fullmatch(r"\s*(\d+)\s*", rows_spec)
    if single:
        r = int(single.group(1))
        if r < 1:
            raise ValueError(f"Invalid --rows bounds {rows_spec!r}; row must be >= 1")
        return (r, r - 1) if (max_row <= 0 or r > max_row) else (r, r)
    match = re.fullmatch(r"\s*(\d+)\s*:\s*(\d+)\s*", rows_spec)
    if not match:
        raise ValueError(f"Invalid --rows range {rows_spec!r}; expected START:END (1-based)")
    start_r, end_r = int(match.group(1)), int(match.group(2))
    if start_r < 1 or end_r < start_r:
        raise ValueError(f"Invalid --rows bounds {rows_spec!r}; start must be >= 1 and <= end")
    if max_row <= 0 or start_r > max_row:
        return start_r, start_r - 1
    return start_r, min(end_r, max_row)


def parse_cols_spec(cols_spec: str | None, max_col: int) -> tuple[int, int]:
    """Parse --cols letter bounds into 1-based inclusive column indices."""
    if not cols_spec:
        return (1, max_col) if max_col > 0 else (1, 0)
    parts = [p.strip().upper() for p in cols_spec.split(":")]
    if len(parts) == 1 and parts[0] and parts[0].isalpha():
        idx = col_to_index(parts[0])
        return idx, idx
    if len(parts) == 2 and parts[0] and parts[1] and parts[0].isalpha() and parts[1].isalpha():
        start_c, end_c = col_to_index(parts[0]), col_to_index(parts[1])
        if end_c < start_c:
            raise ValueError(f"Invalid --cols bounds {cols_spec!r}")
        return start_c, end_c
    raise ValueError(f"Invalid --cols range {cols_spec!r}; expected A:Z")


def resolve_sheet_name(sheet_names: list[str], requested: str | None) -> str:
    """Resolve an exact, whitespace-trimmed, or punctuation-normalized worksheet name."""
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
    norm_matches = [n for n in sheet_names if normalize_punctuation_name(n.strip()) == target_norm]
    if len(norm_matches) == 1:
        return norm_matches[0]
    raise ValueError(f"Worksheet not found: {requested!r}; available sheets: {sheet_names}")


def decode_text_bytes(raw: bytes) -> tuple[str, str]:
    """Decode tabular or disguised-XLS text bytes across BOM and common Chinese encodings."""
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    for encoding in (*CSV_ENCODINGS, "utf-16-le", "utf-16-be"):
        try:
            return raw.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    raise ValueError(
        f"Failed to decode text using encodings: {', '.join((*CSV_ENCODINGS, 'utf-16'))}"
    )


def _read_csv_rows(path: Path) -> tuple[list[list[str]], str]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    text, encoding = decode_text_bytes(path.read_bytes())
    lines = text.splitlines()
    if path.suffix.lower() in {".xls", ".et", ".ett"} and lines and "\t" in lines[0]:
        delimiter = "\t"
    return list(csv.reader(lines, delimiter=delimiter)), encoding


def grid_cell_value(grid: dict[tuple[int, int], object], r: int, c: int) -> object:
    """Look up a coordinate in a sparse cell dictionary."""
    return grid.get((r, c))


def null_cell_getter(_r: int, _c: int) -> None:
    """Stub cell getter for chartsheets and summary-only metadata."""
    return None


def collect_sparse_preview_rows(
    grid: dict[tuple[int, int], object], max_cell_len: int
) -> tuple[list[dict], int]:
    """Collect up to 5 non-empty preview rows directly from sparse coordinates."""
    rows_map: dict[int, dict[int, object]] = {}
    for (r_idx, c_idx), val in grid.items():
        formatted = format_cell_value(val, max_cell_len)
        if formatted is not None and not (isinstance(formatted, str) and formatted.strip() == ""):
            rows_map.setdefault(r_idx, {})[c_idx] = formatted
    preview: list[dict] = []
    data_max_col = 0
    for r_idx in sorted(rows_map)[:5]:
        row_cols = rows_map[r_idx]
        last_col = max(row_cols)
        data_max_col = max(data_max_col, last_col)
        vals = [row_cols.get(c) for c in range(1, min(last_col, MAX_DEFAULT_SLICE_COLS) + 1)]
        preview.append({"row": r_idx, "values": trim_preview_values(vals)})
    return preview, data_max_col


def collect_preview_rows(
    max_row: int, max_col: int, getter, max_cell_len: int
) -> tuple[list[dict], int]:
    """Collect up to 5 non-empty preview rows and determine max populated column width."""
    preview: list[dict] = []
    data_max_col = 0
    for r_idx in range(1, max_row + 1):
        row_non_empty = [
            format_cell_value(getter(r_idx, c_idx), max_cell_len)
            for c_idx in range(1, max_col + 1)
        ]
        vals = trim_preview_values(row_non_empty)
        if not vals:
            continue
        data_max_col = max(data_max_col, len(vals))
        preview.append({"row": r_idx, "values": vals})
        if len(preview) >= 5:
            break
    return preview, data_max_col


_XML_DECL_RE = re.compile(r"^\s*<\?xml[^>]*\?>", re.IGNORECASE)
_ILLEGAL_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def parse_xml_bytes(raw_xml: bytes):
    """Parse XML bytes with fallback decoding across UTF-8 BOM, GB18030/GBK, and control-char cleanup."""
    try:
        return ET.fromstring(raw_xml)
    except (ET.ParseError, ValueError):
        text, _enc = decode_text_bytes(raw_xml)
        cleaned = text.lstrip("\ufeff")
        cleaned = _XML_DECL_RE.sub("", cleaned, count=1)
        cleaned = _ILLEGAL_XML_CTRL_RE.sub("", cleaned)
        return ET.fromstring(cleaned.encode("utf-8"))


def _build_grid_summary_payload(
    file_name: str, fmt: str, sheet_names: list[str], sheets_meta: list[dict], extra_top: dict | None
) -> dict:
    return {
        "file": file_name,
        "format": fmt,
        "sheet_names": sheet_names,
        **(extra_top or {}),
        "sheets": [
            {
                "name": m["name"],
                **({"sheet_type": m["sheet_type"]} if "sheet_type" in m else {}),
                **({"sheet_state": m["sheet_state"]} if m.get("sheet_state") not in (None, "visible") else {}),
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


def _fill_merge_anchor(
    fill_map: dict[tuple[int, int], object],
    bounds: tuple[int, int, int, int],
    win: tuple[int, int, int, int],
    anchor_val: object,
) -> None:
    r1, r2, c1, c2 = bounds
    start_r, end_r, start_c, end_c = win
    for rr in range(max(r1, start_r), min(r2, end_r) + 1):
        for cc in range(max(c1, start_c), min(c2, end_c) + 1):
            fill_map[(rr, cc)] = anchor_val


def _build_merge_fill_map(
    merge_bounds: list[tuple[int, int, int, int]],
    row_span: tuple[int, int],
    col_span: tuple[int, int],
    cell_getter,
) -> dict[tuple[int, int], object]:
    win = (*row_span, *col_span)
    fill_map: dict[tuple[int, int], object] = {}
    for bounds in merge_bounds:
        _fill_merge_anchor(fill_map, bounds, win, cell_getter(bounds[0], bounds[2]))
    return fill_map


def _row_last_non_empty_col(
    r_idx: int, end_c: int, merge_fill_map: dict[tuple[int, int], object], cell_getter
) -> int:
    for c_idx in range(end_c, 0, -1):
        raw_val = (
            merge_fill_map[(r_idx, c_idx)]
            if (r_idx, c_idx) in merge_fill_map
            else cell_getter(r_idx, c_idx)
        )
        if raw_val is not None and (not isinstance(raw_val, str) or raw_val != ""):
            return c_idx
    return 1


def _trim_slice_end_col(
    meta: dict,
    row_span: tuple[int, int],
    col_span: tuple[int, int],
    merge_fill_map: dict[tuple[int, int], object],
) -> int:
    start_r, end_r = row_span
    start_c, end_c = col_span
    cell_getter = meta["cell_getter"]
    slice_max_c = max(
        (
            _row_last_non_empty_col(r_idx, end_c, merge_fill_map, cell_getter)
            for r_idx in range(start_r, end_r + 1)
        ),
        default=1,
    )
    for r1, r2, _c1, c2 in meta["merge_bounds"]:
        if not (r2 < start_r or r1 > end_r):
            slice_max_c = max(slice_max_c, min(c2, end_c))
    return max(start_c, slice_max_c)


def _format_slice_rows(
    row_span: tuple[int, int],
    col_span: tuple[int, int],
    col_letters: list[str],
    val_getter,
    max_cell_len: int,
) -> list[dict]:
    start_r, end_r = row_span
    start_c, end_c = col_span
    return [
        {
            "row": r_idx,
            "cells": {
                letter: format_cell_value(val_getter(r_idx, c_idx), max_cell_len)
                for c_idx, letter in zip(range(start_c, end_c + 1), col_letters)
            },
        }
        for r_idx in range(start_r, end_r + 1)
    ]


def _build_grid_slice_payload(
    file_name: str, fmt: str, target_name: str, meta: dict, query: InspectQuery
) -> dict:
    max_row = meta["data_max_row"] if meta.get("data_max_row") is not None else meta["max_row"]
    reported_max_col = meta["max_col"]
    eff_max_col = (
        meta.get("data_max_col", reported_max_col)
        if (query.cols_spec is None and reported_max_col > MAX_DEFAULT_SLICE_COLS)
        else reported_max_col
    )
    row_span = parse_rows_spec(query.rows_spec, max_row)
    col_span = parse_cols_spec(query.cols_spec, eff_max_col)
    cell_getter = meta["cell_getter"]
    merge_fill_map = (
        _build_merge_fill_map(meta["merge_bounds"], row_span, col_span, cell_getter)
        if query.unmerge_fill
        else {}
    )
    if query.cols_spec is None and col_span[1] > col_span[0] and row_span[1] >= row_span[0]:
        col_span = (col_span[0], _trim_slice_end_col(meta, row_span, col_span, merge_fill_map))

    col_letters = (
        [index_to_col(c) for c in range(col_span[0], col_span[1] + 1)]
        if col_span[1] >= col_span[0]
        else []
    )
    sliced_rows = _format_slice_rows(
        row_span,
        col_span,
        col_letters,
        lambda r, c: merge_fill_map[(r, c)] if (r, c) in merge_fill_map else cell_getter(r, c),
        query.max_cell_len,
    )
    return {
        "file": file_name,
        "format": fmt,
        "sheet": target_name,
        "sheet_max_row": max_row,
        "sheet_max_col": reported_max_col,
        "unmerge_fill": query.unmerge_fill,
        "rows_range": [row_span[0], row_span[1]] if row_span[1] >= row_span[0] else [],
        "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
        "columns": col_letters,
        "rows": sliced_rows,
    }


def build_grid_summary_and_slice(
    wb_info: tuple[str, str, dict | None],
    sheet_names: list[str],
    sheets_meta: list[dict],
    query: InspectQuery,
) -> dict:
    """Build either summary overview or bounded row/column slice payload from grid metadata."""
    file_name, fmt, extra_top = wb_info
    if query.mode == "summary":
        return _build_grid_summary_payload(file_name, fmt, sheet_names, sheets_meta, extra_top)

    target_name = resolve_sheet_name(sheet_names, query.sheet_name)
    meta = next(m for m in sheets_meta if m["name"] == target_name)
    if meta.get("sheet_type") == "chartsheet":
        raise ValueError(f"Sheet {target_name!r} is a chartsheet and has no cell grid")
    return _build_grid_slice_payload(file_name, fmt, target_name, meta, query)


def _inspect_csv_summary(path: Path, rows: list[list[str]], encoding: str, max_cell_len: int) -> dict:
    max_col = max((len(r) for r in rows), default=0)
    preview = []
    for idx, row_vals in enumerate(rows, start=1):
        if any(str(c).strip() for c in row_vals):
            preview.append(
                {"row": idx, "values": [format_cell_value(c, max_cell_len) for c in row_vals]}
            )
            if len(preview) >= 5:
                break
    return {
        "file": path.name,
        "format": path.suffix.lower().lstrip("."),
        "encoding": encoding,
        "sheet_names": ["Sheet1"],
        "sheets": [{
            "name": "Sheet1",
            "max_row": len(rows),
            "max_col": max_col,
            "merged_cells_total": 0,
            "merged_cells": [],
            "has_formulas": False,
            "preview_rows": preview,
        }],
    }


def inspect_csv(path: Path, query: InspectQuery) -> dict:
    """Inspect a CSV/TSV (or plain-text .xls) table in summary or bounded slice mode."""
    rows, encoding = _read_csv_rows(path)
    if query.mode == "summary":
        return _inspect_csv_summary(path, rows, encoding, query.max_cell_len)

    max_col = max((len(r) for r in rows), default=0)
    start_r, end_r = parse_rows_spec(query.rows_spec, len(rows))
    start_c, end_c = parse_cols_spec(query.cols_spec, max_col)
    col_letters = [index_to_col(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []
    sliced_rows = _format_slice_rows(
        (start_r, end_r),
        (start_c, end_c),
        col_letters,
        lambda r, c: rows[r - 1][c - 1] if c - 1 < len(rows[r - 1]) else None,
        query.max_cell_len,
    )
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


@dataclass
class _HTMLParserState:
    colspan: int = 1
    rowspan: int = 1
    curr_table: list[list[tuple[str, int, int]]] | None = None
    curr_row: list[tuple[str, int, int]] | None = None
    curr_buf: list[str] | None = None


class _HTMLTableParser(HTMLParser):
    """Minimal stdlib parser for HTML-disguised .xls exports with colspan/rowspan."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[tuple[str, int, int]]]] = []
        self._state = _HTMLParserState()

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        st = self._state
        if t == "table" and st.curr_table is None:
            st.curr_table = []
        elif t == "tr" and st.curr_table is not None:
            st.curr_row = []
        elif t in ("td", "th") and st.curr_row is not None:
            st.curr_buf = []
            st.colspan = self._safe_span(attr_map.get("colspan"))
            st.rowspan = self._safe_span(attr_map.get("rowspan"))
        elif t == "br" and st.curr_buf is not None:
            st.curr_buf.append("\n")

    @staticmethod
    def _safe_span(raw: str | None) -> int:
        try:
            return max(1, int(raw or 1))
        except ValueError:
            return 1

    def handle_data(self, data: str) -> None:
        if self._state.curr_buf is not None:
            self._state.curr_buf.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        st = self._state
        if t in ("td", "th") and st.curr_buf is not None and st.curr_row is not None:
            text = re.sub(r"[ \t\r\n]+", " ", "".join(st.curr_buf)).strip()
            st.curr_row.append((text, st.rowspan, st.colspan))
            st.curr_buf = None
        elif t == "tr" and st.curr_row is not None and st.curr_table is not None:
            if st.curr_row:
                st.curr_table.append(st.curr_row)
            st.curr_row = None
        elif t == "table" and st.curr_table is not None:
            if st.curr_table:
                self.tables.append(st.curr_table)
            st.curr_table = None


def _coerce_text_number(text: str) -> object:
    if not text:
        return None
    if re.fullmatch(r"-?(?:0|[1-9]\d*)", text):
        return int(text)
    if re.fullmatch(r"-?(?:0|[1-9]\d*)\.\d+", text):
        return float(text)
    return text


def _place_html_cell(state: dict, r_idx: int, c_idx: int, cell_spec: tuple[str, int, int]) -> int:
    val_text, rspan, cspan = cell_spec
    while (r_idx, c_idx) in state["occupied"]:
        c_idx += 1
    state["grid"][(r_idx, c_idx)] = _coerce_text_number(val_text)
    if rspan > 1 or cspan > 1:
        r2, c2 = r_idx + rspan - 1, c_idx + cspan - 1
        state["merge_bounds"].append((r_idx, r2, c_idx, c2))
        state["merges"].append(f"{index_to_col(c_idx)}{r_idx}:{index_to_col(c2)}{r2}")
    for rr in range(r_idx, r_idx + rspan):
        for cc in range(c_idx, c_idx + cspan):
            state["occupied"].add((rr, cc))
            state["max_r"] = max(state["max_r"], rr)
            state["max_c"] = max(state["max_c"], cc)
    return c_idx + cspan


def _build_html_table_meta(sname: str, raw_rows: list, max_cell_len: int) -> dict:
    state: dict = {
        "grid": {}, "occupied": set(), "merges": [], "merge_bounds": [], "max_r": 0, "max_c": 0,
    }
    for r_idx, row_cells in enumerate(raw_rows, start=1):
        c_idx = 1
        for cell_spec in row_cells:
            c_idx = _place_html_cell(state, r_idx, c_idx, cell_spec)

    getter = partial(grid_cell_value, state["grid"])
    preview, data_max_col = collect_sparse_preview_rows(state["grid"], max_cell_len)
    return {
        "name": sname,
        "max_row": state["max_r"],
        "max_col": state["max_c"],
        "data_max_row": max((r for (r, _c) in state["grid"]), default=min(state["max_r"], 200)),
        "data_max_col": data_max_col or min(state["max_c"], MAX_DEFAULT_SLICE_COLS),
        "merges": state["merges"],
        "merge_bounds": state["merge_bounds"],
        "formula_count": 0,
        "preview_rows": preview,
        "cell_getter": getter,
    }


def extract_csv_sheet(path: Path) -> tuple[str, list[list[str]], str]:
    """Read CSV/TSV/TSV-xls into (sheet_name, rows, encoding) cleanly."""
    rows, encoding = _read_csv_rows(path)
    return "Sheet1", rows, encoding


def extract_html_sheets(path: Path, text: str) -> list[dict]:
    """Parse HTML <table> exports into uniform grid sheet metadata descriptors."""
    parser = _HTMLTableParser()
    parser.feed(text)
    parser.close()
    if not parser.tables:
        raise ValueError(f"HTML-formatted table file {path.name} contains no <table> data")
    return [
        {"name": f"Table{idx}", "raw_rows": raw_rows}
        for idx, raw_rows in enumerate(parser.tables, start=1)
    ]


def build_html_grid_sheets(path: Path, text: str, max_cell_len: int) -> tuple[list[str], list[dict]]:
    """Build grid summary/slice metadata from an HTML table document."""
    raw_tables = extract_html_sheets(path, text)
    sheet_names = [t["name"] for t in raw_tables]
    sheets_meta = [
        _build_html_table_meta(t["name"], t["raw_rows"], max_cell_len)
        for t in raw_tables
    ]
    return sheet_names, sheets_meta


def _inspect_html_xls(
    path: Path, text: str, query: InspectQuery, *, fmt: str = "xls-html"
) -> dict:
    sheet_names, sheets_meta = build_html_grid_sheets(path, text, query.max_cell_len)
    return build_grid_summary_and_slice((path.name, fmt, None), sheet_names, sheets_meta, query)


def _decode_xml2003_value(val_text: str, dtype: str) -> object:
    if dtype == "Number" and val_text:
        try:
            return int(val_text) if re.fullmatch(r"-?\d+", val_text) else float(val_text)
        except ValueError:
            return val_text
    if dtype == "Boolean":
        return val_text in ("1", "true", "True")
    return val_text if val_text != "" else None


def _consume_xml2003_cell(cell_el, ss_ns: str, r_idx: int, c_idx: int, state: dict) -> int:
    explicit_c = cell_el.get(f"{{{ss_ns}}}Index") or cell_el.get("Index")
    c_idx = int(explicit_c) if explicit_c else (c_idx + 1)
    ma = int(cell_el.get(f"{{{ss_ns}}}MergeAcross") or cell_el.get("MergeAcross") or 0)
    md = int(cell_el.get(f"{{{ss_ns}}}MergeDown") or cell_el.get("MergeDown") or 0)
    data_el = next((d for d in cell_el if d.tag.rsplit("}", 1)[-1] == "Data"), None)
    val_text = "".join(data_el.itertext()) if data_el is not None else ""
    dtype = (data_el.get(f"{{{ss_ns}}}Type") or data_el.get("Type") or "") if data_el is not None else ""
    val = _decode_xml2003_value(val_text, dtype)
    if val is not None:
        state["grid"][(r_idx, c_idx)] = val
    if ma > 0 or md > 0:
        r2, c2 = r_idx + md, c_idx + ma
        state["merge_bounds"].append((r_idx, r2, c_idx, c2))
        state["merges"].append(f"{index_to_col(c_idx)}{r_idx}:{index_to_col(c2)}{r2}")
        state["max_r"] = max(state["max_r"], r2)
        state["max_c"] = max(state["max_c"], c2)
    state["max_r"] = max(state["max_r"], r_idx)
    state["max_c"] = max(state["max_c"], c_idx)
    return c_idx + ma


def _parse_xml2003_worksheet(ws, sname: str, ss_ns: str, max_cell_len: int) -> dict:
    state: dict = {"grid": {}, "merges": [], "merge_bounds": [], "max_r": 0, "max_c": 0}
    table = next((child for child in ws if child.tag.rsplit("}", 1)[-1] == "Table"), None)
    r_idx = 0
    for row_el in (table if table is not None else ()):
        if row_el.tag.rsplit("}", 1)[-1] != "Row":
            continue
        explicit_r = row_el.get(f"{{{ss_ns}}}Index") or row_el.get("Index")
        r_idx = int(explicit_r) if explicit_r else (r_idx + 1)
        c_idx = 0
        for cell_el in row_el:
            if cell_el.tag.rsplit("}", 1)[-1] == "Cell":
                c_idx = _consume_xml2003_cell(cell_el, ss_ns, r_idx, c_idx, state)

    getter = partial(grid_cell_value, state["grid"])
    preview, data_max_col = collect_sparse_preview_rows(state["grid"], max_cell_len)
    return {
        "name": sname,
        "max_row": state["max_r"],
        "max_col": state["max_c"],
        "data_max_row": max((r for (r, _c) in state["grid"]), default=min(state["max_r"], 200)),
        "data_max_col": data_max_col or min(state["max_c"], MAX_DEFAULT_SLICE_COLS),
        "merges": state["merges"],
        "merge_bounds": state["merge_bounds"],
        "formula_count": 0,
        "preview_rows": preview,
        "cell_getter": getter,
    }


def build_xml2003_grid_sheets(text: str, max_cell_len: int) -> tuple[list[str], list[dict]]:
    """Parse SpreadsheetML XML 2003 text into sheet_names and grid metadata descriptors."""
    root = ET.fromstring(text)
    ss_ns = "urn:schemas-microsoft-com:office:spreadsheet"
    sheets_meta: list[dict] = []
    sheet_names: list[str] = []
    for ws in root.iter():
        if ws.tag.rsplit("}", 1)[-1] != "Worksheet":
            continue
        sname = ws.get(f"{{{ss_ns}}}Name") or ws.get("Name") or f"Sheet{len(sheet_names) + 1}"
        sheet_names.append(sname)
        sheets_meta.append(_parse_xml2003_worksheet(ws, sname, ss_ns, max_cell_len))
    return sheet_names, sheets_meta


def _inspect_xml2003_xls(
    path: Path, text: str, query: InspectQuery, *, fmt: str = "xls-xml"
) -> dict:
    sheet_names, sheets_meta = build_xml2003_grid_sheets(text, query.max_cell_len)
    return build_grid_summary_and_slice((path.name, fmt, None), sheet_names, sheets_meta, query)


def _xls_cell_val(ws, datemode: int, xlrd_mod, r: int, c: int):
    cell = ws.cell(r - 1, c - 1)
    if cell.ctype == xlrd_mod.XL_CELL_DATE:
        return xlrd_mod.xldate_as_datetime(cell.value, datemode).strftime("%Y-%m-%d")
    if cell.ctype == xlrd_mod.XL_CELL_EMPTY:
        return None
    if cell.ctype == xlrd_mod.XL_CELL_BOOLEAN:
        return bool(cell.value)
    return cell.value


def _read_xlrd_sheets_meta(book, xlrd_mod, max_cell_len: int) -> tuple[list[str], list[dict]]:
    sheets_meta: list[dict] = []
    sheet_names = list(book.sheet_names())
    for ws in book.sheets():
        merge_bounds = [(r1 + 1, r2, c1 + 1, c2) for (r1, r2, c1, c2) in ws.merged_cells]
        merges = [
            f"{index_to_col(c1)}{r1}:{index_to_col(c2)}{r2}"
            for (r1, r2, c1, c2) in merge_bounds
        ]
        getter = partial(_xls_cell_val, ws, book.datemode, xlrd_mod)
        preview, _ = collect_preview_rows(ws.nrows, ws.ncols, getter, max_cell_len)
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
            "cell_getter": getter,
        })
    return sheet_names, sheets_meta


def inspect_text_disguised_spreadsheet(
    path: Path, kind: str, text: str, query: InspectQuery, *, fmt_prefix: str = "xls"
) -> dict:
    """Inspect HTML, XML 2003, or delimited-text disguised spreadsheet content."""
    if kind == "html":
        return _inspect_html_xls(path, text, query, fmt=f"{fmt_prefix}-html")
    if kind == "xml2003":
        return _inspect_xml2003_xls(path, text, query, fmt=f"{fmt_prefix}-xml")
    payload = inspect_csv(path, query)
    payload["format"] = f"{fmt_prefix}-text"
    return payload


def grid_meta_to_rows_and_merges(meta: dict) -> dict:
    """Export an inspect grid sheet metadata dict into plain rows + merge bounds for XLSX materialization."""
    max_r, max_c = meta["max_row"], meta["max_col"]
    getter = meta["cell_getter"]
    rows = [
        [getter(r_idx, c_idx) for c_idx in range(1, max_c + 1)]
        for r_idx in range(1, max_r + 1)
    ]
    return {
        "name": meta["name"],
        "rows": rows,
        "merges": list(meta.get("merge_bounds") or []),
    }


def build_sparse_grid_sheet_meta(name: str, sheet: dict, max_cell_len: int) -> dict:
    """Build grid metadata descriptor from either a sparse BIFF dict or plain rows dict."""
    if "grid" in sheet:
        grid: dict[tuple[int, int], object] = sheet["grid"]
        merges: list[tuple[int, int, int, int]] = sheet.get("merges") or []
        data_max_r = max((r for (r, _c), v in grid.items() if v is not None), default=0)
        data_max_c = max((c for (_r, c), v in grid.items() if v is not None), default=0)
        max_r = max(data_max_r, int(sheet.get("max_row") or 0))
        max_c = max(data_max_c, int(sheet.get("max_col") or 0))
        preview, _ = collect_sparse_preview_rows(grid, max_cell_len)
        formula_count = int(sheet.get("formula_count") or 0)
        return {
            "name": name,
            **({"sheet_state": sheet["sheet_state"]} if sheet.get("sheet_state") not in (None, "visible") else {}),
            "max_row": max_r,
            "max_col": max_c,
            "data_max_row": data_max_r if data_max_r > 0 else min(max_r, 200),
            "data_max_col": data_max_c if data_max_c > 0 else min(max_c, MAX_DEFAULT_SLICE_COLS),
            "merges": [f"{index_to_col(c1)}{r1}:{index_to_col(c2)}{r2}" for (r1, r2, c1, c2) in merges],
            "merge_bounds": merges,
            "formula_count": formula_count,
            "include_formula_count": formula_count > 0,
            "preview_rows": preview,
            "cell_getter": partial(grid_cell_value, grid),
        }
    return build_plain_grid_sheet_meta(
        name,
        sheet.get("rows") or [],
        sheet.get("merges") or [],
        max_cell_len,
        formula_count=int(sheet.get("formula_count") or 0),
    )


def build_plain_grid_sheet_meta(
    name: str,
    rows: list[list[object]],
    merges: list[tuple[int, int, int, int]],
    max_cell_len: int,
    *,
    formula_count: int = 0,
) -> dict:
    """Build grid metadata descriptor from plain row lists and 1-based merge bounds."""
    max_r = len(rows)
    max_c = max((len(r) for r in rows), default=0)

    def _getter(r_idx: int, c_idx: int):
        if r_idx < 1 or r_idx > len(rows):
            return None
        row_vals = rows[r_idx - 1]
        return row_vals[c_idx - 1] if 1 <= c_idx <= len(row_vals) else None

    preview, _ = collect_preview_rows(max_r, max_c, _getter, max_cell_len)
    return {
        "name": name,
        "max_row": max_r,
        "max_col": max_c,
        "data_max_row": max_r,
        "data_max_col": max_c,
        "merges": [f"{index_to_col(c1)}{r1}:{index_to_col(c2)}{r2}" for (r1, r2, c1, c2) in merges],
        "merge_bounds": merges,
        "formula_count": formula_count,
        "include_formula_count": formula_count > 0,
        "preview_rows": preview,
        "cell_getter": _getter,
    }


def classify_text_table_bytes(raw: bytes) -> tuple[str, str] | None:
    """Detect whether raw bytes represent HTML, XML2003, or delimited text table."""
    if not raw or raw.startswith((CFB_SIGNATURE, b"PK\x03\x04", b"PK\x05\x06")):
        return None
    try:
        text, _ = decode_text_bytes(raw)
    except ValueError:
        return None
    if "\x00" in text or any(ord(ch) < 32 and ch not in ("\t", "\r", "\n") for ch in text[:1024]):
        return None
    head = text.lstrip()[:512].lower()
    kind: str | None = None
    if any(tok in head for tok in ("<html", "<!doctype", "<table", "<meta", "<thead", "<tbody")):
        kind = "html"
    elif "<workbook" in head and "spreadsheet" in head:
        kind = "xml2003"
    elif text.strip():
        kind = "text"
    return (kind, text) if kind is not None else None


def inspect_xls(path: Path, query: InspectQuery) -> dict:
    """Inspect HTML-, XML2003-, TSV-, or CFB binary .xls spreadsheets."""
    raw = path.read_bytes()
    text_kind = classify_text_table_bytes(raw)
    if text_kind is not None:
        kind, text = text_kind
        if kind == "html":
            return _inspect_html_xls(path, text, query)
        if kind == "xml2003":
            return _inspect_xml2003_xls(path, text, query)
        return inspect_csv(path, query)

    xlrd_err = None
    try:
        xlrd_mod = require_package("xlrd")
        book = xlrd_mod.open_workbook(str(path), formatting_info=False)
        sheet_names, sheets_meta = _read_xlrd_sheets_meta(book, xlrd_mod, query.max_cell_len)
        extra = (
            {"et_capabilities": {"readable": True, "editable_template": True, "template_mode": "rebuilt_xlsx", "lossy_read": True, "backend": "xlrd", "source_suffix": ".xls", "reason": "rebuilt_xlsx_from_xlrd_preserving_layout_merges_and_formats"}}
            if query.mode == "summary"
            else None
        )
        return build_grid_summary_and_slice((path.name, "xls", extra), sheet_names, sheets_meta, query)
    except Exception as exc:  # pylint: disable=broad-exception-caught
        xlrd_err = exc

    try:
        biff_res = read_cfb_biff_auto(raw)
    except BiffEncryptedError as enc_exc:
        raise ValueError(str(enc_exc)) from enc_exc
    if biff_res is not None and biff_res[0] == "biff-stdlib":
        raw_sheets = biff_res[1]
        sheet_names = [s["name"] for s in raw_sheets]
        sheets_meta = [build_sparse_grid_sheet_meta(s["name"], s, query.max_cell_len) for s in raw_sheets]
        extra = (
            {"et_capabilities": {"readable": True, "editable_template": True, "template_mode": "rebuilt_xlsx", "lossy_read": True, "backend": "biff-stdlib", "source_suffix": ".xls", "reason": "rebuilt_xlsx_from_biff-stdlib_preserving_layout_merges_and_formats"}}
            if query.mode == "summary"
            else None
        )
        return build_grid_summary_and_slice((path.name, "xls", extra), sheet_names, sheets_meta, query)
    if isinstance(xlrd_err, DependencyError):
        raise DependencyError(
            "DEPENDENCY_ERROR: 缺少可选依赖 `xlrd`，且纯 Python BIFF 解码未能读取该旧版二进制 .xls 文件；"
            "请安装 xlrd 或先转换为 .xlsx 后再处理"
        ) from xlrd_err
    raise ValueError(f"无法读取旧版二进制 .xls 文件 {path.name!r}: {xlrd_err}") from xlrd_err
