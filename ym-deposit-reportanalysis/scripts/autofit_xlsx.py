"""CJK-aware display-width autofit for Excel workbooks, preventing ##### truncation."""

from __future__ import annotations

import argparse
import datetime
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import unicodedata

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import DependencyError, bootstrap, require_package  # pylint: disable=wrong-import-position
from artifact_files import reject_windows_or_parent_path  # pylint: disable=wrong-import-position

bootstrap()

_QUOTED_OR_BRACKET_RE = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]')
_QUOTED_TEXT_RE = re.compile(r'"([^"]*)"')
_CELL_COORD_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")
_DATE_TOKENS = ("yyyy", "yy", "mm-dd", "mm/dd", "m/d", "hh:mm", "h:mm")
_CURRENCY_SYMS = ("$", "¥", "￥", "€", "£")
_AUTOFIT_BOUND_KEYS = frozenset({"min_width", "max_width", "respect_existing_wrap"})


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _pick_numeric_section(num: float, number_format: str | None) -> tuple[str, bool]:
    sections = (number_format or "General").split(";")
    if num < 0 and len(sections) >= 2:
        sec = sections[1]
        cleaned_neg = _QUOTED_OR_BRACKET_RE.sub("", sec)
        return sec, ("(" in cleaned_neg and "-" not in cleaned_neg)
    if num == 0 and len(sections) >= 3:
        return sections[2], False
    return sections[0], False


def _format_serial_date(num: float, fmt: str) -> str:
    dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=num)
    lower_fmt = fmt.lower()
    if "hh" in lower_fmt or "h:" in lower_fmt:
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    if any(ch in fmt for ch in ("年", "月", "日")):
        return dt.strftime("%Y年%m月%d日")
    return dt.strftime("%Y-%m-%d")


def _format_numeric_display(value: float, number_format: str | None) -> str:
    fmt, use_abs = _pick_numeric_section(value, number_format)
    cleaned = _QUOTED_OR_BRACKET_RE.sub("", fmt)
    literal_units = "".join(t for t in _QUOTED_TEXT_RE.findall(fmt) if t)
    if "0" not in cleaned and "#" not in cleaned:
        if 0 <= value <= 2958465 and any(tok in cleaned.lower() for tok in _DATE_TOKENS):
            return _format_serial_date(float(value), fmt)
        if literal_units:
            return literal_units
        if cleaned.strip() == "-":
            return "-"
        return str(value)

    is_pct = "%" in cleaned
    num_val = (abs(value) if use_abs else float(value)) * (100.0 if is_pct else 1.0)
    decimals = sum(1 for ch in cleaned.split(".", 1)[1] if ch in ("0", "#")) if "." in cleaned else 0
    prefix = next((sym for sym in _CURRENCY_SYMS if sym in fmt), "")
    body = f"{num_val:,.{decimals}f}" if "," in cleaned else f"{num_val:.{decimals}f}"
    sign = "+" if ("+" in cleaned.split("0", 1)[0].split("#", 1)[0] and value > 0) else ""
    pct_mark = "%" if is_pct else ""
    unit_suffix = (literal_units if literal_units != "-" else "") + (" " if "_" in fmt else "")
    rendered = f"{sign}{prefix}{body}{pct_mark}{unit_suffix}"
    return f"({rendered})" if use_abs else rendered


def format_display_text(value: object, number_format: str | None) -> str:
    """Estimate rendered cell text according to Excel number_format without rounding stored value."""
    rendered: str
    if value is None:
        rendered = ""
    elif isinstance(value, bool):
        rendered = "TRUE" if value else "FALSE"
    elif isinstance(value, (datetime.datetime, datetime.date)):
        rendered = value.strftime("%Y-%m-%d")
    elif isinstance(value, datetime.time):
        rendered = value.strftime("%H:%M:%S")
    elif isinstance(value, (int, float)):
        rendered = _format_numeric_display(float(value), number_format)
    elif hasattr(value, "text") and isinstance(value.text, str):
        rendered = value.text
    else:
        rendered = str(value)
    return rendered


def text_display_width(text: str, *, bold: bool = False) -> float:
    """Compute display width of a single line (ASCII=1.0, CJK/wide=2.1, bold*1.1)."""
    if not text:
        return 0.0
    width = 0.0
    for ch in text:
        eaw = unicodedata.east_asian_width(ch)
        width += 2.1 if (ord(ch) > 127 or eaw in ("W", "F")) else 1.0
    if bold:
        width *= 1.1
    return width


def _with_wrap_text(alignment) -> object:
    xl_alignment = require_package("openpyxl.styles", package_name="openpyxl").Alignment
    if alignment is None:
        return xl_alignment(wrap_text=True, vertical="center")
    return xl_alignment(
        horizontal=alignment.horizontal,
        vertical=alignment.vertical,
        text_rotation=alignment.text_rotation,
        wrap_text=True,
        shrink_to_fit=alignment.shrink_to_fit,
        indent=alignment.indent,
    )


def _formula_min_width(number_format: str | None, *, bold: bool = False) -> float:
    fmt = (number_format or "General").split(";")[0]
    cleaned = _QUOTED_OR_BRACKET_RE.sub("", fmt)
    if "%" in cleaned:
        base = 14.0
    elif any(tok in fmt for tok in (",", "0", "#", *_CURRENCY_SYMS)):
        base = 18.0
    elif any(tok in cleaned.lower() for tok in _DATE_TOKENS):
        base = 15.0
    else:
        base = 16.0
    return base + (2.0 if bold else 0.0)


def _cell_display_info(
    cell, cached_grid: dict[tuple[int, int], object] | None
) -> tuple[str, bool, float]:
    raw_val = cell.value
    is_bold = bool(cell.font and cell.font.bold)
    if isinstance(raw_val, str) and raw_val.startswith("="):
        display_val = cached_grid.get((cell.row, cell.column)) if cached_grid else None
        if display_val is None:
            return raw_val[:12] if len(raw_val) > 12 else raw_val, True, _formula_min_width(cell.number_format, bold=is_bold)
        return format_display_text(display_val, cell.number_format), True, _formula_min_width(cell.number_format, bold=is_bold)
    is_num_like = isinstance(raw_val, (int, float, datetime.date, datetime.time)) and not isinstance(raw_val, bool)
    return format_display_text(raw_val, cell.number_format), is_num_like, 0.0


def _auto_filter_bounds(ws, col_idx_fn) -> tuple[int, int, int] | None:
    ref = getattr(getattr(ws, "auto_filter", None), "ref", None)
    if not ref or ":" not in ref:
        return None
    left, _, right = ref.partition(":")
    m1, m2 = _CELL_COORD_RE.match(left.strip()), _CELL_COORD_RE.match(right.strip())
    if not m1 or not m2:
        return None
    return int(m1.group(2)), col_idx_fn(m1.group(1).upper()), col_idx_fn(m2.group(1).upper())


def _measure_numeric_cell(ws, cell, text: str, floor_width: float, state: dict) -> None:
    is_bold = bool(cell.font and cell.font.bold)
    font_size = float(cell.font.size) if (cell.font and cell.font.size) else 11.0
    font_scale = max(font_size / 11.0, 1.0)
    lines = text.splitlines() or [text]
    raw_needed = max(text_display_width(line, bold=is_bold) for line in lines) * 1.12 * font_scale + 5.0
    af_bounds = state["auto_filter_bounds"]
    if af_bounds and cell.row == af_bounds[0] and af_bounds[1] <= cell.column <= af_bounds[2]:
        raw_needed += 2.5
    needed = max(raw_needed, floor_width * font_scale)
    needed = min(needed, max(state["max_width"], 65.0))
    state["col_required"][cell.column] = max(state["col_required"].get(cell.column, 0.0), needed)
    del ws


def _estimate_wrap_lines(lines: list[str], usable: float, is_bold: bool, font_scale: float) -> int:
    return sum(
        max(1, math.ceil(text_display_width(ln, bold=is_bold) * font_scale / max(usable, 1.0)))
        for ln in lines
    )


def _cell_font_style(cell) -> tuple[bool, float]:
    is_bold = bool(cell.font and cell.font.bold)
    font_size = float(cell.font.size) if (cell.font and cell.font.size) else 11.0
    return is_bold, max(font_size / 11.0, 1.0)


def _measure_text_cell(ws, cell, text: str, state: dict) -> None:
    is_bold, font_scale = _cell_font_style(cell)
    lines = text.splitlines() or [text]
    needed = max(text_display_width(line, bold=is_bold) for line in lines) * font_scale + 4.0
    af_bounds = state["auto_filter_bounds"]
    if af_bounds and cell.row == af_bounds[0] and af_bounds[1] <= cell.column <= af_bounds[2]:
        needed += 2.5

    max_width = state["max_width"]
    existing_w = ws.column_dimensions[state["get_col_letter"](cell.column)].width
    has_wrap = bool(cell.alignment and cell.alignment.wrap_text)
    if state["respect_existing_wrap"] and has_wrap and existing_w is not None:
        est = _estimate_wrap_lines(lines, float(existing_w) - 4.0, is_bold, font_scale)
        if est > 1:
            state["wrapped_rows"][cell.row] = max(state["wrapped_rows"].get(cell.row, 1), est)
        return

    if needed > max_width:
        cell.alignment = _with_wrap_text(cell.alignment)
        est = _estimate_wrap_lines(lines, max_width - 4.0, is_bold, font_scale)
        state["wrapped_rows"][cell.row] = max(state["wrapped_rows"].get(cell.row, 1), est)
        needed = max_width
    elif len(lines) > 1 or has_wrap:
        cap = (
            min(max(needed - 4.0, 1.0), max_width - 4.0)
            if state["target_cols"] is None
            else max((existing_w or max_width) - 4.0, 1.0)
        )
        est = _estimate_wrap_lines(lines, cap, is_bold, font_scale)
        if est > 1:
            state["wrapped_rows"][cell.row] = max(state["wrapped_rows"].get(cell.row, 1), est)
    state["col_required"][cell.column] = max(state["col_required"].get(cell.column, 0.0), needed)


def _measure_single_cell(ws, cell, state: dict) -> None:
    c_idx, r_idx = cell.column, cell.row
    target_cols = state["target_cols"]
    if (target_cols is not None and c_idx not in target_cols) or (r_idx, c_idx) in state["horiz_anchors"]:
        return
    text, is_num_like, floor_width = _cell_display_info(cell, state["cached_grid"])
    if not text:
        return
    if is_num_like:
        _measure_numeric_cell(ws, cell, text, floor_width, state)
    else:
        _measure_text_cell(ws, cell, text, state)


def _measure_worksheet_cells(ws, state: dict) -> None:
    for row in ws.iter_rows():
        for cell in row:
            _measure_single_cell(ws, cell, state)


def _apply_column_widths(ws, state: dict) -> dict[str, float]:
    get_col_letter = state["get_col_letter"]
    min_width, cap_width = state["min_width"], max(state["max_width"], 65.0)
    all_cols = set(state["col_required"])
    if state["target_cols"] is not None:
        all_cols |= state["target_cols"]
    applied: dict[str, float] = {}
    for c_idx in sorted(all_cols):
        if c_idx not in state["col_required"]:
            continue
        letter = get_col_letter(c_idx)
        dim = ws.column_dimensions[letter]
        computed = min(max(state["col_required"][c_idx], min_width), cap_width)
        final_w = max(float(dim.width), computed) if (state["only_widen"] and dim.width is not None) else computed
        dim.width = round(final_w, 2)
        applied[letter] = dim.width
    return applied


def _widen_span(ws, span_letters: list[str], needed_total: float, state: dict, applied: dict[str, float]) -> None:
    cur_total = sum(float(ws.column_dimensions[lt].width or state["min_width"]) for lt in span_letters)
    if cur_total >= needed_total or not span_letters:
        return
    extra = (needed_total - cur_total) / len(span_letters)
    cap_w = max(state["max_width"], 65.0)
    for lt in span_letters:
        cur_w = float(ws.column_dimensions[lt].width or state["min_width"])
        ws.column_dimensions[lt].width = round(min(cap_w, cur_w + extra), 2)
        applied[lt] = ws.column_dimensions[lt].width


def _widen_merged_columns(ws, state: dict, applied: dict[str, float]) -> None:
    get_col_letter = state["get_col_letter"]
    for r_idx, c1, c2 in state["horiz_merges"]:
        if state["target_cols"] is not None and not any(c in state["target_cols"] for c in range(c1, c2 + 1)):
            continue
        cell = ws.cell(row=r_idx, column=c1)
        text, is_num_like, floor_width = _cell_display_info(cell, state["cached_grid"])
        if not text:
            continue
        raw_needed = text_display_width(text, bold=bool(cell.font and cell.font.bold)) * (1.12 if is_num_like else 1.0) + 5.0
        _widen_span(
            ws, [get_col_letter(c) for c in range(c1, c2 + 1)], max(raw_needed, floor_width), state, applied
        )


def _apply_measured_dimensions(ws, state: dict) -> dict[str, float]:
    applied = _apply_column_widths(ws, state)
    _widen_merged_columns(ws, state, applied)
    for r_idx, line_count in state["wrapped_rows"].items():
        if line_count > 1:
            needed_h = line_count * 15.0 + 6.0
            if needed_h > (ws.row_dimensions[r_idx].height or 20.0):
                ws.row_dimensions[r_idx].height = needed_h
    return applied


def autofit_worksheet(
    ws,
    *,
    cached_grid: dict[tuple[int, int], object] | None = None,
    columns: set[int] | list[int] | None = None,
    only_widen: bool = False,
    **bounds: float,
) -> dict[str, float]:
    """Adjust column widths (and row heights when wrapped) on ws; returns applied widths."""
    if not hasattr(ws, "iter_rows"):
        return {}
    extra_keys = set(bounds) - _AUTOFIT_BOUND_KEYS
    if extra_keys:
        raise TypeError(f"Unexpected keyword argument(s): {sorted(extra_keys)}")
    xl_utils = require_package("openpyxl.utils", package_name="openpyxl")
    horiz_merges = [
        (rng.min_row, rng.min_col, rng.max_col)
        for rng in ws.merged_cells.ranges
        if rng.max_col > rng.min_col
    ]
    state = {
        "cached_grid": cached_grid,
        "target_cols": set(columns) if columns is not None else None,
        "only_widen": only_widen,
        "min_width": float(bounds.get("min_width", 8.0)),
        "max_width": float(bounds.get("max_width", 50.0)),
        "respect_existing_wrap": bool(bounds.get("respect_existing_wrap", False)),
        "get_col_letter": xl_utils.get_column_letter,
        "auto_filter_bounds": _auto_filter_bounds(ws, xl_utils.column_index_from_string),
        "horiz_merges": horiz_merges,
        "horiz_anchors": {(r, c1) for r, c1, _ in horiz_merges},
        "col_required": {},
        "wrapped_rows": {},
    }
    _measure_worksheet_cells(ws, state)
    return _apply_measured_dimensions(ws, state)


def autofit_workbook(wb, *, only_widen: bool = False, **bounds: float) -> dict[str, dict[str, float]]:
    """Autofit column widths across all non-chart sheets in an open openpyxl Workbook."""
    return {
        ws.title: autofit_worksheet(ws, only_widen=only_widen, **bounds)
        for ws in getattr(wb, "worksheets", ())
    }


def _extract_cached_grid(wb_val, sheet_name: str) -> dict[tuple[int, int], object]:
    ws_val = wb_val[sheet_name]
    if not hasattr(ws_val, "iter_rows"):
        return {}
    cached_grid: dict[tuple[int, int], object] = {}
    for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            if val is not None:
                cached_grid[(r_idx, c_idx)] = val
    return cached_grid


def _open_autofit_pair(path: Path, suffix: str):
    openpyxl = require_package("openpyxl")
    keep_vba = suffix == ".xlsm"
    try:
        wb = openpyxl.load_workbook(path, data_only=False, keep_vba=keep_vba, rich_text=True)
    except TypeError:
        wb = openpyxl.load_workbook(path, data_only=False, keep_vba=keep_vba)
    return wb, openpyxl.load_workbook(path, data_only=True, read_only=True)


def _atomic_save_autofit_wb(wb, path: Path, suffix: str) -> None:
    fd, tmp_name = tempfile.mkstemp(prefix=".autofit-", suffix=suffix, dir=str(path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, path)
    except BaseException:
        if tmp_path.exists():
            tmp_path.unlink()
        raise


def autofit_workbook_file(
    file_path: str | Path,
    *,
    sheet_name: str | None = None,
    only_widen: bool = False,
    respect_existing_wrap: bool = False,
) -> dict:
    """Load an existing workbook, autofit column widths, and save atomically."""
    path = Path(file_path)
    if not path.is_file():
        raise ValueError(f"Workbook file not found: {file_path}")
    suffix = path.suffix.lower()
    wb, wb_val = _open_autofit_pair(path, suffix)
    results: dict[str, dict[str, float]] = {}
    try:
        targets = [sheet_name] if sheet_name else list(wb.sheetnames)
        if sheet_name and sheet_name not in wb.sheetnames:
            raise ValueError(f"Worksheet not found: {sheet_name!r}")
        for sname in targets:
            results[sname] = autofit_worksheet(
                wb[sname],
                cached_grid=_extract_cached_grid(wb_val, sname),
                only_widen=only_widen,
                respect_existing_wrap=respect_existing_wrap,
            )
        wb_val.close()
        _atomic_save_autofit_wb(wb, path, suffix)
    finally:
        wb.close()
        try:
            wb_val.close()
        except OSError:
            pass
    return {"file": path.name, "sheets": results}


def main(argv=None) -> int:
    """CLI entrypoint for standalone workbook autofit."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, required=True, help="target .xlsx/.xlsm/.xltx file")
    parser.add_argument("--sheet", help="optional sheet name (defaults to all sheets)")
    args = parser.parse_args(argv)
    try:
        reject_windows_or_parent_path(args.file, "--file")
        data = autofit_workbook_file(args.file, sheet_name=args.sheet)
        return _emit({"status": "ok", "data": data, "message": "autofit complete"}, 0)
    except DependencyError as exc:
        print(f"autofit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except (OSError, ValueError, TypeError, KeyError, RuntimeError) as exc:
        print(f"autofit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
