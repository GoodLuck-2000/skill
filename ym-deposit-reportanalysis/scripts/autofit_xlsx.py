"""CJK-aware display-width autofit for Excel workbooks, preventing ##### truncation."""

from __future__ import annotations

import argparse
from copy import copy as copy_obj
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
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from xlsx_delivery import reject_windows_or_parent_path

_QUOTED_OR_BRACKET_RE = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]')


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def format_display_text(value: object, number_format: str | None) -> str:
    """Estimate rendered cell text according to Excel number_format without rounding stored value."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, (int, float)):
        fmt = (number_format or "General").split(";")[0]
        cleaned = _QUOTED_OR_BRACKET_RE.sub("", fmt)
        if fmt == "General" or ("0" not in cleaned and "#" not in cleaned):
            return str(value)
        num = float(value)
        is_pct = "%" in cleaned
        if is_pct:
            num *= 100.0
        decimals = 0
        if "." in cleaned:
            frac_part = cleaned.split(".", 1)[1]
            decimals = sum(1 for ch in frac_part if ch in ("0", "#"))
        use_comma = "," in cleaned
        prefix = ""
        for sym in ("$", "¥", "￥", "€", "£"):
            if sym in fmt:
                prefix = sym
                break
        if use_comma:
            rendered = f"{num:,.{decimals}f}"
        else:
            rendered = f"{num:.{decimals}f}"
        if is_pct:
            rendered += "%"
        return prefix + rendered
    if hasattr(value, "text") and isinstance(value.text, str):
        return value.text
    return str(value)


def text_display_width(text: str, *, bold: bool = False) -> float:
    """Compute display width of a single line (ASCII=1.0, CJK/wide=2.1, bold*1.1)."""
    if not text:
        return 0.0
    width = 0.0
    for ch in text:
        eaw = unicodedata.east_asian_width(ch)
        if ord(ch) > 127 or eaw in ("W", "F"):
            width += 2.1
        else:
            width += 1.0
    if bold:
        width *= 1.1
    return width


def _with_wrap_text(alignment) -> object:
    Alignment = require_package("openpyxl.styles", package_name="openpyxl").Alignment

    if alignment is None:
        return Alignment(wrap_text=True, vertical="center")
    return Alignment(
        horizontal=alignment.horizontal,
        vertical=alignment.vertical,
        text_rotation=alignment.text_rotation,
        wrap_text=True,
        shrink_to_fit=alignment.shrink_to_fit,
        indent=alignment.indent,
    )


def autofit_worksheet(
    ws,
    *,
    cached_grid: dict[tuple[int, int], object] | None = None,
    columns: set[int] | list[int] | None = None,
    only_widen: bool = False,
    min_width: float = 8.0,
    max_width: float = 50.0,
) -> dict[str, float]:
    """Adjust column widths (and row heights when wrapped) on ws; returns applied widths."""
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    target_cols = set(columns) if columns is not None else None

    # Track horizontal merged ranges (e.g., full-width titles) so they don't bloat col A alone.
    horiz_merges: list[tuple[int, int, int]] = []
    horiz_merge_anchors: set[tuple[int, int]] = set()
    for rng in ws.merged_cells.ranges:
        if rng.max_col > rng.min_col:
            horiz_merges.append((rng.min_row, rng.min_col, rng.max_col))
            horiz_merge_anchors.add((rng.min_row, rng.min_col))

    col_required: dict[int, float] = {}
    wrapped_rows: dict[int, int] = {}

    for row in ws.iter_rows():
        for cell in row:
            c_idx = cell.column
            r_idx = cell.row
            if target_cols is not None and c_idx not in target_cols:
                continue
            if (r_idx, c_idx) in horiz_merge_anchors:
                continue

            raw_val = cell.value
            if isinstance(raw_val, str) and raw_val.startswith("="):
                display_val = cached_grid.get((r_idx, c_idx)) if cached_grid else None
                if display_val is None:
                    text = raw_val[:10] if len(raw_val) > 10 else raw_val
                else:
                    text = format_display_text(display_val, cell.number_format)
            else:
                text = format_display_text(raw_val, cell.number_format)

            if not text:
                continue

            is_bold = bool(cell.font and cell.font.bold)
            lines = text.splitlines() or [text]
            max_line_w = max(text_display_width(line, bold=is_bold) for line in lines)
            needed = max_line_w + 4.0

            if needed > max_width:
                cell.alignment = _with_wrap_text(cell.alignment)
                usable = max(max_width - 4.0, 1.0)
                est_lines = sum(max(1, math.ceil(text_display_width(ln, bold=is_bold) / usable)) for ln in lines)
                wrapped_rows[r_idx] = max(wrapped_rows.get(r_idx, 1), est_lines)
                needed = max_width
            elif len(lines) > 1 or (cell.alignment and cell.alignment.wrap_text):
                col_cap = max((ws.column_dimensions[get_column_letter(c_idx)].width or max_width) - 4.0, 1.0)
                effective_cap = min(max(needed - 4.0, 1.0), max_width - 4.0) if target_cols is None else col_cap
                est_lines = sum(max(1, math.ceil(text_display_width(ln, bold=is_bold) / max(effective_cap, 1.0))) for ln in lines)
                if est_lines > 1:
                    wrapped_rows[r_idx] = max(wrapped_rows.get(r_idx, 1), est_lines)

            col_required[c_idx] = max(col_required.get(c_idx, 0.0), needed)

    applied: dict[str, float] = {}
    all_cols = set(col_required)
    if target_cols is not None:
        all_cols |= target_cols

    for c_idx in sorted(all_cols):
        letter = get_column_letter(c_idx)
        dim = ws.column_dimensions[letter]
        computed = min(max(col_required.get(c_idx, min_width), min_width), max_width)
        if only_widen and dim.width is not None:
            final_w = min(max(float(dim.width), computed), max_width)
        else:
            final_w = computed
        dim.width = round(final_w, 2)
        applied[letter] = dim.width

    # Ensure horizontally merged title cells still fit across the sum of their spanned columns.
    for r_idx, c1, c2 in horiz_merges:
        if target_cols is not None and not any(c in target_cols for c in range(c1, c2 + 1)):
            continue
        cell = ws.cell(row=r_idx, column=c1)
        text = format_display_text(cell.value, cell.number_format)
        if not text:
            continue
        is_bold = bool(cell.font and cell.font.bold)
        needed_total = text_display_width(text, bold=is_bold) + 4.0
        span_letters = [get_column_letter(c) for c in range(c1, c2 + 1)]
        current_total = sum(float(ws.column_dimensions[lt].width or min_width) for lt in span_letters)
        if current_total < needed_total and span_letters:
            extra = (needed_total - current_total) / len(span_letters)
            for lt in span_letters:
                new_w = min(max_width, float(ws.column_dimensions[lt].width or min_width) + extra)
                ws.column_dimensions[lt].width = round(new_w, 2)
                applied[lt] = ws.column_dimensions[lt].width

    for r_idx, line_count in wrapped_rows.items():
        if line_count > 1:
            existing_h = ws.row_dimensions[r_idx].height or 20.0
            needed_h = line_count * 15.0 + 6.0
            if needed_h > existing_h:
                ws.row_dimensions[r_idx].height = needed_h

    return applied


def autofit_workbook_file(file_path: str | Path, *, sheet_name: str | None = None) -> dict:
    """Load an existing workbook, autofit column widths, and save atomically."""
    openpyxl = require_package("openpyxl")

    path = Path(file_path)
    if not path.is_file():
        raise ValueError(f"Workbook file not found: {file_path}")

    suffix = path.suffix.lower()
    try:
        wb = openpyxl.load_workbook(path, data_only=False, keep_vba=(suffix == ".xlsm"), rich_text=True)
    except TypeError:
        wb = openpyxl.load_workbook(path, data_only=False, keep_vba=(suffix == ".xlsm"))
    wb_val = openpyxl.load_workbook(path, data_only=True, read_only=True)
    results: dict[str, dict[str, float]] = {}
    try:
        targets = [sheet_name] if sheet_name else list(wb.sheetnames)
        if sheet_name and sheet_name not in wb.sheetnames:
            raise ValueError(f"Worksheet not found: {sheet_name!r}")
        for sname in targets:
            ws = wb[sname]
            ws_val = wb_val[sname]
            cached_grid: dict[tuple[int, int], object] = {}
            for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    if val is not None:
                        cached_grid[(r_idx, c_idx)] = val
            results[sname] = autofit_worksheet(ws, cached_grid=cached_grid)
        wb_val.close()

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
    finally:
        wb.close()
        try:
            wb_val.close()
        except Exception:
            pass
    return {"file": path.name, "sheets": results}


def main(argv=None) -> int:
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
    except Exception as exc:
        print(f"autofit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
