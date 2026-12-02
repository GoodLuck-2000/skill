"""Inspect .xlsx/.xlsm/.xltx/.csv/.tsv/.xls spreadsheets safely with summary and unmerge-fill slicing."""

from __future__ import annotations

import argparse
from contextlib import redirect_stdout
import csv
import datetime
import io
import json
from pathlib import Path
import re
import sys

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from office.runtime import check_runtime
from xlsx_delivery import EXCEL_SUFFIXES, TABULAR_SUFFIXES, inspect_ooxml_features, reject_windows_or_parent_path

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
UNSUPPORTED_WPS_SUFFIXES = {".wps", ".et", ".ett"}
CSV_ENCODINGS = ("utf-8-sig", "gb18030", "gbk")


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _format_cell_value(value: object, max_cell_len: int) -> object:
    if value is None:
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, (bool, int, float)):
        return value
    if hasattr(value, "text") and isinstance(value.text, str):
        text = value.text
    else:
        text = str(value)
    if max_cell_len > 0 and len(text) > max_cell_len:
        return text[:max_cell_len] + "..."
    return text


def _parse_rows_spec(rows_spec: str, max_row: int) -> tuple[int, int]:
    match = re.fullmatch(r"\s*(\d+)\s*:\s*(\d+)\s*", rows_spec)
    if not match:
        raise ValueError(f"Invalid --rows range {rows_spec!r}; expected START:END (1-based)")
    start_r, end_r = int(match.group(1)), int(match.group(2))
    if start_r < 1 or end_r < start_r:
        raise ValueError(f"Invalid --rows bounds {rows_spec!r}; start must be >= 1 and <= end")
    if max_row <= 0:
        return 1, 0
    return start_r, min(end_r, max_row)


def _parse_cols_spec(cols_spec: str | None, max_col: int) -> tuple[int, int]:
    column_index_from_string = require_package("openpyxl.utils", package_name="openpyxl").column_index_from_string

    if not cols_spec:
        return (1, max_col) if max_col > 0 else (1, 0)
    parts = [p.strip().upper() for p in cols_spec.split(":")]
    if len(parts) == 1 and parts[0]:
        idx = column_index_from_string(parts[0])
        return idx, idx
    if len(parts) == 2 and parts[0] and parts[1]:
        start_c = column_index_from_string(parts[0])
        end_c = column_index_from_string(parts[1])
        if end_c < start_c:
            raise ValueError(f"Invalid --cols bounds {cols_spec!r}")
        return start_c, end_c
    raise ValueError(f"Invalid --cols range {cols_spec!r}; expected A:Z")


def _read_csv_rows(path: Path) -> tuple[list[list[str]], str]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    raw = path.read_bytes()
    for encoding in CSV_ENCODINGS:
        try:
            text = raw.decode(encoding)
            rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
            return rows, encoding
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Failed to decode {path.name} using encodings: {', '.join(CSV_ENCODINGS)}")


def _inspect_csv(
    path: Path,
    *,
    mode: str,
    rows_spec: str,
    cols_spec: str | None,
    max_cell_len: int,
) -> dict:
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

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
    col_letters = [get_column_letter(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []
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
        "rows_range": [start_r, end_r],
        "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
        "columns": col_letters,
        "rows": sliced_rows,
    }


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
    try:
        xlrd = require_package("xlrd")
    except DependencyError as exc:
        raise DependencyError(
            "DEPENDENCY_ERROR: 缺少可选依赖 `xlrd`，无法直接读取旧版 .xls 文件；请安装 xlrd 或先转换为 .xlsx 后再处理"
        ) from exc

    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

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

    if mode == "summary":
        sheets = []
        for ws in book.sheets():
            merges = [
                f"{get_column_letter(c1 + 1)}{r1 + 1}:{get_column_letter(c2)}{r2}"
                for (r1, r2, c1, c2) in ws.merged_cells
            ]
            preview = []
            for r0 in range(ws.nrows):
                vals = [_format_cell_value(_xls_val(ws, r0, c0), max_cell_len) for c0 in range(ws.ncols)]
                if any(v is not None and str(v).strip() != "" for v in vals):
                    preview.append({"row": r0 + 1, "values": vals})
                    if len(preview) >= 5:
                        break
            sheets.append({
                "name": ws.name,
                "max_row": ws.nrows,
                "max_col": ws.ncols,
                "merged_cells_total": len(merges),
                "merged_cells": merges[:50],
                "has_formulas": False,
                "preview_rows": preview,
            })
        return {
            "file": path.name,
            "format": "xls",
            "sheet_names": book.sheet_names(),
            "sheets": sheets,
        }

    target_name = sheet_name or book.sheet_names()[0]
    ws = book.sheet_by_name(target_name)
    start_r, end_r = _parse_rows_spec(rows_spec, ws.nrows)
    start_c, end_c = _parse_cols_spec(cols_spec, ws.ncols)
    col_letters = [get_column_letter(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []

    merge_fill_map: dict[tuple[int, int], object] = {}
    if unmerge_fill:
        for r1, r2, c1, c2 in ws.merged_cells:
            anchor = _xls_val(ws, r1, c1)
            for rr in range(r1 + 1, r2 + 1):
                for cc in range(c1 + 1, c2 + 1):
                    merge_fill_map[(rr, cc)] = anchor

    sliced_rows = []
    for r_idx in range(start_r, end_r + 1):
        cells = {}
        for c_idx, letter in zip(range(start_c, end_c + 1), col_letters):
            val = merge_fill_map[(r_idx, c_idx)] if (r_idx, c_idx) in merge_fill_map else _xls_val(ws, r_idx - 1, c_idx - 1)
            cells[letter] = _format_cell_value(val, max_cell_len)
        sliced_rows.append({"row": r_idx, "cells": cells})
    return {
        "file": path.name,
        "format": "xls",
        "sheet": ws.name,
        "unmerge_fill": unmerge_fill,
        "rows_range": [start_r, end_r],
        "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
        "columns": col_letters,
        "rows": sliced_rows,
    }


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
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    features = inspect_ooxml_features(path)
    wb_f = openpyxl.load_workbook(path, data_only=False, read_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        def _build_cached_grid(sname: str) -> dict[tuple[int, int], object]:
            grid: dict[tuple[int, int], object] = {}
            ws_v = wb_v[sname]
            for r_idx, row_vals in enumerate(ws_v.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    if val is not None:
                        grid[(r_idx, c_idx)] = val
            return grid

        def _resolved_val(ws_f, cached_grid: dict[tuple[int, int], object], r: int, c: int):
            val = cached_grid.get((r, c))
            if val is not None:
                return val
            raw = ws_f.cell(row=r, column=c).value
            return raw

        if mode == "summary":
            sheets = []
            for sname in wb_f.sheetnames:
                ws_f = wb_f[sname]
                cached_grid = _build_cached_grid(sname)
                merges = [str(rng) for rng in ws_f.merged_cells.ranges]
                formula_count = 0
                for row in ws_f.iter_rows():
                    for cell in row:
                        raw = cell.value
                        if hasattr(raw, "text") and isinstance(raw.text, str):
                            raw = raw.text
                        if isinstance(raw, str) and raw.startswith("="):
                            formula_count += 1
                preview = []
                for r_idx in range(1, (ws_f.max_row or 0) + 1):
                    vals = [
                        _format_cell_value(_resolved_val(ws_f, cached_grid, r_idx, c_idx), max_cell_len)
                        for c_idx in range(1, (ws_f.max_column or 0) + 1)
                    ]
                    if any(v is not None and str(v).strip() != "" for v in vals):
                        preview.append({"row": r_idx, "values": vals})
                        if len(preview) >= 5:
                            break
                sheets.append({
                    "name": sname,
                    "max_row": ws_f.max_row or 0,
                    "max_col": ws_f.max_column or 0,
                    "merged_cells_total": len(merges),
                    "merged_cells": merges[:50],
                    "has_formulas": formula_count > 0,
                    "formula_count": formula_count,
                    "preview_rows": preview,
                })
            return {
                "file": path.name,
                "format": path.suffix.lower().lstrip("."),
                "sheet_names": list(wb_f.sheetnames),
                "has_drawings_shapes": features["has_drawings_shapes"],
                "has_slicers": features["has_slicers"],
                "sheets": sheets,
            }

        target_name = sheet_name or wb_f.sheetnames[0]
        if target_name not in wb_f.sheetnames:
            raise ValueError(f"Worksheet not found: {target_name!r}")
        ws_f = wb_f[target_name]
        cached_grid = _build_cached_grid(target_name)
        max_row = ws_f.max_row or 0
        max_col = ws_f.max_column or 0
        start_r, end_r = _parse_rows_spec(rows_spec, max_row)
        start_c, end_c = _parse_cols_spec(cols_spec, max_col)
        col_letters = [get_column_letter(c) for c in range(start_c, end_c + 1)] if end_c >= start_c else []

        merge_fill_map: dict[tuple[int, int], object] = {}
        if unmerge_fill:
            for rng in ws_f.merged_cells.ranges:
                anchor_val = _resolved_val(ws_f, cached_grid, rng.min_row, rng.min_col)
                for rr in range(rng.min_row, rng.max_row + 1):
                    for cc in range(rng.min_col, rng.max_col + 1):
                        merge_fill_map[(rr, cc)] = anchor_val

        sliced_rows = []
        for r_idx in range(start_r, end_r + 1):
            cells = {}
            for c_idx, letter in zip(range(start_c, end_c + 1), col_letters):
                raw_val = (
                    merge_fill_map[(r_idx, c_idx)]
                    if (r_idx, c_idx) in merge_fill_map
                    else _resolved_val(ws_f, cached_grid, r_idx, c_idx)
                )
                cells[letter] = _format_cell_value(raw_val, max_cell_len)
            sliced_rows.append({"row": r_idx, "cells": cells})

        return {
            "file": path.name,
            "format": path.suffix.lower().lstrip("."),
            "sheet": target_name,
            "unmerge_fill": unmerge_fill,
            "rows_range": [start_r, end_r],
            "cols_range": [col_letters[0], col_letters[-1]] if col_letters else [],
            "columns": col_letters,
            "rows": sliced_rows,
        }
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
    path = reject_windows_or_parent_path(file_path, "--file")
    if not path.is_file():
        raise ValueError(f"Input file not found or not a regular file: {file_path}")
    suffix = path.suffix.lower()
    if suffix in UNSUPPORTED_WPS_SUFFIXES:
        raise ValueError(
            "不支持读取 WPS 格式：.wps 使用 wps skill，.et/.ett 使用 et skill"
        )
    if suffix == ".xls":
        return _inspect_xls(
            path,
            mode=mode,
            sheet_name=sheet,
            rows_spec=rows,
            cols_spec=cols,
            unmerge_fill=unmerge_fill,
            max_cell_len=max_cell_len,
        )
    with path.open("rb") as fh:
        if fh.read(8) == CFB_SIGNATURE:
            raise ValueError(
                "输入文件为 CFB 二进制容器（非原生 OOXML）；若为旧版 .xls 请使用 .xls 扩展名，若为 WPS/ET 请交给对应技能处理"
            )
    if suffix in TABULAR_SUFFIXES:
        return _inspect_csv(
            path,
            mode=mode,
            rows_spec=rows,
            cols_spec=cols,
            max_cell_len=max_cell_len,
        )
    if suffix in EXCEL_SUFFIXES:
        return _inspect_excel(
            path,
            mode=mode,
            sheet_name=sheet,
            rows_spec=rows,
            cols_spec=cols,
            unmerge_fill=unmerge_fill,
            max_cell_len=max_cell_len,
        )
    raise ValueError(f"Unsupported file format: {suffix}")


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, help="target .xlsx/.xlsm/.xltx/.csv/.tsv/.xls file path")
    parser.add_argument("--mode", choices=("summary", "slice"), default="summary")
    parser.add_argument("--sheet", help="target sheet name (defaults to first sheet)")
    parser.add_argument("--rows", default="1:20", help="1-based inclusive row range, e.g. 1:20")
    parser.add_argument("--cols", help="column letter range, e.g. A:Z")
    parser.add_argument("--unmerge-fill", action="store_true", help="forward-fill merged cell values in slice mode")
    parser.add_argument("--max-cell-len", type=int, default=100, help="truncate single cell preview beyond N chars")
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

    if not args.file:
        return _emit({"status": "error", "data": None, "message": "--file is required unless --check is passed"}, 2)

    try:
        data = inspect_file(
            args.file,
            mode=args.mode,
            sheet=args.sheet,
            rows=args.rows,
            cols=args.cols,
            unmerge_fill=args.unmerge_fill,
            max_cell_len=args.max_cell_len,
        )
        return _emit({"status": "ok", "data": data, "message": "inspect ok"}, 0)
    except DependencyError as exc:
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
