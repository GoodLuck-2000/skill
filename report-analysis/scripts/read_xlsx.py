"""Read XLSX/XLSM/XLTX/CSV/TSV spreadsheets safely with coordinates, formulas, values, and self-checks."""

from __future__ import annotations

import argparse
import csv
import datetime
import json
import os
from pathlib import Path
import re
import stat
import sys
import tempfile

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from archive_delivery import finalize_delivery, validate_delivery_output, validate_input_path
from office.runtime import check_runtime
from xlsx_delivery import EXCEL_SUFFIXES, TABULAR_SUFFIXES, inspect_ooxml_features

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
UNSUPPORTED_WPS_SUFFIXES = {".wps", ".et", ".ett"}
LEGACY_EXCEL_SUFFIXES = {".xls", ".xlt", ".xlsb"}


class UnsupportedInputError(ValueError):
    """Input belongs outside the native XLSX/CSV/TSV reader."""


WPS_UNSUPPORTED_MESSAGE = (
    "不支持读取 WPS 格式：.wps 使用 wps skill，.et/.ett 使用 et skill；"
    "请依据实际主入口定位，本读取器不会自动调用。"
)


def _check_native_input(path: Path) -> None:
    suffix = path.suffix.lower()
    if suffix in UNSUPPORTED_WPS_SUFFIXES:
        raise UnsupportedInputError(WPS_UNSUPPORTED_MESSAGE)
    if suffix in LEGACY_EXCEL_SUFFIXES:
        raise UnsupportedInputError(
            f"不支持直接读取旧版二进制或专有格式 {suffix}；请先转换为 .xlsx 后再处理。"
        )
    flags = os.O_RDONLY | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_BINARY", 0)
    descriptor = os.open(path, flags)
    try:
        if not stat.S_ISREG(os.fstat(descriptor).st_mode):
            raise ValueError("Spreadsheet input must be a regular file")
        prefix = os.read(descriptor, 8)
    finally:
        os.close(descriptor)
    if prefix == CFB_SIGNATURE:
        raise UnsupportedInputError(
            "不支持读取 CFB 二进制文件（如旧版 .xls 或伪装后缀的 WPS/ET 文件）；"
            "请按实际内容确认来源并使用对应工具处理。"
        )


def _check_reader() -> int:
    if not check_runtime(require_openpyxl=True):
        print("check_kind=environment artifact_validation=not_run", file=sys.stderr, flush=True)
        print("check-failed: DEPENDENCY_ERROR: runtime environment check failed", file=sys.stderr, flush=True)
        return 1
    print("check_kind=environment artifact_validation=not_run")
    print("read-check-ok", flush=True)
    return 0


def _json_safe(value):
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.isoformat()
    if hasattr(value, "text"):  # e.g. openpyxl ArrayFormula or CellRichText
        return str(value.text) if isinstance(value.text, str) else str(value)
    return str(value)


def _color_hex(color_obj) -> str | None:
    if color_obj is None:
        return None
    rgb = getattr(color_obj, "rgb", None)
    if rgb and isinstance(rgb, str) and rgb != "00000000":
        return rgb[-6:]
    return None


def _read_excel(
    path: Path,
    *,
    summary: bool = False,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    max_rows: int = 100,
    offset: int = 0,
    include_styles: bool = False,
) -> dict:
    openpyxl = require_package("openpyxl")

    features = inspect_ooxml_features(path)
    wb_formulas = openpyxl.load_workbook(path, data_only=False, read_only=False)
    wb_values = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        target_sheets = [sheet_name] if sheet_name else list(wb_formulas.sheetnames)
        if sheet_name and sheet_name not in wb_formulas.sheetnames:
            raise ValueError(f"Worksheet not found: {sheet_name!r}")

        sheets_out = []
        total_formulas = 0
        uncached_formulas = 0
        error_cells = []

        for sname in target_sheets:
            ws_f = wb_formulas[sname]
            ws_v = wb_values[sname]
            merges = [str(r) for r in ws_f.merged_cells.ranges]
            chart_count = len(getattr(ws_f, "_charts", []))

            cached_grid: dict[tuple[int, int], object] = {}
            for r_idx, row_vals in enumerate(ws_v.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    if val is not None:
                        cached_grid[(r_idx, c_idx)] = _json_safe(val)

            sheet_formulas = 0
            sheet_uncached = 0
            for row in ws_f.iter_rows():
                for cell in row:
                    raw = _json_safe(cell.value)
                    if isinstance(raw, str) and raw.startswith("="):
                        sheet_formulas += 1
                        cached = cached_grid.get((cell.row, cell.column))
                        if cached is None:
                            sheet_uncached += 1
                        elif isinstance(cached, str) and cached.startswith("#"):
                            error_cells.append(f"{sname}!{cell.coordinate}:{cached}")

            total_formulas += sheet_formulas
            uncached_formulas += sheet_uncached

            sheet_entry = {
                "name": sname,
                "max_row": ws_f.max_row,
                "max_column": ws_f.max_column,
                "formula_count": sheet_formulas,
                "uncached_formula_count": sheet_uncached,
                "merged_ranges": merges,
                "chart_count": chart_count,
            }

            if not summary:
                if cell_range:
                    rows_iter = ws_f[cell_range]
                    if not isinstance(rows_iter, tuple):
                        rows_iter = ((rows_iter,),)
                    elif rows_iter and not isinstance(rows_iter[0], tuple):
                        rows_iter = (rows_iter,)
                    sliced_rows = list(rows_iter)
                else:
                    min_r = 1 + offset
                    max_r = min(ws_f.max_row, offset + max_rows) if ws_f.max_row else 0
                    sliced_rows = (
                        list(ws_f.iter_rows(min_row=min_r, max_row=max_r))
                        if max_r >= min_r
                        else []
                    )

                cells_data = []
                for row in sliced_rows:
                    row_cells = []
                    for cell in row:
                        f_val = _json_safe(cell.value)
                        v_val = cached_grid.get((cell.row, cell.column))
                        if f_val is None and v_val is None and not cell.comment:
                            continue
                        item = {
                            "coord": cell.coordinate,
                            "value": v_val,
                        }
                        if isinstance(f_val, str) and f_val.startswith("="):
                            item["formula"] = f_val
                        if cell.number_format and cell.number_format != "General":
                            item["number_format"] = cell.number_format
                        if cell.comment:
                            item["comment"] = cell.comment.text
                        if include_styles:
                            fc = _color_hex(cell.font.color) if cell.font else None
                            bg = _color_hex(cell.fill.fgColor) if cell.fill and cell.fill.fill_type else None
                            if fc:
                                item["font_color"] = fc
                            if bg:
                                item["fill_color"] = bg
                        row_cells.append(item)
                    if row_cells:
                        cells_data.append(row_cells)

                sheet_entry["rows_returned"] = len(cells_data)
                sheet_entry["truncated"] = (not cell_range) and (ws_f.max_row > offset + max_rows)
                sheet_entry["rows"] = cells_data

            sheets_out.append(sheet_entry)

        return {
            "format": "xlsx-summary" if summary else "xlsx-model",
            "file": path.name,
            "sheet_names": wb_formulas.sheetnames,
            "defined_names": list(wb_formulas.defined_names.keys()),
            "total_formulas": total_formulas,
            "uncached_formula_count": uncached_formulas,
            "error_cells": error_cells[:100],
            "has_drawings_shapes": features["has_drawings_shapes"],
            "has_slicers": features["has_slicers"],
            "bad_defined_names": features["bad_defined_names"],
            "sheets": sheets_out,
        }
    finally:
        wb_formulas.close()
        wb_values.close()


def _read_tabular(path: Path, *, summary: bool = False, max_rows: int = 100, offset: int = 0) -> dict:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    raw = path.read_bytes()
    decoded = None
    used_encoding = None
    for enc in ("utf-8-sig", "gb18030", "latin-1"):
        try:
            decoded = raw.decode(enc)
            used_encoding = enc
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise ValueError("Unable to decode tabular file")
    rows = list(csv.reader(decoded.splitlines(), delimiter=delimiter))
    widths = {len(r) for r in rows}
    header = rows[0] if rows else []
    body = rows[1:] if len(rows) > 1 else []
    out = {
        "format": "tabular-summary" if summary else "tabular-data",
        "file": path.name,
        "encoding": used_encoding,
        "total_rows": len(rows),
        "headers": header,
        "inconsistent_row_widths": len(widths) > 1,
        "row_widths": sorted(widths),
    }
    if not summary:
        sliced = body[offset : offset + max_rows]
        out["offset"] = offset
        out["truncated"] = len(body) > offset + max_rows
        out["rows"] = sliced
    return out


def _render_text(data: dict) -> str:
    lines = [f"# {data.get('file')} ({data.get('format')})"]
    if "sheets" in data:
        if data.get("has_drawings_shapes") or data.get("has_slicers"):
            lines.append(
                f"WARNING: drawings/shapes={data.get('has_drawings_shapes')} slicers={data.get('has_slicers')}"
            )
        for sheet in data["sheets"]:
            lines.append(
                f"\n## {sheet['name']} (rows={sheet['max_row']}, cols={sheet['max_column']}, formulas={sheet['formula_count']})"
            )
            for row in sheet.get("rows", []):
                parts = []
                for cell in row:
                    if "formula" in cell:
                        parts.append(f"{cell['coord']}={cell['value']!r} [{cell['formula']}]")
                    else:
                        parts.append(f"{cell['coord']}={cell['value']!r}")
                lines.append(" | ".join(parts))
    else:
        lines.append("Headers: " + "\t".join(map(str, data.get("headers", []))))
        for idx, row in enumerate(data.get("rows", []), start=data.get("offset", 0) + 1):
            lines.append(f"{idx}: " + "\t".join(map(str, row)))
    return "\n".join(lines) + "\n"


def _atomic_write_bytes(path: Path, data: bytes) -> None:
    fd, tmp_name = tempfile.mkstemp(prefix=".read-xlsx-", suffix=".tmp", dir=".")
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, path)
    except BaseException:
        if os.path.lexists(tmp_name):
            os.unlink(tmp_name)
        raise


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, nargs="?", help="input .xlsx, .xlsm, .xltx, .csv, or .tsv file")
    parser.add_argument("--check", action="store_true", help="check read-only runtime support without output probes")
    parser.add_argument("-o", "--output", help="save extracted output to a bare filename in task root")
    parser.add_argument("--delivery", action="store_true", help="archive saved -o output and emit JSON delivery summary")
    parser.add_argument("--summary", action="store_true", help="sheet overview, formula counts, shapes/slicers check")
    parser.add_argument("--sheet", help="read a specific sheet name")
    parser.add_argument("--range", dest="cell_range", help="cell range such as A1:F30")
    parser.add_argument("--max-rows", type=int, default=100)
    parser.add_argument("--offset", type=int, default=0)
    parser.add_argument("--include-styles", action="store_true", help="include font/fill hex colors for input-cell detection")
    parser.add_argument("--format", choices=("json", "text"), default="json")
    parser.add_argument("--max-output-chars", type=int, default=32000)

    args = parser.parse_args(argv)
    if args.check:
        if args.input or args.output or args.delivery or args.summary or args.sheet or args.cell_range:
            parser.error("--check requires a standalone call")
        return _check_reader()

    if args.input is None:
        parser.error("input is required unless --check is used")
    if args.delivery and args.output is None:
        parser.error("--delivery requires -o")

    try:
        _check_native_input(args.input)
        validate_input_path(args.input)
        suffix = args.input.suffix.lower()
        if suffix not in EXCEL_SUFFIXES | TABULAR_SUFFIXES:
            raise UnsupportedInputError(f"不支持的文件格式 {suffix}；仅支持 .xlsx/.xlsm/.xltx/.csv/.tsv")

        if args.output is not None:
            args.output = validate_delivery_output(args.output, protected_inputs=[args.input])
            if args.delivery and args.output.exists():
                raise ValueError("Delivery output already exists; choose a new filename")

        if suffix in TABULAR_SUFFIXES:
            data = _read_tabular(args.input, summary=args.summary, max_rows=args.max_rows, offset=args.offset)
        else:
            data = _read_excel(
                args.input,
                summary=args.summary,
                sheet_name=args.sheet,
                cell_range=args.cell_range,
                max_rows=args.max_rows,
                offset=args.offset,
                include_styles=args.include_styles,
            )

        text = (
            _render_text(data)
            if args.format == "text"
            else json.dumps(data, ensure_ascii=False, indent=2) + "\n"
        )
        if len(text) > args.max_output_chars and not args.output:
            raise ValueError(
                f"Output ({len(text)} chars) exceeds --max-output-chars={args.max_output_chars}; "
                "use --summary, --sheet, --range, or smaller --max-rows"
            )

        if args.output:
            _atomic_write_bytes(args.output, text.encode("utf-8"))
            if args.delivery:
                summary = finalize_delivery(args.output, [args.input], status="read_exported")
                summary["format"] = data["format"]
                summary["output_written"] = True
                print(json.dumps(summary, ensure_ascii=False))
        else:
            sys.stdout.write(text)
        return 0
    except UnsupportedInputError as exc:
        if args.format == "json":
            print(json.dumps({"status": "unsupported", "message": str(exc)}, ensure_ascii=False))
        else:
            print("unsupported: " + str(exc), file=sys.stderr)
        return 1
    except DependencyError as exc:
        print(json.dumps({"status": "error", "error_code": "DEPENDENCY_ERROR", "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1
    except (ValueError, OSError) as exc:
        print(json.dumps({"status": "error", "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
