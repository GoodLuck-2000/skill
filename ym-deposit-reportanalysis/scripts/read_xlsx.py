"""Read XLSX/XLSM/XLTX/CSV/TSV spreadsheets safely with coordinates, formulas, values, and self-checks."""

from __future__ import annotations

import argparse
import csv
import datetime
import json
import math
import os
from pathlib import Path
import re
import stat
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from archive_delivery import finalize_delivery, validate_delivery_output, validate_input_path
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


_CELL_COORD_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


def _col_to_index(col_str: str) -> int:
    idx = 0
    for ch in col_str.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _parse_range_bounds(range_spec: str) -> tuple[int, int, int, int]:
    ref = range_spec.split("!", 1)[-1].strip().replace("$", "")
    parts = [p.strip() for p in ref.split(":")]
    m1 = _CELL_COORD_RE.match(parts[0])
    m2 = _CELL_COORD_RE.match(parts[-1])
    if not m1 or not m2:
        raise ValueError(f"Invalid --range specification: {range_spec!r}")
    return int(m1.group(2)), _col_to_index(m1.group(1)), int(m2.group(2)), _col_to_index(m2.group(1))


def _read_excel_xml_fallback(
    path: Path,
    features: dict,
    *,
    summary: bool = False,
    sheet_name: str | None = None,
    cell_range: str | None = None,
    max_rows: int = 100,
    offset: int = 0,
) -> dict:
    """Stdlib OOXML fallback when openpyxl cannot load chartsheets or quirky styles."""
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
        defined_names: list[str] = []
        for elem in wb_root.iter():
            tag = elem.tag.rsplit("}", 1)[-1]
            if tag == "sheet":
                sname = elem.get("name", "")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "id"), None)
                sheet_entries.append((sname, rels_map.get(rid or "")))
            elif tag == "definedName" and elem.get("name"):
                defined_names.append(elem.get("name", ""))

        all_sheet_names = [s for s, _ in sheet_entries]
        if sheet_name and sheet_name not in all_sheet_names:
            raise ValueError(f"Worksheet not found: {sheet_name!r}")
        selected = [(s, t) for s, t in sheet_entries if (not sheet_name or s == sheet_name)]

        sheets_out = []
        total_formulas = 0
        uncached_formulas = 0
        error_cells: list[str] = []

        for idx, (sname, tgt_norm) in enumerate(selected, start=1):
            if not tgt_norm or tgt_norm not in norm_to_raw:
                guess = f"xl/worksheets/sheet{idx}.xml"
                tgt_norm = guess if guess in norm_to_raw else None
            if tgt_norm and "chartsheet" in tgt_norm:
                sheets_out.append({
                    "name": sname,
                    "sheet_type": "chartsheet",
                    "max_row": 0,
                    "max_column": 0,
                    "formula_count": 0,
                    "uncached_formula_count": 0,
                    "merged_ranges": [],
                    "chart_count": 0,
                })
                continue

            merges: list[str] = []
            rows_map: dict[int, list[tuple[int, dict]]] = {}
            max_r = 0
            max_c = 0
            sheet_formulas = 0
            sheet_uncached = 0

            if tgt_norm and tgt_norm in norm_to_raw:
                ws_root = ET.fromstring(zf.read(norm_to_raw[tgt_norm]))
                for elem in ws_root.iter():
                    tag = elem.tag.rsplit("}", 1)[-1]
                    if tag == "mergeCell" and elem.get("ref"):
                        merges.append(elem.get("ref", ""))
                    elif tag == "c":
                        coord = elem.get("r", "")
                        m = _CELL_COORD_RE.match(coord)
                        if not m:
                            continue
                        c_idx = _col_to_index(m.group(1))
                        r_idx = int(m.group(2))
                        ctype = elem.get("t", "")
                        f_el = v_el = is_el = None
                        for child in elem:
                            ctag = child.tag.rsplit("}", 1)[-1]
                            if ctag == "f":
                                f_el = child
                            elif ctag == "v":
                                v_el = child
                            elif ctag == "is":
                                is_el = child
                        formula = ("=" + f_el.text) if (f_el is not None and f_el.text) else None
                        v_val: object = None
                        if ctype == "s" and v_el is not None and v_el.text is not None:
                            try:
                                v_val = shared_strings[int(v_el.text)]
                            except (ValueError, IndexError):
                                v_val = v_el.text
                        elif ctype == "inlineStr" and is_el is not None:
                            v_val = "".join(el.text or "" for el in is_el.iter() if el.tag.rsplit("}", 1)[-1] == "t")
                        elif ctype == "b" and v_el is not None and v_el.text is not None:
                            v_val = v_el.text.strip() in ("1", "true", "True")
                        elif v_el is not None and v_el.text is not None:
                            raw_txt = v_el.text.strip()
                            if ctype in ("str", "e"):
                                v_val = raw_txt
                            else:
                                try:
                                    num = int(raw_txt) if re.fullmatch(r"-?\d+", raw_txt) else float(raw_txt)
                                    v_val = None if (isinstance(num, float) and (math.isnan(num) or math.isinf(num))) else num
                                except ValueError:
                                    v_val = raw_txt

                        if formula is not None:
                            sheet_formulas += 1
                            if v_val is None:
                                sheet_uncached += 1
                            elif isinstance(v_val, str) and v_val.startswith("#"):
                                error_cells.append(f"{sname}!{coord}:{v_val}")

                        if formula is None and v_val is None:
                            continue
                        item: dict = {"coord": coord, "value": v_val}
                        if formula is not None:
                            item["formula"] = formula
                        rows_map.setdefault(r_idx, []).append((c_idx, item))
                        max_r = max(max_r, r_idx)
                        max_c = max(max_c, c_idx)

            total_formulas += sheet_formulas
            uncached_formulas += sheet_uncached
            sheet_entry: dict = {
                "name": sname,
                "max_row": max_r,
                "max_column": max_c,
                "formula_count": sheet_formulas,
                "uncached_formula_count": sheet_uncached,
                "merged_ranges": merges,
                "chart_count": 0,
            }
            if not summary:
                if cell_range:
                    r1, c1, r2, c2 = _parse_range_bounds(cell_range)
                else:
                    r1, r2 = 1 + offset, min(max_r, offset + max_rows)
                    c1, c2 = 1, max_c
                cells_data = []
                for r_i in range(r1, r2 + 1):
                    row_items = [
                        it for c_i, it in sorted(rows_map.get(r_i, []), key=lambda pair: pair[0])
                        if c1 <= c_i <= c2
                    ]
                    if row_items:
                        cells_data.append(row_items)
                sheet_entry["rows_returned"] = len(cells_data)
                sheet_entry["truncated"] = (not cell_range) and (max_r > offset + max_rows)
                sheet_entry["rows"] = cells_data
            sheets_out.append(sheet_entry)

        return {
            "format": "xlsx-summary" if summary else "xlsx-model",
            "file": path.name,
            "sheet_names": all_sheet_names,
            "defined_names": defined_names,
            "total_formulas": total_formulas,
            "uncached_formula_count": uncached_formulas,
            "error_cells": error_cells[:100],
            "has_drawings_shapes": features["has_drawings_shapes"],
            "has_slicers": features["has_slicers"],
            "bad_defined_names": features["bad_defined_names"],
            "sheets": sheets_out,
        }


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
    wb_formulas = None
    wb_values = None
    try:
        wb_formulas = openpyxl.load_workbook(path, data_only=False, read_only=False)
        wb_values = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        if wb_formulas is not None:
            wb_formulas.close()
        if wb_values is not None:
            wb_values.close()
        return _read_excel_xml_fallback(
            path,
            features,
            summary=summary,
            sheet_name=sheet_name,
            cell_range=cell_range,
            max_rows=max_rows,
            offset=offset,
        )
    try:
        if sheet_name and sheet_name not in wb_formulas.sheetnames:
            stripped = sheet_name.strip()
            exact_strip = [s for s in wb_formulas.sheetnames if s.strip() == stripped]
            if len(exact_strip) == 1:
                sheet_name = exact_strip[0]
            else:
                target_norm = normalize_punctuation_name(stripped)
                norm_matches = [
                    s for s in wb_formulas.sheetnames if normalize_punctuation_name(s.strip()) == target_norm
                ]
                if len(norm_matches) == 1:
                    sheet_name = norm_matches[0]
                else:
                    raise ValueError(f"Worksheet not found: {sheet_name!r}")
        target_sheets = [sheet_name] if sheet_name else list(wb_formulas.sheetnames)

        sheets_out = []
        total_formulas = 0
        uncached_formulas = 0
        error_cells = []

        for sname in target_sheets:
            ws_f = wb_formulas[sname]
            ws_v = wb_values[sname]
            if not hasattr(ws_f, "merged_cells") or not hasattr(ws_f, "iter_rows"):
                sheets_out.append({
                    "name": sname,
                    "sheet_type": "chartsheet",
                    "max_row": 0,
                    "max_column": 0,
                    "formula_count": 0,
                    "uncached_formula_count": 0,
                    "merged_ranges": [],
                    "chart_count": 0,
                })
                continue
            merges = [str(r) for r in ws_f.merged_cells.ranges]
            chart_count = len(getattr(ws_f, "_charts", []))

            cached_grid: dict[tuple[int, int], object] = {}
            if hasattr(ws_v, "reset_dimensions"):
                ws_v.reset_dimensions()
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
    if data.get("resolved_file"):
        lines.append(f"# resolved_file: {data['resolved_file']}")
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


def read_file(
    file_path: str | Path,
    *,
    summary: bool = False,
    sheet: str | None = None,
    cell_range: str | None = None,
    max_rows: int = 100,
    offset: int = 0,
    include_styles: bool = False,
) -> dict:
    """Read XLSX/XLSM/XLTX/CSV/TSV files programmatically with path resolution and security checks."""
    path, resolved_file = resolve_task_input_path(file_path, "input")
    hint = host_desktop_path_hint(file_path)
    if hint:
        try:
            exists = path.is_file()
        except OSError:
            exists = False
        if not exists:
            raise ValueError(f"Input file not found: {file_path}{hint}")
    _check_native_input(path)
    validate_input_path(path)
    suffix = path.suffix.lower()
    if suffix not in EXCEL_SUFFIXES | TABULAR_SUFFIXES:
        raise UnsupportedInputError(f"不支持的文件格式 {suffix}；仅支持 .xlsx/.xlsm/.xltx/.csv/.tsv")

    if suffix in TABULAR_SUFFIXES:
        data = _read_tabular(path, summary=summary, max_rows=max_rows, offset=offset)
    else:
        data = _read_excel(
            path,
            summary=summary,
            sheet_name=sheet,
            cell_range=cell_range,
            max_rows=max_rows,
            offset=offset,
            include_styles=include_styles,
        )
    if resolved_file:
        data["resolved_file"] = resolved_file
    return data


# Compatibility alias for callers writing `from read_xlsx import read_xlsx`
read_xlsx = read_file


def main(argv: list[str] | None = None) -> int:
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
    parser.add_argument("--max-output-chars", type=int, default=20000)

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
        data = read_file(
            args.input,
            summary=args.summary,
            sheet=args.sheet,
            cell_range=args.cell_range,
            max_rows=args.max_rows,
            offset=args.offset,
            include_styles=args.include_styles,
        )
        protected_input = Path(data.get("resolved_file") or args.input)

        if args.output is not None:
            args.output = validate_delivery_output(args.output, protected_inputs=[protected_input])
            if args.delivery and args.output.exists():
                raise ValueError("Delivery output already exists; choose a new filename")

        if args.format == "text":
            text = _render_text(data)
        elif args.output:
            text = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
        else:
            text = json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n"
        if args.max_output_chars > 0 and len(text) > args.max_output_chars and not args.output:
            raise ValueError(
                f"Output ({len(text)} chars) exceeds --max-output-chars={args.max_output_chars}; "
                "use --summary, --sheet, --range, smaller --max-rows, or process the full table via run_py.py"
            )

        if args.output:
            _atomic_write_bytes(args.output, text.encode("utf-8"))
            if args.delivery:
                summary = finalize_delivery(args.output, [protected_input], status="read_exported")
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
