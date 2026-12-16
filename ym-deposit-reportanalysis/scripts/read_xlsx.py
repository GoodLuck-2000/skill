"""Read XLSX/XLSM/XLTX/ET/ETT/CSV/TSV spreadsheets safely with coordinates, formulas, values, and self-checks."""

from __future__ import annotations

import argparse
import csv
from dataclasses import dataclass
import datetime
import json
import math
import os
from pathlib import Path
import posixpath
import re
import stat
import sys
import tempfile
import zipfile

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

# pylint: disable=wrong-import-position
from _bootstrap import DependencyError, bootstrap, require_package
from _et_compat import COMPAT_EXCEL_SUFFIXES, WPS_EXCEL_SUFFIXES, WPS_TEXT_SUFFIXES, UnsupportedETError, prepare_et_workbook
from _inspect_fallbacks import index_to_col, parse_xml_bytes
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
# pylint: enable=wrong-import-position

bootstrap()

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
UNSUPPORTED_WPS_SUFFIXES = WPS_TEXT_SUFFIXES
LEGACY_EXCEL_SUFFIXES = {".xlt", ".xlsb"}
_READ_OPTION_KEYS = frozenset({"max_rows", "offset", "include_styles"})


@dataclass(frozen=True)
class _ExcelReadOptions:
    """Internal query parameters for workbook reading and OOXML fallback."""

    summary: bool = False
    sheet_name: str | None = None
    cell_range: str | None = None
    max_rows: int = 100
    offset: int = 0
    include_styles: bool = False


class UnsupportedInputError(ValueError):
    """Input belongs outside the native XLSX/CSV/TSV reader."""


WPS_UNSUPPORTED_MESSAGE = (
    "不支持读取 WPS 文字格式：.wps 请使用 wps skill；"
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
    if suffix not in COMPAT_EXCEL_SUFFIXES and prefix == CFB_SIGNATURE:
        raise UnsupportedInputError(
            "不支持读取 CFB 二进制文件（如旧版 .xls 或伪装后缀文件）；"
            "请按实际内容确认来源，若为 WPS 表格请使用 .et/.ett 扩展名或转换为 .xlsx。"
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
    if value is None or isinstance(value, (bool, int, str)):
        return value
    if isinstance(value, float):
        return None if (math.isnan(value) or math.isinf(value)) else value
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


def _load_xml_shared_strings(zf: zipfile.ZipFile, norm_to_raw: dict[str, str]) -> list[str]:
    shared_strings: list[str] = []
    if "xl/sharedstrings.xml" not in norm_to_raw:
        return shared_strings
    sst_root = parse_xml_bytes(zf.read(norm_to_raw["xl/sharedstrings.xml"]))
    for si in sst_root:
        if si.tag.rsplit("}", 1)[-1] != "si":
            continue
        parts: list[str] = []
        for child in si:
            ctag = child.tag.rsplit("}", 1)[-1]
            if ctag == "t":
                parts.append(child.text or "")
            elif ctag == "r":
                parts.extend(sub.text or "" for sub in child if sub.tag.rsplit("}", 1)[-1] == "t")
        shared_strings.append("".join(parts))
    return shared_strings


def _load_xml_rels_and_sheets(
    zf: zipfile.ZipFile, norm_to_raw: dict[str, str]
) -> tuple[list[tuple[str, str | None, str]], list[str]]:
    rels_map: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in norm_to_raw:
        rels_root = parse_xml_bytes(zf.read(norm_to_raw["xl/_rels/workbook.xml.rels"]))
        for rel in rels_root:
            rid = rel.get("Id")
            tgt = (rel.get("Target") or "").replace("\\", "/").lstrip("/")
            if rid and tgt:
                joined = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
                rels_map[rid] = posixpath.normpath(joined).lstrip("./").lower()

    wb_root = parse_xml_bytes(zf.read(norm_to_raw["xl/workbook.xml"]))
    sheet_entries: list[tuple[str, str | None, str]] = []
    defined_names: list[str] = []
    for elem in wb_root.iter():
        tag = elem.tag.rsplit("}", 1)[-1]
        if tag == "sheet":
            sname = elem.get("name", "")
            rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "id"), None)
            sstate = elem.get("state") or "visible"
            sheet_entries.append((sname, rels_map.get(rid or ""), sstate))
        elif tag == "definedName" and elem.get("name"):
            defined_names.append(elem.get("name", ""))
    return sheet_entries, defined_names


def _parse_xml_number(raw_txt: str) -> object:
    try:
        num = int(raw_txt) if re.fullmatch(r"-?\d+", raw_txt) else float(raw_txt)
        return None if (isinstance(num, float) and (math.isnan(num) or math.isinf(num))) else num
    except ValueError:
        return raw_txt


def _decode_xml_cell_value(ctype: str, v_el, is_el, shared_strings: list[str]) -> object:
    if ctype == "inlineStr" and is_el is not None:
        return "".join(el.text or "" for el in is_el.iter() if el.tag.rsplit("}", 1)[-1] == "t")
    if v_el is None or v_el.text is None:
        return None
    if ctype == "s":
        try:
            return shared_strings[int(v_el.text)]
        except (ValueError, IndexError):
            return v_el.text
    if ctype == "b":
        return v_el.text.strip() in ("1", "true", "True")
    raw_txt = v_el.text.strip()
    return raw_txt if ctype in ("str", "e") else _parse_xml_number(raw_txt)


def _parse_xml_cell_elem(elem, shared_strings: list[str], pos_hint: tuple[int, int] = (0, 0)) -> dict:
    raw_coord = (elem.get("r") or "").strip()
    match = _CELL_COORD_RE.match(raw_coord)
    if match:
        r_idx, c_idx = int(match.group(2)), _col_to_index(match.group(1))
        coord = raw_coord
    else:
        r_idx, c_idx = max(1, pos_hint[0]), pos_hint[1] + 1
        coord = f"{index_to_col(c_idx)}{r_idx}"
    children = {child.tag.rsplit("}", 1)[-1]: child for child in elem}
    f_el = children.get("f")
    formula = ("=" + f_el.text) if (f_el is not None and f_el.text) else None
    v_val = _decode_xml_cell_value(
        elem.get("t", ""), children.get("v"), children.get("is"), shared_strings
    )
    return {
        "r_idx": r_idx,
        "c_idx": c_idx,
        "coord": coord,
        "formula": formula,
        "value": v_val,
    }


def _record_xml_ws_elem(elem, sname: str, shared_strings: list[str], state: dict) -> None:
    tag = elem.tag.rsplit("}", 1)[-1]
    if tag == "mergeCell" and elem.get("ref"):
        state["merges"].append(elem.get("ref", ""))
        return
    if tag == "row":
        r_attr = (elem.get("r") or "").strip()
        state["cur_row"] = int(r_attr) if r_attr.isdigit() else (state["cur_row"] + 1)
        state["cur_col"] = 0
        return
    if tag != "c":
        return
    parsed = _parse_xml_cell_elem(elem, shared_strings, (state["cur_row"], state["cur_col"]))
    state["cur_row"], state["cur_col"] = parsed["r_idx"], parsed["c_idx"]
    formula = parsed["formula"]
    v_val = parsed["value"]
    if formula is None and v_val is None:
        return
    if formula is not None:
        state["formulas"] += 1
        if v_val is None:
            state["uncached"] += 1
        elif isinstance(v_val, str) and v_val.startswith("#"):
            state["error_cells"].append(f"{sname}!{parsed['coord']}:{v_val}")
    item: dict = {"coord": parsed["coord"], "value": v_val}
    if formula is not None:
        item["formula"] = formula
    state["rows_map"].setdefault(parsed["r_idx"], []).append((parsed["c_idx"], item))
    state["max_r"] = max(state["max_r"], parsed["r_idx"])
    state["max_c"] = max(state["max_c"], parsed["c_idx"])


def _collect_xml_sheet_data(
    raw_xml: bytes, sname: str, shared_strings: list[str], error_cells: list[str]
) -> dict:
    state: dict = {
        "merges": [],
        "rows_map": {},
        "max_r": 0,
        "max_c": 0,
        "cur_row": 0,
        "cur_col": 0,
        "formulas": 0,
        "uncached": 0,
        "error_cells": error_cells,
    }
    for elem in parse_xml_bytes(raw_xml).iter():
        _record_xml_ws_elem(elem, sname, shared_strings, state)
    return state


def _build_xml_sheet_entry(sname: str, sstate: str, parsed_ws: dict, opts: _ExcelReadOptions) -> dict:
    max_r = parsed_ws["max_r"]
    max_c = parsed_ws["max_c"]
    sheet_entry: dict = {
        "name": sname,
        **({"sheet_state": sstate} if sstate != "visible" else {}),
        "max_row": max_r,
        "max_column": max_c,
        "formula_count": parsed_ws["formulas"],
        "uncached_formula_count": parsed_ws["uncached"],
        "merged_ranges": parsed_ws["merges"],
        "chart_count": 0,
    }
    if opts.summary:
        return sheet_entry
    if opts.cell_range:
        r1, c1, r2, c2 = _parse_range_bounds(opts.cell_range)
    else:
        r1, r2 = 1 + opts.offset, min(max_r, opts.offset + opts.max_rows)
        c1, c2 = 1, max_c
    cells_data = []
    for r_i in range(r1, r2 + 1):
        ordered = sorted(parsed_ws["rows_map"].get(r_i, []), key=lambda pair: pair[0])
        row_items = [it for c_i, it in ordered if c1 <= c_i <= c2]
        if row_items:
            cells_data.append(row_items)
    sheet_entry["rows_returned"] = len(cells_data)
    sheet_entry["truncated"] = (not opts.cell_range) and (max_r > opts.offset + opts.max_rows)
    sheet_entry["rows"] = cells_data
    return sheet_entry


def _read_single_xml_sheet_entry(
    zf: zipfile.ZipFile,
    norm_to_raw: dict[str, str],
    sheet_spec: tuple[int, str, str | None, str],
    shared_strings: list[str],
    state: dict,
) -> dict:
    idx, sname, tgt_norm, sstate = sheet_spec
    if not tgt_norm or tgt_norm not in norm_to_raw:
        guess = f"xl/worksheets/sheet{idx}.xml"
        tgt_norm = guess if guess in norm_to_raw else None
    if tgt_norm and "chartsheet" in tgt_norm:
        return {
            "name": sname,
            "sheet_type": "chartsheet",
            **({"sheet_state": sstate} if sstate != "visible" else {}),
            "max_row": 0,
            "max_column": 0,
            "formula_count": 0,
            "uncached_formula_count": 0,
            "merged_ranges": [],
            "chart_count": 0,
        }
    parsed_ws = (
        _collect_xml_sheet_data(zf.read(norm_to_raw[tgt_norm]), sname, shared_strings, state["error_cells"])
        if tgt_norm and tgt_norm in norm_to_raw
        else {"merges": [], "rows_map": {}, "max_r": 0, "max_c": 0, "formulas": 0, "uncached": 0}
    )
    state["total_formulas"] += parsed_ws["formulas"]
    state["uncached_formulas"] += parsed_ws["uncached"]
    return _build_xml_sheet_entry(sname, sstate, parsed_ws, state["opts"])


def _collect_xml_workbook_sheets(
    zf: zipfile.ZipFile, norm_to_raw: dict[str, str], shared_strings: list[str], opts: _ExcelReadOptions
) -> dict:
    sheet_entries, defined_names = _load_xml_rels_and_sheets(zf, norm_to_raw)
    all_sheet_names = [s for s, _, _ in sheet_entries]
    if opts.sheet_name and opts.sheet_name not in all_sheet_names:
        raise ValueError(f"Worksheet not found: {opts.sheet_name!r}")
    selected = [
        (idx, s, t, st)
        for idx, (s, t, st) in enumerate(sheet_entries, start=1)
        if (not opts.sheet_name or s == opts.sheet_name)
    ]

    state: dict = {
        "total_formulas": 0,
        "uncached_formulas": 0,
        "error_cells": [],
        "opts": opts,
    }
    sheets_out = [
        _read_single_xml_sheet_entry(zf, norm_to_raw, (idx, sname, tgt_norm, sstate), shared_strings, state)
        for idx, sname, tgt_norm, sstate in selected
    ]
    return {
        "all_sheet_names": all_sheet_names,
        "defined_names": defined_names,
        "total_formulas": state["total_formulas"],
        "uncached_formulas": state["uncached_formulas"],
        "error_cells": state["error_cells"],
        "sheets_out": sheets_out,
    }


def _read_excel_xml_fallback(path: Path, features: dict, opts: _ExcelReadOptions) -> dict:
    """Stdlib OOXML fallback when openpyxl cannot load chartsheets or quirky styles."""
    with zipfile.ZipFile(path, "r") as zf:
        norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
        shared_strings = _load_xml_shared_strings(zf, norm_to_raw)
        wb_data = _collect_xml_workbook_sheets(zf, norm_to_raw, shared_strings, opts)

    return {
        "format": "xlsx-summary" if opts.summary else "xlsx-model",
        "file": path.name,
        "sheet_names": wb_data["all_sheet_names"],
        "defined_names": wb_data["defined_names"],
        "total_formulas": wb_data["total_formulas"],
        "uncached_formula_count": wb_data["uncached_formulas"],
        "error_cells": wb_data["error_cells"][:100],
        "has_drawings_shapes": features["has_drawings_shapes"],
        "has_slicers": features["has_slicers"],
        "bad_defined_names": features["bad_defined_names"],
        "sheets": wb_data["sheets_out"],
    }


def _resolve_openpyxl_sheet_name(sheetnames: list[str], sheet_name: str | None) -> list[str]:
    if not sheet_name or sheet_name in sheetnames:
        return [sheet_name] if sheet_name else list(sheetnames)
    stripped = sheet_name.strip()
    exact_strip = [s for s in sheetnames if s.strip() == stripped]
    if len(exact_strip) == 1:
        return exact_strip
    target_norm = normalize_punctuation_name(stripped)
    norm_matches = [s for s in sheetnames if normalize_punctuation_name(s.strip()) == target_norm]
    if len(norm_matches) == 1:
        return norm_matches
    raise ValueError(f"Worksheet not found: {sheet_name!r}")


def _build_cached_grid(ws_v) -> dict[tuple[int, int], object]:
    cached_grid: dict[tuple[int, int], object] = {}
    if hasattr(ws_v, "reset_dimensions"):
        ws_v.reset_dimensions()
    for r_idx, row_vals in enumerate(ws_v.iter_rows(values_only=True), start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            if val is not None:
                cached_grid[(r_idx, c_idx)] = _json_safe(val)
    return cached_grid


def _count_sheet_formulas(
    ws_f, sname: str, cached_grid: dict[tuple[int, int], object], error_cells: list[str]
) -> tuple[int, int]:
    sheet_formulas = 0
    sheet_uncached = 0
    for row in ws_f.iter_rows():
        for cell in row:
            raw = _json_safe(cell.value)
            if not (isinstance(raw, str) and raw.startswith("=")):
                continue
            sheet_formulas += 1
            cached = cached_grid.get((cell.row, cell.column))
            if cached is None:
                sheet_uncached += 1
            elif isinstance(cached, str) and cached.startswith("#"):
                error_cells.append(f"{sname}!{cell.coordinate}:{cached}")
    return sheet_formulas, sheet_uncached


def _extract_cell_entry(cell, cached_grid: dict[tuple[int, int], object], include_styles: bool) -> dict | None:
    f_val = _json_safe(cell.value)
    v_val = cached_grid.get((cell.row, cell.column))
    if f_val is None and v_val is None and not cell.comment:
        return None
    item: dict = {"coord": cell.coordinate, "value": v_val}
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
    return item


def _slice_openpyxl_rows(
    ws_f, cached_grid: dict[tuple[int, int], object], opts: _ExcelReadOptions
) -> list[list[dict]]:
    if opts.cell_range:
        rows_iter = ws_f[opts.cell_range]
        if not isinstance(rows_iter, tuple):
            rows_iter = ((rows_iter,),)
        elif rows_iter and not isinstance(rows_iter[0], tuple):
            rows_iter = (rows_iter,)
        sliced_rows = list(rows_iter)
    else:
        min_r = 1 + opts.offset
        max_r = min(ws_f.max_row, opts.offset + opts.max_rows) if ws_f.max_row else 0
        sliced_rows = list(ws_f.iter_rows(min_row=min_r, max_row=max_r)) if max_r >= min_r else []

    cells_data = []
    for row in sliced_rows:
        row_cells = [
            entry
            for cell in row
            if (entry := _extract_cell_entry(cell, cached_grid, opts.include_styles)) is not None
        ]
        if row_cells:
            cells_data.append(row_cells)
    return cells_data


def _inspect_openpyxl_sheet(
    ws_f, ws_v, sname: str, opts: _ExcelReadOptions, error_cells: list[str]
) -> dict:
    sstate = getattr(ws_f, "sheet_state", None) or "visible"
    if not hasattr(ws_f, "merged_cells") or not hasattr(ws_f, "iter_rows"):
        return {
            "name": sname,
            "sheet_type": "chartsheet",
            **({"sheet_state": sstate} if sstate != "visible" else {}),
            "max_row": 0,
            "max_column": 0,
            "formula_count": 0,
            "uncached_formula_count": 0,
            "merged_ranges": [],
            "chart_count": 0,
        }
    cached_grid = _build_cached_grid(ws_v)
    sheet_formulas, sheet_uncached = _count_sheet_formulas(ws_f, sname, cached_grid, error_cells)
    sheet_entry: dict = {
        "name": sname,
        **({"sheet_state": sstate} if sstate != "visible" else {}),
        "max_row": ws_f.max_row,
        "max_column": ws_f.max_column,
        "formula_count": sheet_formulas,
        "uncached_formula_count": sheet_uncached,
        "merged_ranges": [str(r) for r in ws_f.merged_cells.ranges],
        "chart_count": len(getattr(ws_f, "_charts", [])),
    }
    if not opts.summary:
        cells_data = _slice_openpyxl_rows(ws_f, cached_grid, opts)
        sheet_entry["rows_returned"] = len(cells_data)
        sheet_entry["truncated"] = (not opts.cell_range) and (ws_f.max_row > opts.offset + opts.max_rows)
        sheet_entry["rows"] = cells_data
    return sheet_entry


def _read_excel(path: Path, opts: _ExcelReadOptions) -> dict:
    openpyxl = require_package("openpyxl")
    features = inspect_ooxml_features(path)
    wb_formulas = None
    wb_values = None
    try:
        wb_formulas = openpyxl.load_workbook(path, data_only=False, read_only=False)
        wb_values = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:  # pylint: disable=broad-exception-caught
        if wb_formulas is not None:
            wb_formulas.close()
        if wb_values is not None:
            wb_values.close()
        return _read_excel_xml_fallback(path, features, opts)
    try:
        target_sheets = _resolve_openpyxl_sheet_name(list(wb_formulas.sheetnames), opts.sheet_name)
        sheets_out = []
        total_formulas = 0
        uncached_formulas = 0
        error_cells: list[str] = []

        for sname in target_sheets:
            entry = _inspect_openpyxl_sheet(wb_formulas[sname], wb_values[sname], sname, opts, error_cells)
            total_formulas += entry["formula_count"]
            uncached_formulas += entry["uncached_formula_count"]
            sheets_out.append(entry)

        return {
            "format": "xlsx-summary" if opts.summary else "xlsx-model",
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
    **options,
) -> dict:
    """Read XLSX/XLSM/XLTX/CSV/TSV files programmatically with path resolution and security checks."""
    unknown = set(options) - _READ_OPTION_KEYS
    if unknown:
        bad = next(iter(sorted(unknown)))
        raise TypeError(f"read_file() got an unexpected keyword argument {bad!r}")
    opts = _ExcelReadOptions(
        summary=summary,
        sheet_name=sheet,
        cell_range=cell_range,
        max_rows=int(options.get("max_rows", 100)),
        offset=int(options.get("offset", 0)),
        include_styles=bool(options.get("include_styles", False)),
    )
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
    if suffix not in EXCEL_SUFFIXES | COMPAT_EXCEL_SUFFIXES | TABULAR_SUFFIXES:
        raise UnsupportedInputError(f"不支持的文件格式 {suffix}；仅支持 .xlsx/.xlsm/.xltx/.et/.ett/.xls/.csv/.tsv")

    if suffix in TABULAR_SUFFIXES:
        data = _read_tabular(path, summary=opts.summary, max_rows=opts.max_rows, offset=opts.offset)
    elif suffix in COMPAT_EXCEL_SUFFIXES:
        with prepare_et_workbook(path, for_edit=False) as prep:
            data = _read_excel(prep.path, opts)
            data["file"] = path.name
            data["source_format"] = suffix.lstrip(".")
            data["conversion_backend"] = prep.backend
            if prep.warning:
                data["warnings"] = [prep.warning]
    else:
        data = _read_excel(path, opts)
    if resolved_file:
        data["resolved_file"] = resolved_file
    return data


# Compatibility alias for callers writing `from read_xlsx import read_xlsx`
read_xlsx = read_file


def _build_read_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, nargs="?", help="input .xlsx, .xlsm, .xltx, .et, .ett, .csv, or .tsv file")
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
    return parser


def _execute_read_cli(args: argparse.Namespace) -> int:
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
        text = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n"
    else:
        text = json.dumps(data, ensure_ascii=False, separators=(",", ":"), allow_nan=False) + "\n"
    if 0 < args.max_output_chars < len(text) and not args.output:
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


def main(argv: list[str] | None = None) -> int:
    """CLI entry point for safe spreadsheet inspection, extraction, and archiving."""
    parser = _build_read_parser()
    args = parser.parse_args(argv)
    if args.check:
        if any((args.input, args.output, args.delivery, args.summary, args.sheet, args.cell_range)):
            parser.error("--check requires a standalone call")
        return _check_reader()

    if args.input is None:
        parser.error("input is required unless --check is used")
    if args.delivery and args.output is None:
        parser.error("--delivery requires -o")

    try:
        return _execute_read_cli(args)
    except (UnsupportedInputError, UnsupportedETError) as exc:
        if args.format == "json":
            print(json.dumps({"status": "unsupported", "message": str(exc)}, ensure_ascii=False))
        else:
            print("unsupported: " + str(exc), file=sys.stderr)
        return 1
    except DependencyError as exc:
        print(json.dumps({"status": "error", "error_code": "DEPENDENCY_ERROR", "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1
    except Exception as exc:  # pylint: disable=broad-exception-caught
        print(json.dumps({"status": "error", "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
