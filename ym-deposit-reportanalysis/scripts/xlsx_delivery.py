"""Unified XLSX/CSV/TSV building, editing, verification, recalculation, and mandatory archiving."""

from __future__ import annotations

import csv
import datetime
import os
from pathlib import Path
import re
import secrets
import shutil
import stat
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import bootstrap, require_package

bootstrap()

from archive_delivery import (
    choose_delivery_output,
    finalize_delivery,
    validate_delivery_output,
    validate_input_path,
    validate_output_path,
)
from artifact_files import _paths_alias
import recalc as recalc_mod

EXCEL_SUFFIXES = frozenset({".xlsx", ".xlsm", ".xltx"})
TABULAR_SUFFIXES = frozenset({".csv", ".tsv"})
SPREADSHEET_SUFFIXES = EXCEL_SUFFIXES | TABULAR_SUFFIXES

FORBIDDEN_FUNCTIONS = ("XLOOKUP", "XMATCH", "SORT", "FILTER", "UNIQUE", "SEQUENCE")
PREFIX_REQUIRED_FUNCTIONS = ("TEXTJOIN", "CONCAT", "IFS", "SWITCH", "MAXIFS", "MINIFS")
_FORBIDDEN_FUNC_RE = re.compile(
    r"(?<![A-Z0-9_.])(" + "|".join(FORBIDDEN_FUNCTIONS) + r")\s*\("
)
_BARE_PREFIX_FUNC_RE = re.compile(
    r"(?<![A-Z0-9_.])(" + "|".join(PREFIX_REQUIRED_FUNCTIONS) + r")\s*\("
)
_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/?*\[\]:]")
_EXCEL_ERROR_TOKENS = ("#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NULL!", "#NUM!", "#N/A")

FINANCIAL_COLORS = {
    "input": "0000FF",
    "formula": "000000",
    "cross_sheet": "008000",
    "external": "FF0000",
}
ASSUMPTION_FILL_COLOR = "FFFF00"


def _strip_formula_strings(formula: str) -> str:
    """Remove string literals inside an Excel formula before static token inspection."""
    out: list[str] = []
    in_quote = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == '"':
            if in_quote and i + 1 < len(formula) and formula[i + 1] == '"':
                i += 2
                continue
            in_quote = not in_quote
            out.append(" ")
        elif not in_quote:
            out.append(ch)
        i += 1
    return "".join(out)


def validate_formula_text(formula: str) -> str:
    """Reject empty, unbalanced, or LibreOffice-incompatible Excel formulas."""
    if not isinstance(formula, str) or not formula.startswith("=") or len(formula.strip()) <= 1:
        raise ValueError(f"Formula must be a non-empty string starting with '=': {formula!r}")
    stripped = _strip_formula_strings(formula)
    upper = stripped.upper()
    forbidden = _FORBIDDEN_FUNC_RE.search(upper)
    if forbidden:
        raise ValueError(
            f"Forbidden dynamic-array/unsupported function {forbidden.group(1)} in formula {formula!r}; "
            "use INDEX/MATCH for lookups and Python for sorting/filtering/deduplication"
        )
    bare_prefixed = _BARE_PREFIX_FUNC_RE.search(upper)
    if bare_prefixed:
        fn = bare_prefixed.group(1)
        raise ValueError(
            f"Post-2007 function {fn} must be written with '_xlfn.' prefix (_xlfn.{fn}) in {formula!r}"
        )
    depth = 0
    for ch in stripped:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                raise ValueError(f"Unbalanced brackets in formula: {formula!r}")
    if depth != 0:
        raise ValueError(f"Unbalanced brackets in formula: {formula!r}")
    return formula


def validate_number_format(fmt: str) -> str:
    """Reject malformed Excel number formats such as unclosed double quotes."""
    if not isinstance(fmt, str) or not fmt:
        raise ValueError(f"number_format must be a non-empty string: {fmt!r}")
    in_quotes = False
    i = 0
    while i < len(fmt):
        ch = fmt[i]
        if not in_quotes and ch == "\\":
            i += 2
            continue
        if ch == '"':
            in_quotes = not in_quotes
        i += 1
    if in_quotes:
        raise ValueError(f"Unclosed double quote in number_format: {fmt!r}")
    return fmt


def validate_sheet_name(name: str) -> str:
    if not isinstance(name, str) or not name or not name.strip():
        raise ValueError("Sheet name must be a non-empty string")
    if len(name) > 31:
        raise ValueError(f"Sheet name exceeds 31 characters ({len(name)}): {name!r}")
    if _INVALID_SHEET_CHARS_RE.search(name):
        raise ValueError(f"Sheet name contains forbidden Excel characters: {name!r}")
    if name.startswith("'") or name.endswith("'"):
        raise ValueError(f"Sheet name cannot start or end with an apostrophe: {name!r}")
    return name


def inspect_ooxml_features(path: Path) -> dict:
    """Inspect an Excel ZIP package for drawings/shapes, slicers, long sheet names, and defined names."""
    features = {
        "zip_crc": False,
        "has_drawings_shapes": False,
        "has_slicers": False,
        "long_sheet_names": [],
        "bad_defined_names": [],
        "sheet_names": [],
    }
    with zipfile.ZipFile(path, "r") as zf:
        bad_member = zf.testzip()
        if bad_member is not None:
            raise ValueError(f"Corrupt ZIP member {bad_member!r} in {path}")
        raw_names = zf.namelist()
        norm_to_raw = {
            name.replace("\\", "/").lstrip("./").lower(): name
            for name in raw_names
        }
        for required in ("[content_types].xml", "_rels/.rels", "xl/workbook.xml"):
            if required not in norm_to_raw:
                raise ValueError(f"Missing required OOXML package part {required!r}")
        features["zip_crc"] = True

        for norm, raw_name in norm_to_raw.items():
            if norm.startswith("xl/drawings/") and norm.endswith(".xml"):
                raw = zf.read(raw_name)
                if b"<xdr:sp " in raw or b"<xdr:sp>" in raw:
                    features["has_drawings_shapes"] = True
            if norm.startswith("xl/slicers/"):
                features["has_slicers"] = True

        wb_root = ET.fromstring(zf.read(norm_to_raw["xl/workbook.xml"]))
        for elem in wb_root.iter():
            tag = elem.tag.rsplit("}", 1)[-1]
            if tag == "sheet":
                sheet_name = elem.get("name", "")
                features["sheet_names"].append(sheet_name)
                if len(sheet_name) > 31:
                    features["long_sheet_names"].append(sheet_name)
            elif tag == "definedName":
                text = (elem.text or "").lstrip()
                if text.startswith("="):
                    features["bad_defined_names"].append(elem.get("name", "<unnamed>"))
    return features


def _collect_inherited_errors(source_path: Path) -> set[str]:
    """Read pre-existing error cell coordinates from an uploaded workbook."""
    if source_path.suffix.lower() not in EXCEL_SUFFIXES:
        return set()
    openpyxl = require_package("openpyxl")
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    inherited: set[str] = set()
    wb = openpyxl.load_workbook(source_path, data_only=True, read_only=True)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    if isinstance(val, str) and any(tok in val for tok in _EXCEL_ERROR_TOKENS):
                        inherited.add(f"{name}!{get_column_letter(c_idx)}{r_idx}")
    finally:
        wb.close()
    return inherited


def verify_spreadsheet(
    path: Path,
    *,
    recalc_formulas: bool = False,
    recalc_timeout: int = 30,
    source_path: Path | None = None,
    allow_inherited_errors: bool = False,
) -> dict:
    """Verify ZIP/OOXML integrity, recalculate formulas, and ensure zero new formula errors."""
    path = Path(path)
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError(f"Output spreadsheet is missing or empty: {path}")

    suffix = path.suffix.lower()
    if suffix in TABULAR_SUFFIXES:
        delimiter = "\t" if suffix == ".tsv" else ","
        raw = path.read_bytes()
        text = raw.decode("utf-8-sig")
        rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
        if not rows:
            raise ValueError(f"Tabular output {path.name} contains no rows")
        return {
            "format": suffix.lstrip("."),
            "zip_crc": None,
            "rows": len(rows),
            "columns": max((len(r) for r in rows), default=0),
            "recalc": {"status": "not_applicable", "total_formulas": 0, "total_errors": 0},
            "warnings": [],
        }

    if suffix not in EXCEL_SUFFIXES:
        raise ValueError(f"Unsupported spreadsheet format: {path.suffix}")

    features = inspect_ooxml_features(path)
    if features["long_sheet_names"]:
        raise ValueError(f"Sheet name(s) exceed 31 characters: {features['long_sheet_names']}")
    if features["bad_defined_names"]:
        raise ValueError(f"Defined name(s) must not start with '=': {features['bad_defined_names']}")

    warnings: list[str] = []
    if features["has_drawings_shapes"]:
        warnings.append("workbook-warning: workbook contains drawing shapes/textboxes under xl/drawings/")
    if features["has_slicers"]:
        warnings.append("workbook-warning: workbook contains slicers under xl/slicers/")

    openpyxl = require_package("openpyxl")

    wb_check = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        if not wb_check.sheetnames:
            raise ValueError("Workbook has no worksheets")
        for sname in wb_check.sheetnames:
            ws = wb_check[sname]
            for row in ws.iter_rows():
                for cell in row:
                    nf = getattr(cell, "number_format", None)
                    if nf:
                        validate_number_format(nf)
    finally:
        wb_check.close()

    has_formulas = recalc_mod._has_formulas(str(path))
    if recalc_formulas:
        recalc_result = recalc_mod.recalc(str(path), timeout=recalc_timeout)
        if "error" in recalc_result:
            raise ValueError(f"Formula recalculation failed: {recalc_result['error']}")
    else:
        recalc_result = recalc_mod._report(str(path))
        if "error" in recalc_result:
            raise ValueError(f"Formula verification failed: {recalc_result['error']}")

    if recalc_result.get("not_computed"):
        nc = recalc_result["not_computed"]
        warnings.append(
            f"recalc-not-computed: {nc['count']} formula(s) could not be evaluated by LibreOffice "
            f"(locations sample: {nc.get('locations', [])[:10]})"
        )

    total_errors = recalc_result.get("total_errors", 0)
    if total_errors > 0:
        if allow_inherited_errors and source_path is not None:
            inherited = _collect_inherited_errors(Path(source_path))
            new_errors: dict[str, list[str]] = {}
            for err_type, info in recalc_result.get("error_summary", {}).items():
                locs = info.get("locations", [])
                unexplained = [loc for loc in locs if loc not in inherited]
                if info.get("locations_truncated"):
                    unexplained.append(f"...(+{info['locations_truncated']} truncated)")
                if unexplained:
                    new_errors[err_type] = unexplained
            if new_errors:
                raise ValueError(f"New formula errors detected after edit: {new_errors}")
            warnings.append(
                f"inherited-formula-errors: preserved {total_errors} pre-existing error(s) verified against original"
            )
        else:
            raise ValueError(
                f"Workbook contains {total_errors} formula error(s): {recalc_result.get('error_summary', {})}"
            )

    wb_values = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheet_count = len(wb_values.sheetnames)
    finally:
        wb_values.close()

    return {
        "format": suffix.lstrip("."),
        "zip_crc": True,
        "sheet_count": sheet_count,
        "has_formulas": has_formulas,
        "has_drawings_shapes": features["has_drawings_shapes"],
        "has_slicers": features["has_slicers"],
        "recalc": recalc_result,
        "warnings": warnings,
    }


def _display_width(value: object) -> int:
    if value is None:
        return 0
    text = str(value)
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 127 else 1
    return width


def _parse_color(color: str) -> str:
    cleaned = color.strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?", cleaned):
        raise ValueError(f"Invalid hex color: {color!r}")
    return cleaned.upper()


def _build_font(font_spec: dict | None, base_name: str, base_size: int):
    from openpyxl.styles import Font

    if not font_spec:
        return Font(name=base_name, size=base_size)
    kwargs: dict = {
        "name": font_spec.get("name", base_name),
        "size": font_spec.get("size", base_size),
    }
    if "bold" in font_spec:
        kwargs["bold"] = bool(font_spec["bold"])
    if "italic" in font_spec:
        kwargs["italic"] = bool(font_spec["italic"])
    if "underline" in font_spec:
        kwargs["underline"] = font_spec["underline"]
    if "color" in font_spec and font_spec["color"]:
        kwargs["color"] = _parse_color(font_spec["color"])
    return Font(**kwargs)


def _build_fill(fill_spec: dict | str | None):
    from openpyxl.styles import PatternFill

    if not fill_spec:
        return None
    if isinstance(fill_spec, str):
        color = _parse_color(fill_spec)
        return PatternFill(start_color=color, end_color=color, fill_type="solid")
    if isinstance(fill_spec, dict) and fill_spec.get("color"):
        color = _parse_color(fill_spec["color"])
        return PatternFill(
            start_color=color,
            end_color=color,
            fill_type=fill_spec.get("type", "solid"),
        )
    raise ValueError(f"Invalid fill specification: {fill_spec!r}")


def _build_alignment(align_spec: dict | None):
    from openpyxl.styles import Alignment

    if not align_spec:
        return None
    allowed = {"horizontal", "vertical", "wrap_text", "indent", "text_rotation"}
    kwargs = {k: v for k, v in align_spec.items() if k in allowed}
    return Alignment(**kwargs)


def _build_border(border_spec: dict | str | None):
    from openpyxl.styles import Border, Side

    if not border_spec:
        return None
    if border_spec == "thin":
        side = Side(style="thin", color="D0D7DE")
        return Border(left=side, right=side, top=side, bottom=side)
    if border_spec == "total":
        return Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))
    if isinstance(border_spec, dict):
        kwargs = {}
        for edge in ("left", "right", "top", "bottom"):
            if edge in border_spec and border_spec[edge]:
                val = border_spec[edge]
                if isinstance(val, str):
                    kwargs[edge] = Side(style=val)
                elif isinstance(val, dict):
                    kwargs[edge] = Side(style=val.get("style", "thin"), color=_parse_color(val.get("color", "000000")))
        return Border(**kwargs)
    raise ValueError(f"Invalid border specification: {border_spec!r}")


def _parse_value(val: object):
    if isinstance(val, dict) and "date" in val:
        return datetime.date.fromisoformat(val["date"])
    if isinstance(val, dict) and "datetime" in val:
        return datetime.datetime.fromisoformat(val["datetime"])
    return val


def _apply_cell_spec(cell, raw_spec: object, *, base_font_name: str, base_font_size: int, financial_model: bool, preserve_style: bool = False):
    from openpyxl.comments import Comment
    from openpyxl.worksheet.cell_range import CellRange

    if not isinstance(raw_spec, dict) or ("date" in raw_spec or "datetime" in raw_spec):
        val = _parse_value(raw_spec)
        if isinstance(val, str) and val.startswith("="):
            validate_formula_text(val)
        cell.value = val
        if not preserve_style:
            cell.font = _build_font(None, base_font_name, base_font_size)
        return

    formula = raw_spec.get("formula")
    if formula is not None:
        validate_formula_text(formula)
        cell.value = formula
    elif "value" in raw_spec:
        val = _parse_value(raw_spec["value"])
        if isinstance(val, str) and val.startswith("="):
            validate_formula_text(val)
        cell.value = val

    if "number_format" in raw_spec and raw_spec["number_format"] is not None:
        cell.number_format = validate_number_format(raw_spec["number_format"])

    role = raw_spec.get("role")
    font_spec = dict(raw_spec.get("font") or {})
    fill_spec = raw_spec.get("fill")
    if financial_model or role:
        if role in FINANCIAL_COLORS and "color" not in font_spec:
            font_spec["color"] = FINANCIAL_COLORS[role]
        elif role == "assumption":
            font_spec.setdefault("color", FINANCIAL_COLORS["input"])
            if fill_spec is None:
                fill_spec = ASSUMPTION_FILL_COLOR
        elif formula is not None and "color" not in font_spec:
            font_spec["color"] = FINANCIAL_COLORS["formula"]

    for attr in ("bold", "italic", "size", "color", "name"):
        if attr in raw_spec and attr not in font_spec:
            font_spec[attr] = raw_spec[attr]

    if font_spec or not preserve_style:
        if preserve_style and cell.font:
            merged_font = {
                "name": font_spec.get("name", cell.font.name or base_font_name),
                "size": font_spec.get("size", cell.font.size or base_font_size),
                "bold": font_spec.get("bold", cell.font.bold),
                "italic": font_spec.get("italic", cell.font.italic),
            }
            if "color" in font_spec:
                merged_font["color"] = font_spec["color"]
            elif cell.font.color and cell.font.color.rgb:
                rgb = str(cell.font.color.rgb)
                if len(rgb) in (6, 8) and rgb != "00000000":
                    merged_font["color"] = rgb[-6:]
            cell.font = _build_font(merged_font, base_font_name, base_font_size)
        else:
            cell.font = _build_font(font_spec, base_font_name, base_font_size)

    if fill_spec is not None:
        cell.fill = _build_fill(fill_spec)
    if "alignment" in raw_spec and raw_spec["alignment"] is not None:
        cell.alignment = _build_alignment(raw_spec["alignment"])
    if "border" in raw_spec and raw_spec["border"] is not None:
        cell.border = _build_border(raw_spec["border"])
    if "comment" in raw_spec and raw_spec["comment"]:
        author = raw_spec.get("comment_author", "XLSX Skill")
        cell.comment = Comment(str(raw_spec["comment"]), str(author))


def _parse_range_bounds(ws, range_spec: str | dict):
    from openpyxl.chart import Reference
    from openpyxl.utils import range_boundaries

    if isinstance(range_spec, str):
        sheet_part = ws
        ref = range_spec
        if "!" in range_spec:
            sname, ref = range_spec.split("!", 1)
            sname = sname.strip("'")
            sheet_part = ws.parent[sname]
        min_col, min_row, max_col, max_row = range_boundaries(ref)
        return Reference(sheet_part, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)
    if isinstance(range_spec, dict):
        target_ws = ws.parent[range_spec["sheet"]] if "sheet" in range_spec else ws
        return Reference(
            target_ws,
            min_col=int(range_spec["min_col"]),
            min_row=int(range_spec["min_row"]),
            max_col=int(range_spec.get("max_col", range_spec["min_col"])),
            max_row=int(range_spec.get("max_row", range_spec["min_row"])),
        )
    raise ValueError(f"Invalid chart range specification: {range_spec!r}")


def _add_chart(ws, chart_spec: dict) -> None:
    from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart
    from openpyxl.chart.axis import DateAxis

    ctype = str(chart_spec.get("type", "bar")).lower()
    if ctype in ("bar", "col", "column"):
        chart = BarChart()
        chart.type = "bar" if ctype == "bar" else "col"
    elif ctype == "line":
        chart = LineChart()
    elif ctype == "pie":
        chart = PieChart()
    elif ctype == "doughnut":
        chart = DoughnutChart()
    else:
        raise ValueError(f"Unsupported chart type: {ctype!r}")

    if chart_spec.get("date_axis") and ctype not in ("pie", "doughnut"):
        chart.x_axis = DateAxis(crossAx=100)
        chart.y_axis.crossAx = 500

    # Mandatory openpyxl chart rules to prevent title/legend overlap, rounded corners, or missing axes.
    chart.roundedCorners = False
    if chart_spec.get("title"):
        chart.title = str(chart_spec["title"])
        chart.title.overlay = False
    if chart.legend is not None:
        chart.legend.overlay = False
    if ctype not in ("pie", "doughnut"):
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        if chart_spec.get("x_title"):
            chart.x_axis.title = str(chart_spec["x_title"])
            chart.x_axis.title.overlay = False
        if chart_spec.get("y_title"):
            chart.y_axis.title = str(chart_spec["y_title"])
            chart.y_axis.title.overlay = False

    data_ref = _parse_range_bounds(ws, chart_spec["data_range"])
    chart.add_data(data_ref, titles_from_data=bool(chart_spec.get("titles_from_data", True)))
    if chart_spec.get("categories_range"):
        cats_ref = _parse_range_bounds(ws, chart_spec["categories_range"])
        chart.set_categories(cats_ref)
    if chart_spec.get("width"):
        chart.width = float(chart_spec["width"])
    if chart_spec.get("height"):
        chart.height = float(chart_spec["height"])

    position = str(chart_spec.get("position", "E2"))
    ws.add_chart(chart, position)


def _auto_fit_columns(ws, explicit_widths: dict | None = None) -> None:
    from openpyxl.utils import get_column_letter

    explicit_widths = explicit_widths or {}
    for col_cells in ws.columns:
        col_idx = col_cells[0].column
        col_letter = get_column_letter(col_idx)
        if col_letter in explicit_widths:
            ws.column_dimensions[col_letter].width = float(explicit_widths[col_letter])
            continue
        max_w = 0
        for cell in col_cells:
            val = cell.value
            if isinstance(val, str) and val.startswith("="):
                max_w = max(max_w, 12)
            elif val is not None:
                max_w = max(max_w, _display_width(val))
        if max_w > 0:
            ws.column_dimensions[col_letter].width = min(max(max_w + 4, 10), 50)
    for col_letter, width in explicit_widths.items():
        ws.column_dimensions[str(col_letter)].width = float(width)


def _normalize_create_sheets(spec: dict) -> list[dict]:
    if "sheets" in spec:
        sheets = spec["sheets"]
        if not isinstance(sheets, list) or not sheets:
            raise ValueError("'sheets' must be a non-empty list")
        return sheets
    if any(k in spec for k in ("columns", "headers", "rows", "cells")):
        return [{
            "name": spec.get("sheet_name", "Sheet1"),
            "columns": spec.get("columns", spec.get("headers")),
            "rows": spec.get("rows", []),
            "cells": spec.get("cells", []),
            "merges": spec.get("merges", []),
            "column_widths": spec.get("column_widths"),
            "row_heights": spec.get("row_heights"),
            "freeze_panes": spec.get("freeze_panes"),
            "auto_filter": spec.get("auto_filter"),
            "charts": spec.get("charts", []),
            "gridlines": spec.get("gridlines"),
        }]
    raise ValueError("Specification must contain 'sheets' or 'columns'/'rows'/'cells'")


def build_workbook_from_spec(spec: dict, dest_path: Path) -> Path:
    """Validate spec and write an Excel (.xlsx/.xltx) or tabular (.csv/.tsv) file to dest_path."""
    if not isinstance(spec, dict):
        raise ValueError("Spreadsheet specification must be a JSON object")

    dest_path = Path(dest_path)
    suffix = dest_path.suffix.lower()
    sheets_spec = _normalize_create_sheets(spec)

    if suffix in TABULAR_SUFFIXES:
        if len(sheets_spec) != 1:
            raise ValueError("CSV/TSV output supports exactly one sheet")
        sheet = sheets_spec[0]
        if sheet.get("charts") or sheet.get("merges") or sheet.get("cells"):
            raise ValueError("CSV/TSV output does not support charts, merges, or arbitrary cell coordinates")
        delimiter = "\t" if suffix == ".tsv" else ","
        headers = sheet.get("columns") or sheet.get("headers")
        rows = sheet.get("rows") or []
        with dest_path.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle, delimiter=delimiter)
            if headers is not None:
                writer.writerow(headers)
            for row in rows:
                if any(isinstance(c, dict) and "formula" in c for c in row):
                    raise ValueError("CSV/TSV output does not support Excel formulas")
                writer.writerow([c.get("value") if isinstance(c, dict) else c for c in row])
        return dest_path

    if suffix not in {".xlsx", ".xltx"}:
        raise ValueError(f"Unsupported creation format {suffix!r}; use .xlsx, .xltx, .csv, or .tsv")

    openpyxl = require_package("openpyxl")
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    font_cfg = spec.get("font") or {}
    base_font_name = str(font_cfg.get("name", "Arial"))
    base_font_size = int(font_cfg.get("size", 10))
    financial_model = bool(spec.get("financial_model", False))

    wb = openpyxl.Workbook()
    if suffix == ".xltx":
        wb.template = True

    seen_names: set[str] = set()
    for idx, sheet_cfg in enumerate(sheets_spec):
        if not isinstance(sheet_cfg, dict):
            raise ValueError(f"sheets[{idx}] must be an object")
        sname = validate_sheet_name(str(sheet_cfg.get("name", f"Sheet{idx + 1}")))
        if sname.casefold() in seen_names:
            raise ValueError(f"Duplicate sheet name (case-insensitive): {sname!r}")
        seen_names.add(sname.casefold())

        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = sname

        start_row = int(sheet_cfg.get("start_row", 1))
        start_col = int(sheet_cfg.get("start_col", 1))
        headers = sheet_cfg.get("columns") if "columns" in sheet_cfg else sheet_cfg.get("headers")
        rows = sheet_cfg.get("rows") or []

        cur_row = start_row
        if headers is not None:
            if not isinstance(headers, list) or not headers:
                raise ValueError(f"Sheet {sname!r} headers/columns must be a non-empty list")
            cleaned_headers = [str(h) if h is not None else "" for h in headers]
            if sheet_cfg.get("auto_filter") and (
                any(not h.strip() for h in cleaned_headers)
                or len({h.casefold() for h in cleaned_headers}) != len(cleaned_headers)
            ):
                raise ValueError(f"Sheet {sname!r} with auto_filter cannot have empty or duplicate headers")
            for offset, h in enumerate(headers):
                cell = ws.cell(row=cur_row, column=start_col + offset)
                default_header = h if isinstance(h, dict) else {
                    "value": h,
                    "bold": True,
                    "fill": "E9ECEF",
                    "border": "thin",
                    "alignment": {"horizontal": "center", "vertical": "center"},
                }
                _apply_cell_spec(cell, default_header, base_font_name=base_font_name, base_font_size=base_font_size, financial_model=financial_model)
            cur_row += 1

        max_cols = len(headers) if headers else 0
        for r_idx, row in enumerate(rows):
            if not isinstance(row, list):
                raise ValueError(f"Sheet {sname!r} row {r_idx} must be a list")
            max_cols = max(max_cols, len(row))
            for c_idx, cell_val in enumerate(row):
                cell = ws.cell(row=cur_row + r_idx, column=start_col + c_idx)
                _apply_cell_spec(cell, cell_val, base_font_name=base_font_name, base_font_size=base_font_size, financial_model=financial_model)

        for item in sheet_cfg.get("cells") or []:
            if not isinstance(item, dict) or not item.get("cell"):
                raise ValueError(f"Sheet {sname!r} cell entry must include 'cell' coordinate")
            target = ws[str(item["cell"])]
            _apply_cell_spec(target, item, base_font_name=base_font_name, base_font_size=base_font_size, financial_model=financial_model)

        for merge_range in sheet_cfg.get("merges") or []:
            ws.merge_cells(str(merge_range))

        if sheet_cfg.get("freeze_panes"):
            ws.freeze_panes = str(sheet_cfg["freeze_panes"])

        if sheet_cfg.get("auto_filter"):
            af = sheet_cfg["auto_filter"]
            if af is True and max_cols > 0:
                end_row = cur_row + len(rows) - 1
                end_col_letter = get_column_letter(start_col + max_cols - 1)
                start_col_letter = get_column_letter(start_col)
                ws.auto_filter.ref = f"{start_col_letter}{start_row}:{end_col_letter}{max(end_row, start_row)}"
            elif isinstance(af, str):
                ws.auto_filter.ref = af

        if sheet_cfg.get("gridlines") is not None:
            ws.views.sheetView[0].showGridLines = bool(sheet_cfg["gridlines"])

        for row_num, height in (sheet_cfg.get("row_heights") or {}).items():
            ws.row_dimensions[int(row_num)].height = float(height)

        col_widths = sheet_cfg.get("column_widths")
        if col_widths != "none":
            _auto_fit_columns(ws, col_widths if isinstance(col_widths, dict) else None)

        for chart_spec in sheet_cfg.get("charts") or []:
            _add_chart(ws, chart_spec)

    wb.save(dest_path)
    return dest_path


def edit_workbook_from_spec(
    source_path: Path,
    dest_path: Path,
    spec: dict,
    *,
    allow_drop_shapes: bool = False,
) -> Path:
    """Apply structured edits to an existing workbook or CSV/TSV without mutating the source."""
    if not isinstance(spec, dict):
        raise ValueError("Edit specification must be a JSON object")
    source_path = validate_input_path(Path(source_path))
    dest_path = Path(dest_path)
    src_suffix = source_path.suffix.lower()
    dst_suffix = dest_path.suffix.lower()

    if src_suffix in TABULAR_SUFFIXES:
        delimiter = "\t" if src_suffix == ".tsv" else ","
        raw = source_path.read_bytes().decode("utf-8-sig")
        table = list(csv.reader(raw.splitlines(), delimiter=delimiter))
        headers = table[0] if table else []
        rows = table[1:] if len(table) > 1 else []
        create_spec = {
            "sheet_name": spec.get("sheet_name", "Sheet1"),
            "columns": spec.get("columns", headers or None),
            "rows": spec.get("rows", rows),
            "cells": spec.get("cells", []),
            "font": spec.get("font"),
            "financial_model": spec.get("financial_model", False),
        }
        return build_workbook_from_spec(create_spec, dest_path)

    if src_suffix not in EXCEL_SUFFIXES:
        raise ValueError(f"Unsupported source format for edit: {source_path.suffix}")
    if dst_suffix not in EXCEL_SUFFIXES:
        raise ValueError(f"Edited Excel workbook must save to .xlsx/.xlsm/.xltx, got {dest_path.suffix}")

    features = inspect_ooxml_features(source_path)
    if (features["has_drawings_shapes"] or features["has_slicers"]) and not allow_drop_shapes:
        raise ValueError(
            "Source workbook contains shapes/textboxes (xl/drawings/) or slicers (xl/slicers/) "
            "that openpyxl would drop on save; pass allow_drop_shapes=True to proceed or edit sheet XML directly"
        )

    openpyxl = require_package("openpyxl")
    MergedCell = require_package("openpyxl.cell.cell", package_name="openpyxl").MergedCell
    from copy import copy as copy_style

    keep_vba = src_suffix == ".xlsm" or dst_suffix == ".xlsm"
    try:
        wb = openpyxl.load_workbook(
            source_path,
            keep_vba=keep_vba,
            rich_text=True,
        )
    except TypeError:
        wb = openpyxl.load_workbook(
            source_path,
            keep_vba=keep_vba,
        )
    if dst_suffix == ".xltx":
        wb.template = True

    font_cfg = spec.get("font") or {}
    base_font_name = str(font_cfg.get("name", "Arial"))
    base_font_size = int(font_cfg.get("size", 10))
    financial_model = bool(spec.get("financial_model", False))

    for item in spec.get("add_sheets") or []:
        sname = validate_sheet_name(str(item["name"]))
        if sname in wb.sheetnames:
            raise ValueError(f"Sheet already exists: {sname!r}")
        wb.create_sheet(title=sname, index=item.get("index"))

    for old_name, new_name in (spec.get("rename_sheets") or {}).items():
        if old_name not in wb.sheetnames:
            raise ValueError(f"Sheet not found for rename: {old_name!r}")
        wb[old_name].title = validate_sheet_name(str(new_name))

    for del_name in spec.get("delete_sheets") or []:
        if del_name not in wb.sheetnames:
            raise ValueError(f"Sheet not found for delete: {del_name!r}")
        if len(wb.sheetnames) <= 1:
            raise ValueError("Cannot delete the only worksheet in a workbook")
        del wb[del_name]

    def _get_sheet(entry: dict):
        name = entry.get("sheet") or spec.get("default_sheet") or wb.active.title
        if name not in wb.sheetnames:
            raise ValueError(f"Worksheet not found: {name!r}")
        return wb[name]

    for op in spec.get("insert_rows") or []:
        ws = _get_sheet(op)
        ws.insert_rows(int(op["idx"]), amount=int(op.get("amount", 1)))
    for op in spec.get("delete_rows") or []:
        ws = _get_sheet(op)
        ws.delete_rows(int(op["idx"]), amount=int(op.get("amount", 1)))
    for op in spec.get("insert_cols") or []:
        ws = _get_sheet(op)
        ws.insert_cols(int(op["idx"]), amount=int(op.get("amount", 1)))
    for op in spec.get("delete_cols") or []:
        ws = _get_sheet(op)
        ws.delete_cols(int(op["idx"]), amount=int(op.get("amount", 1)))

    for item in spec.get("set_cells") or []:
        ws = _get_sheet(item)
        cell = ws[str(item["cell"])]
        if isinstance(cell, MergedCell):
            raise ValueError(
                f"Target {ws.title}!{cell.coordinate} is inside a merged range; write only the top-left anchor cell"
            )
        preserve = bool(item.get("preserve_style", True))
        _apply_cell_spec(
            cell,
            item,
            base_font_name=base_font_name,
            base_font_size=base_font_size,
            financial_model=financial_model,
            preserve_style=preserve,
        )

    for block in spec.get("append_rows") or []:
        ws = _get_sheet(block)
        copy_prev = bool(block.get("copy_previous_style", True))
        for row_vals in block.get("rows") or []:
            next_row = ws.max_row + 1
            prev_row = next_row - 1
            for col_idx, val in enumerate(row_vals, start=int(block.get("start_col", 1))):
                cell = ws.cell(row=next_row, column=col_idx)
                if copy_prev and prev_row >= 1:
                    prev_cell = ws.cell(row=prev_row, column=col_idx)
                    if prev_cell.has_style:
                        cell.font = copy_style(prev_cell.font)
                        cell.fill = copy_style(prev_cell.fill)
                        cell.border = copy_style(prev_cell.border)
                        cell.alignment = copy_style(prev_cell.alignment)
                        cell.number_format = prev_cell.number_format
                _apply_cell_spec(
                    cell,
                    val,
                    base_font_name=base_font_name,
                    base_font_size=base_font_size,
                    financial_model=financial_model,
                    preserve_style=copy_prev,
                )

    for col_op in spec.get("add_columns") or []:
        ws = _get_sheet(col_op)
        start_col = int(col_op.get("start_col") or (ws.max_column + 1))
        header_row = int(col_op.get("header_row", 1))
        headers = col_op.get("headers") or []
        col_rows = col_op.get("rows") or []
        copy_adj = bool(col_op.get("copy_adjacent_style", True))
        for offset, h in enumerate(headers):
            c_idx = start_col + offset
            cell = ws.cell(row=header_row, column=c_idx)
            if copy_adj and c_idx > 1:
                adj = ws.cell(row=header_row, column=c_idx - 1)
                if adj.has_style:
                    cell.font = copy_style(adj.font)
                    cell.fill = copy_style(adj.fill)
                    cell.border = copy_style(adj.border)
                    cell.alignment = copy_style(adj.alignment)
            _apply_cell_spec(cell, h, base_font_name=base_font_name, base_font_size=base_font_size, financial_model=financial_model, preserve_style=copy_adj)
        for r_offset, row_vals in enumerate(col_rows, start=header_row + (1 if headers else 0)):
            vals = row_vals if isinstance(row_vals, list) else [row_vals]
            for offset, val in enumerate(vals):
                c_idx = start_col + offset
                cell = ws.cell(row=r_offset, column=c_idx)
                if copy_adj and c_idx > 1:
                    adj = ws.cell(row=r_offset, column=c_idx - 1)
                    if adj.has_style:
                        cell.font = copy_style(adj.font)
                        cell.fill = copy_style(adj.fill)
                        cell.border = copy_style(adj.border)
                        cell.alignment = copy_style(adj.alignment)
                        cell.number_format = adj.number_format
                _apply_cell_spec(cell, val, base_font_name=base_font_name, base_font_size=base_font_size, financial_model=financial_model, preserve_style=copy_adj)

    for w_op in spec.get("set_column_widths") or []:
        ws = _get_sheet(w_op)
        for col_letter, width in (w_op.get("widths") or {}).items():
            ws.column_dimensions[str(col_letter)].width = float(width)

    for chart_spec in spec.get("add_charts") or []:
        ws = _get_sheet(chart_spec)
        _add_chart(ws, chart_spec)

    wb.save(dest_path)
    return dest_path


def _publish_and_archive(
    staged_path: Path,
    output_name: str,
    *,
    protected_inputs=(),
    status: str = "verified",
    recalc_formulas: bool = False,
    recalc_timeout: int = 30,
    source_path: Path | None = None,
    allow_inherited_errors: bool = False,
    auto_version: bool = False,
    remove_staged: bool = True,
) -> dict:
    """Verify (and recalc) staged file, atomically publish to ./<output>, and unconditionally archive."""
    protected = [Path(p) for p in protected_inputs]
    output_path = (
        choose_delivery_output(Path(output_name), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output_name, protected_inputs=protected)
    )
    verification = verify_spreadsheet(
        staged_path,
        recalc_formulas=recalc_formulas,
        recalc_timeout=recalc_timeout,
        source_path=source_path,
        allow_inherited_errors=allow_inherited_errors,
    )

    if output_path.exists():
        mode = stat.S_IMODE(output_path.stat().st_mode)
    else:
        umask = os.umask(0)
        os.umask(umask)
        mode = 0o666 & ~umask
    if hasattr(os, "chmod"):
        try:
            os.chmod(staged_path, mode)
        except OSError:
            pass

    if remove_staged:
        os.replace(staged_path, output_path)
    else:
        descriptor, temp_pub = tempfile.mkstemp(prefix=".xlsx-pub-", suffix=output_path.suffix, dir=".")
        try:
            with os.fdopen(descriptor, "wb") as dst, staged_path.open("rb") as src:
                shutil.copyfileobj(src, dst)
                dst.flush()
                os.fsync(dst.fileno())
            os.replace(temp_pub, output_path)
        except BaseException:
            if os.path.lexists(temp_pub):
                os.unlink(temp_pub)
            raise

    summary = finalize_delivery(output_path, protected, status=status)
    files = summary.get("files", [])
    summary["warnings"].extend(verification.pop("warnings", []))
    summary.update(
        output_dir=".",
        archive_output=files[0]["archive_output"] if files else None,
        verification=verification,
        verification_done=True,
        audit={"file": output_path.name, "total_errors": 0},
        recalc=verification.get("recalc"),
        zip_crc=verification.get("zip_crc"),
    )
    return summary


def create_workbook_delivery(
    spec: dict,
    output: str | Path,
    *,
    protected_inputs=(),
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
) -> dict:
    """Create a spreadsheet from spec, recalc/verify it, publish to ./, and automatically archive."""
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected_inputs)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected_inputs)
    )
    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=output_path.suffix, dir=".")
    os.close(fd)
    staged = Path(temp_name)
    try:
        build_workbook_from_spec(spec, staged)
        return _publish_and_archive(
            staged,
            output_path.name,
            protected_inputs=protected_inputs,
            status="verified",
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            auto_version=False,
            remove_staged=True,
        )
    finally:
        if staged.exists():
            staged.unlink()


def edit_workbook_delivery(
    source: str | Path,
    output: str | Path,
    spec: dict,
    *,
    protected_inputs=(),
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
    allow_inherited_errors: bool = False,
    allow_drop_shapes: bool = False,
) -> dict:
    """Edit an existing spreadsheet, protect original, recalc/verify, publish to ./, and archive."""
    source_path = validate_input_path(Path(source))
    protected = [source_path, *[Path(p) for p in protected_inputs]]
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=output_path.suffix, dir=".")
    os.close(fd)
    staged = Path(temp_name)
    try:
        edit_workbook_from_spec(source_path, staged, spec, allow_drop_shapes=allow_drop_shapes)
        return _publish_and_archive(
            staged,
            output_path.name,
            protected_inputs=protected,
            status="edited",
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            source_path=source_path,
            allow_inherited_errors=allow_inherited_errors,
            auto_version=False,
            remove_staged=True,
        )
    finally:
        if staged.exists():
            staged.unlink()


def convert_spreadsheet_delivery(
    source: str | Path,
    output: str | Path,
    *,
    protected_inputs=(),
    encoding: str | None = None,
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
) -> dict:
    """Convert between .csv/.tsv and .xlsx/.xltx, publish to ./, and automatically archive."""
    source_path = validate_input_path(Path(source))
    protected = [source_path, *[Path(p) for p in protected_inputs]]
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    src_suf = source_path.suffix.lower()
    dst_suf = output_path.suffix.lower()
    if src_suf not in SPREADSHEET_SUFFIXES or dst_suf not in SPREADSHEET_SUFFIXES:
        raise ValueError(f"Unsupported conversion: {src_suf} -> {dst_suf}")

    if src_suf in TABULAR_SUFFIXES:
        delim = "\t" if src_suf == ".tsv" else ","
        raw_bytes = source_path.read_bytes()
        decoded = None
        for enc in ([encoding] if encoding else ["utf-8-sig", "gb18030", "latin-1"]):
            try:
                decoded = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded is None:
            raise ValueError(f"Failed to decode {source_path} with standard encodings")
        rows = list(csv.reader(decoded.splitlines(), delimiter=delim))
        spec = {
            "sheets": [{
                "name": "Data",
                "columns": rows[0] if rows else ["Value"],
                "rows": rows[1:] if len(rows) > 1 else [],
                "freeze_panes": "A2" if rows else None,
            }]
        }
        return create_workbook_delivery(
            spec, output_path.name, protected_inputs=protected,
            recalc=recalc, recalc_timeout=recalc_timeout, auto_version=False,
        )

    openpyxl = require_package("openpyxl")

    wb = openpyxl.load_workbook(source_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        all_rows = [[cell.value for cell in row] for row in ws.iter_rows()]
    finally:
        wb.close()

    if dst_suf in TABULAR_SUFFIXES:
        spec = {
            "sheets": [{
                "name": "Data",
                "columns": all_rows[0] if all_rows else [],
                "rows": all_rows[1:] if len(all_rows) > 1 else [],
            }]
        }
        return create_workbook_delivery(
            spec, output_path.name, protected_inputs=protected,
            recalc=False, auto_version=False,
        )

    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=dst_suf, dir=".")
    os.close(fd)
    staged = Path(temp_name)
    try:
        wb_edit = openpyxl.load_workbook(source_path, keep_vba=(src_suf == ".xlsm" and dst_suf == ".xlsm"))
        if dst_suf == ".xltx":
            wb_edit.template = True
        wb_edit.save(staged)
        return _publish_and_archive(
            staged, output_path.name, protected_inputs=protected,
            status="verified", recalc_formulas=recalc, recalc_timeout=recalc_timeout,
            source_path=source_path, allow_inherited_errors=True, remove_staged=True,
        )
    finally:
        if staged.exists():
            staged.unlink()


def save_workbook_delivery(
    wb,
    output: str | Path,
    *,
    protected_inputs=(),
    source_path: str | Path | None = None,
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
    allow_inherited_errors: bool = False,
) -> dict:
    """Drop-in replacement for wb.save(): recalc, verify, atomically publish, and archive."""
    protected = [Path(p) for p in protected_inputs]
    if source_path is not None:
        src = validate_input_path(Path(source_path))
        if not any(_paths_alias(src, p) for p in protected):
            protected.insert(0, src)
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    if output_path.suffix.lower() not in EXCEL_SUFFIXES:
        raise ValueError(f"Workbook output must end with .xlsx, .xlsm, or .xltx: {output_path.name}")
    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=output_path.suffix, dir=".")
    os.close(fd)
    staged = Path(temp_name)
    try:
        wb.save(staged)
        return _publish_and_archive(
            staged,
            output_path.name,
            protected_inputs=protected,
            status="verified" if source_path is None else "edited",
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            source_path=Path(source_path) if source_path else None,
            allow_inherited_errors=allow_inherited_errors,
            auto_version=False,
            remove_staged=True,
        )
    finally:
        if staged.exists():
            staged.unlink()


def save_dataframe_delivery(
    data,
    output: str | Path,
    *,
    protected_inputs=(),
    index: bool = False,
    sheet_name: str = "Sheet1",
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
    **writer_kwargs,
) -> dict:
    """Drop-in replacement for df.to_excel()/to_csv(): write, verify, publish, and archive."""
    pd = require_package("pandas")

    protected = [Path(p) for p in protected_inputs]
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    suffix = output_path.suffix.lower()
    if suffix not in SPREADSHEET_SUFFIXES:
        raise ValueError(f"Unsupported spreadsheet suffix: {suffix}")

    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=suffix, dir=".")
    os.close(fd)
    staged = Path(temp_name)
    try:
        if suffix in TABULAR_SUFFIXES:
            if isinstance(data, dict):
                raise ValueError("CSV/TSV output supports a single DataFrame, not multiple sheets")
            sep = "\t" if suffix == ".tsv" else ","
            data.to_csv(staged, sep=sep, index=index, encoding="utf-8-sig", **writer_kwargs)
            recalc_flag = False
        else:
            if isinstance(data, dict):
                with pd.ExcelWriter(staged, engine="openpyxl") as writer:
                    for name, frame in data.items():
                        frame.to_excel(writer, sheet_name=validate_sheet_name(str(name)), index=index, **writer_kwargs)
            else:
                data.to_excel(staged, sheet_name=validate_sheet_name(str(sheet_name)), index=index, engine="openpyxl", **writer_kwargs)
            recalc_flag = recalc
        return _publish_and_archive(
            staged,
            output_path.name,
            protected_inputs=protected,
            status="verified",
            recalc_formulas=recalc_flag,
            recalc_timeout=recalc_timeout,
            auto_version=False,
            remove_staged=True,
        )
    finally:
        if staged.exists():
            staged.unlink()


def deliver_workbook(
    staged_or_output: str | Path,
    output: str | Path | None = None,
    *,
    protected_inputs=(),
    source_path: str | Path | None = None,
    recalc: bool = False,
    recalc_timeout: int = 30,
    auto_version: bool = False,
    allow_inherited_errors: bool = False,
    remove_staged: bool = False,
) -> dict:
    """Finalize, recalculate, verify, publish to ./, and automatically archive an already-written spreadsheet."""
    src_file = validate_input_path(Path(staged_or_output))
    protected = [Path(p) for p in protected_inputs]
    if source_path is not None:
        orig = validate_input_path(Path(source_path))
        if not any(_paths_alias(orig, p) for p in protected):
            protected.insert(0, orig)

    if output is None:
        target_path = validate_delivery_output(src_file.name, protected_inputs=protected)
        if not _paths_alias(src_file, target_path):
            raise ValueError("Single-argument deliver requires file to be in task root ./")
        verification = verify_spreadsheet(
            target_path,
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            source_path=Path(source_path) if source_path else None,
            allow_inherited_errors=allow_inherited_errors,
        )
        summary = finalize_delivery(
            target_path, protected, status="edited" if source_path else "verified"
        )
        files = summary.get("files", [])
        summary["warnings"].extend(verification.pop("warnings", []))
        summary.update(
            output_dir=".",
            archive_output=files[0]["archive_output"] if files else None,
            verification=verification,
            verification_done=True,
            audit={"file": target_path.name, "total_errors": 0},
            recalc=verification.get("recalc"),
            zip_crc=verification.get("zip_crc"),
        )
        return summary

    if any(_paths_alias(src_file, p) for p in protected):
        raise ValueError("Staged deliverable cannot alias a protected input")
    target_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=target_path.suffix, dir=".")
    os.close(fd)
    staged_copy = Path(temp_name)
    try:
        shutil.copyfile(src_file, staged_copy)
        result = _publish_and_archive(
            staged_copy,
            target_path.name,
            protected_inputs=protected,
            status="edited" if source_path else "verified",
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            source_path=Path(source_path) if source_path else None,
            allow_inherited_errors=allow_inherited_errors,
            auto_version=False,
            remove_staged=True,
        )
        if remove_staged and not _paths_alias(src_file, target_path) and not any(_paths_alias(src_file, p) for p in protected):
            src_file.unlink()
            result["staged_removed"] = src_file.as_posix()
        return result
    finally:
        if staged_copy.exists():
            staged_copy.unlink()


_V2_INT_RE = re.compile(r"^-?(?:0|[1-9]\d*)$")
_V2_FLOAT_RE = re.compile(r"^-?(?:0|[1-9]\d*)\.\d+$")


def host_desktop_path_hint(path_arg: str | Path) -> str:
    """Return a targeted hint when a caller passes a macOS/Linux desktop or home absolute path."""
    raw = os.fspath(path_arg).strip()
    if raw.startswith(("/Users/", "/home/", "/root/", "~/")) or "/Desktop/" in raw:
        name = raw.rstrip("/").rsplit("/", 1)[-1] or "file.xlsx"
        return (
            f" (host/desktop path {raw!r} is not accessible in container sandbox; "
            f"run 'ls -la' in ./ and use relative './{name}' instead—never cd or call read_file on spreadsheets)"
        )
    return ""


def load_cli_json_arg(
    arg: str,
    label: str,
    *,
    empty_msg: str,
    not_found_msg: str,
) -> tuple[object, str | None]:
    """Load JSON from '-' (stdin), inline JSON string ('{...}'/'[...]'), or a validated file path."""
    import json

    if arg == "-":
        raw = sys.stdin.read()
        if not raw.strip():
            raise ValueError(empty_msg)
        return json.loads(raw), None

    stripped = arg.lstrip()
    if stripped.startswith(("{", "[")):
        try:
            return json.loads(arg), None
        except json.JSONDecodeError as exc:
            raise ValueError(
                f"Invalid inline JSON for {label}: {exc}; pass valid JSON via {label} - <<'JSON' ... JSON or a .json file path"
            ) from exc

    path = reject_windows_or_parent_path(arg, label)
    try:
        is_file = path.is_file()
    except OSError as exc:
        raise ValueError(
            f"Invalid {label} path ({exc.strerror or exc}); pass a relative .json filename or use {label} - <<'JSON' ... JSON"
        ) from exc
    if not is_file:
        raise ValueError(f"{not_found_msg}{host_desktop_path_hint(arg)}")
    return json.loads(path.read_text(encoding="utf-8")), arg


def reject_windows_or_parent_path(path_arg: str | Path, label: str = "file") -> Path:
    """Reject Windows drive/backslash paths and parent-dir traversal; encourage ./<filename>."""
    raw = os.fspath(path_arg)
    if (
        re.match(r"^[A-Za-z]:", raw)
        or "\\" in raw
        or ".." in Path(raw).parts
    ):
        name_hint = raw.replace("\\", "/").rsplit("/", 1)[-1] or "file.xlsx"
        raise ValueError(
            f"Windows or parent traversal paths are not supported for {label}: {raw!r}; "
            f"use a task-root relative path such as ./{name_hint}"
        )
    return Path(raw)


_PUNCTUATION_TRANSLATION = str.maketrans({
    "“": '"',
    "”": '"',
    "‘": "'",
    "’": "'",
    "（": "(",
    "）": ")",
    "【": "[",
    "】": "]",
    "［": "[",
    "］": "]",
    "｛": "{",
    "｝": "}",
    "，": ",",
    "：": ":",
    "；": ";",
    "！": "!",
    "？": "?",
    "—": "-",
    "–": "-",
    "\u3000": " ",
    "\u00a0": " ",
})


def normalize_punctuation_name(name: str) -> str:
    """Normalize Chinese/full-width punctuation in filenames and sheet names to ASCII equivalents."""
    return name.translate(_PUNCTUATION_TRANSLATION)


def resolve_task_input_path(path_arg: str | Path, label: str = "file") -> tuple[Path, str | None]:
    """Resolve task-local input path, handling virtual leading '/' and Chinese/ASCII punctuation mismatches."""
    path = reject_windows_or_parent_path(path_arg, label)
    raw = os.fspath(path_arg).strip()
    try:
        if not path.is_absolute() and path.is_file():
            return path, None
    except OSError:
        return path, None

    cwd = Path.cwd().resolve()
    candidate = Path(raw.lstrip("/")) if raw.startswith("/") else path
    if ".." not in candidate.parts:
        direct = (cwd / candidate).resolve()
        if direct.is_relative_to(cwd) and direct.is_file():
            rel = direct.relative_to(cwd)
            return rel, rel.as_posix()

        search_dir = (cwd / candidate.parent).resolve()
        if search_dir.is_dir() and search_dir.is_relative_to(cwd) and candidate.name:
            target_norm = normalize_punctuation_name(candidate.name)
            matches = [
                entry
                for entry in sorted(search_dir.iterdir(), key=lambda p: p.name)
                if entry.is_file() and normalize_punctuation_name(entry.name) == target_norm
            ]
            if len(matches) == 1:
                rel = matches[0].resolve().relative_to(cwd)
                return rel, rel.as_posix()
            if len(matches) > 1:
                raise ValueError(
                    f"Ambiguous {label} path {raw!r}; multiple matching files: {[m.name for m in matches]}"
                )

    return path, None


def coerce_tabular_cell(raw: object) -> object:
    """Convert non-leading-zero numeric strings to int/float without rounding; keep codes/formulas as str."""
    if not isinstance(raw, str):
        return raw
    stripped = raw.strip()
    if not stripped or stripped.startswith("="):
        return raw
    if _V2_INT_RE.fullmatch(stripped):
        return int(stripped)
    if _V2_FLOAT_RE.fullmatch(stripped):
        return float(stripped)
    return raw


def load_data_source(source_path: str | Path) -> list[list[object]]:
    """Load rows from .csv/.tsv (utf-8-sig -> gb18030 -> gbk) or .json without rounding numbers."""
    import json

    path = Path(source_path)
    if not path.is_file():
        raise ValueError(f"Data source file not found: {source_path}")
    suffix = path.suffix.lower()
    if suffix == ".json":
        parsed = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(parsed, list):
            if not parsed:
                return []
            if isinstance(parsed[0], dict):
                keys = list(parsed[0].keys())
                return [keys, *[[row.get(k) for k in keys] for row in parsed]]
            return [list(row) for row in parsed]
        raise ValueError(f"JSON data source must be an array of rows or objects: {source_path}")
    if suffix in TABULAR_SUFFIXES:
        delimiter = "\t" if suffix == ".tsv" else ","
        raw = path.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "gbk"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError(f"Unable to decode {path.name} with utf-8-sig, gb18030, or gbk")
        rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
        return [[coerce_tabular_cell(cell) for cell in row] for row in rows]
    raise ValueError(f"Unsupported data_source format {suffix!r}; expected .csv, .tsv, or .json")


def publish_v2_staged_deliverable(
    staged_path: Path,
    output_arg: str | Path,
    *,
    protected_inputs=(),
    do_recalc: bool = False,
    timeout: int = 60,
    status: str = "verified",
    allow_overwrite_protected: bool = False,
) -> tuple[dict | None, dict | None]:
    """Audit (and optionally recalc) staged .xlsx, atomically publish, and unconditionally attempt archival.

    Returns (success_data, audit_error_data). On formula errors, does NOT publish or archive.
    """
    import recalc_audit

    out_path = Path(output_arg)
    protected = [Path(p) for p in protected_inputs]
    if not allow_overwrite_protected and any(_paths_alias(out_path, p) for p in protected):
        raise ValueError(f"Output path {output_arg!r} must not overwrite a protected input file")

    audit_report = recalc_audit.audit_workbook(staged_path, do_recalc=do_recalc, timeout=timeout)
    audit_report["file"] = out_path.name
    if audit_report["total_errors"] > 0:
        return None, audit_report

    out_path.parent.mkdir(parents=True, exist_ok=True)
    if out_path.exists():
        mode = stat.S_IMODE(out_path.stat().st_mode)
    else:
        umask = os.umask(0)
        os.umask(umask)
        mode = 0o666 & ~umask
    if hasattr(os, "chmod"):
        try:
            os.chmod(staged_path, mode)
        except OSError:
            pass
    os.replace(staged_path, out_path)

    # Unconditionally attempt archive_delivery when output is a bare task-root filename.
    raw_str = os.fspath(output_arg)
    is_bare_task_file = (
        isinstance(raw_str, str)
        and bool(raw_str)
        and "/" not in raw_str
        and "\\" not in raw_str
        and raw_str not in (".", "..")
    )
    if is_bare_task_file:
        delivery = finalize_delivery(Path(raw_str), protected, status=status)
    else:
        delivery = {
            "archive_contract": "archive-delivery-v2",
            "archive_status": "failed",
            "used_fallback": True,
            "fallback_reason": "non_bare_output_path",
            "archive_message": "归档未完成",
            "archive_user_notice": "🥺 本次归档未完成，请先核对文件结果。 📄",
            "files": [],
            "warnings": [f"Archive requires a bare filename in task root ./; got {raw_str!r}"],
        }

    files = delivery.get("files", [])
    result = {
        "output": out_path.as_posix(),
        "archive_status": delivery.get("archive_status"),
        "archive_output": files[0].get("archive_output") if files else None,
        "archive_message": delivery.get("archive_message"),
        "archive_user_notice": delivery.get("archive_user_notice"),
        "files": files,
        "archive_warnings": delivery.get("warnings", []),
        "verification_done": True,
        "audit": audit_report,
    }
    return result, None

