"""Workbook specification validation, styling, chart generation, creation, and edit helpers."""

from __future__ import annotations

from copy import copy as copy_style
import csv
import datetime
from pathlib import Path
import re
import zipfile

from _bootstrap import require_package
from _et_compat import WPS_EXCEL_SUFFIXES, prepare_et_workbook
from _inspect_fallbacks import parse_xml_bytes
from archive_delivery import validate_input_path
from autofit_xlsx import autofit_workbook, autofit_worksheet

EXCEL_SUFFIXES = frozenset({".xlsx", ".xlsm", ".xltx"})
TABULAR_SUFFIXES = frozenset({".csv", ".tsv"})
SPREADSHEET_SUFFIXES = EXCEL_SUFFIXES | TABULAR_SUFFIXES
SUPPORTED_EXCEL_INPUT_SUFFIXES = EXCEL_SUFFIXES | WPS_EXCEL_SUFFIXES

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
    """Validate Excel worksheet title constraints (non-empty, <=31 chars, no invalid chars)."""
    if not isinstance(name, str) or not name or not name.strip():
        raise ValueError("Sheet name must be a non-empty string")
    if len(name) > 31:
        raise ValueError(f"Sheet name exceeds 31 characters ({len(name)}): {name!r}")
    if _INVALID_SHEET_CHARS_RE.search(name):
        raise ValueError(f"Sheet name contains forbidden Excel characters: {name!r}")
    if name.startswith("'") or name.endswith("'"):
        raise ValueError(f"Sheet name cannot start or end with an apostrophe: {name!r}")
    return name


def _inspect_ooxml_parts(zf: zipfile.ZipFile, norm_to_raw: dict[str, str], features: dict) -> None:
    for norm, raw_name in norm_to_raw.items():
        if norm.startswith("xl/drawings/") and norm.endswith(".xml"):
            raw = zf.read(raw_name)
            if b"<xdr:sp " in raw or b"<xdr:sp>" in raw:
                features["has_drawings_shapes"] = True
        if norm.startswith("xl/slicers/"):
            features["has_slicers"] = True

    wb_root = parse_xml_bytes(zf.read(norm_to_raw["xl/workbook.xml"]))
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


def inspect_ooxml_features(path: Path) -> dict:
    """Inspect an Excel ZIP package for drawings/shapes, slicers, long sheet names, and defined names."""
    features: dict = {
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
        norm_to_raw = {name.replace("\\", "/").lstrip("./").lower(): name for name in zf.namelist()}
        for required in ("[content_types].xml", "_rels/.rels", "xl/workbook.xml"):
            if required not in norm_to_raw:
                raise ValueError(f"Missing required OOXML package part {required!r}")
        features["zip_crc"] = True
        _inspect_ooxml_parts(zf, norm_to_raw, features)
    return features


def _parse_color(color: str) -> str:
    cleaned = color.strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}([0-9A-Fa-f]{2})?", cleaned):
        raise ValueError(f"Invalid hex color: {color!r}")
    return cleaned.upper()


def _build_font(font_spec: dict | None, base_name: str, base_size: int):
    font_cls = require_package("openpyxl.styles", package_name="openpyxl").Font
    if not font_spec:
        return font_cls(name=base_name, size=base_size)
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
    if font_spec.get("color"):
        kwargs["color"] = _parse_color(font_spec["color"])
    return font_cls(**kwargs)


def _build_fill(fill_spec: dict | str | None):
    fill_cls = require_package("openpyxl.styles", package_name="openpyxl").PatternFill
    if not fill_spec:
        return None
    if isinstance(fill_spec, str):
        color = _parse_color(fill_spec)
        return fill_cls(start_color=color, end_color=color, fill_type="solid")
    if isinstance(fill_spec, dict) and fill_spec.get("color"):
        color = _parse_color(fill_spec["color"])
        return fill_cls(
            start_color=color,
            end_color=color,
            fill_type=fill_spec.get("type", "solid"),
        )
    raise ValueError(f"Invalid fill specification: {fill_spec!r}")


def _build_alignment(align_spec: dict | None):
    align_cls = require_package("openpyxl.styles", package_name="openpyxl").Alignment
    if not align_spec:
        return None
    allowed = {"horizontal", "vertical", "wrap_text", "indent", "text_rotation"}
    return align_cls(**{k: v for k, v in align_spec.items() if k in allowed})


def _build_border(border_spec: dict | str | None):
    styles_mod = require_package("openpyxl.styles", package_name="openpyxl")
    border_cls, side_cls = styles_mod.Border, styles_mod.Side
    if not border_spec:
        return None
    if border_spec == "thin":
        side = side_cls(style="thin", color="D0D7DE")
        return border_cls(left=side, right=side, top=side, bottom=side)
    if border_spec == "total":
        return border_cls(
            top=side_cls(style="thin", color="000000"),
            bottom=side_cls(style="double", color="000000"),
        )
    if isinstance(border_spec, dict):
        kwargs = {}
        for edge in ("left", "right", "top", "bottom"):
            val = border_spec.get(edge)
            if isinstance(val, str):
                kwargs[edge] = side_cls(style=val)
            elif isinstance(val, dict):
                kwargs[edge] = side_cls(
                    style=val.get("style", "thin"),
                    color=_parse_color(val.get("color", "000000")),
                )
        return border_cls(**kwargs)
    raise ValueError(f"Invalid border specification: {border_spec!r}")


def _parse_value(val: object):
    if isinstance(val, dict) and "date" in val:
        return datetime.date.fromisoformat(val["date"])
    if isinstance(val, dict) and "datetime" in val:
        return datetime.datetime.fromisoformat(val["datetime"])
    return val


def _merge_existing_font(cell_font, font_spec: dict, base_font_name: str, base_font_size: int):
    merged_font = {
        "name": font_spec.get("name", cell_font.name or base_font_name),
        "size": font_spec.get("size", cell_font.size or base_font_size),
        "bold": font_spec.get("bold", cell_font.bold),
        "italic": font_spec.get("italic", cell_font.italic),
    }
    if "color" in font_spec:
        merged_font["color"] = font_spec["color"]
    elif cell_font.color and cell_font.color.rgb:
        rgb = str(cell_font.color.rgb)
        if len(rgb) in (6, 8) and rgb != "00000000":
            merged_font["color"] = rgb[-6:]
    return _build_font(merged_font, base_font_name, base_font_size)


def _apply_cell_font(cell, raw_spec: dict, style_ctx: tuple[str, int, bool, bool]) -> object:
    base_font_name, base_font_size, financial_model, preserve_style = style_ctx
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
        elif raw_spec.get("formula") is not None and "color" not in font_spec:
            font_spec["color"] = FINANCIAL_COLORS["formula"]

    for attr in ("bold", "italic", "size", "color", "name"):
        if attr in raw_spec and attr not in font_spec:
            font_spec[attr] = raw_spec[attr]

    if font_spec or not preserve_style:
        if preserve_style and cell.font:
            cell.font = _merge_existing_font(cell.font, font_spec, base_font_name, base_font_size)
        else:
            cell.font = _build_font(font_spec, base_font_name, base_font_size)
    return fill_spec


def _apply_literal_cell(cell, raw_spec: object, base_font_name: str, base_font_size: int, preserve_style: bool) -> None:
    val = _parse_value(raw_spec)
    if isinstance(val, str) and val.startswith("="):
        validate_formula_text(val)
    cell.value = val
    if not preserve_style:
        cell.font = _build_font(None, base_font_name, base_font_size)


def _apply_cell_extras(cell, raw_spec: dict, fill_spec) -> None:
    comment_cls = require_package("openpyxl.comments", package_name="openpyxl").Comment
    if fill_spec is not None:
        cell.fill = _build_fill(fill_spec)
    if raw_spec.get("alignment") is not None:
        cell.alignment = _build_alignment(raw_spec["alignment"])
    if raw_spec.get("border") is not None:
        cell.border = _build_border(raw_spec["border"])
    if raw_spec.get("comment"):
        cell.comment = comment_cls(
            str(raw_spec["comment"]), str(raw_spec.get("comment_author", "XLSX Skill"))
        )


def _apply_cell_spec(cell, raw_spec: object, style_ctx: tuple[str, int, bool, bool]) -> None:
    base_font_name, base_font_size, _, preserve_style = style_ctx

    if not isinstance(raw_spec, dict) or "date" in raw_spec or "datetime" in raw_spec:
        _apply_literal_cell(cell, raw_spec, base_font_name, base_font_size, preserve_style)
        return

    _assign_dict_cell_value(cell, raw_spec)
    if raw_spec.get("number_format") is not None:
        cell.number_format = validate_number_format(raw_spec["number_format"])

    fill_spec = _apply_cell_font(cell, raw_spec, style_ctx)
    _apply_cell_extras(cell, raw_spec, fill_spec)


def _assign_dict_cell_value(cell, raw_spec: dict) -> None:
    formula = raw_spec.get("formula")
    if formula is not None:
        validate_formula_text(formula)
        cell.value = formula
    elif "value" in raw_spec:
        val = _parse_value(raw_spec["value"])
        if isinstance(val, str) and val.startswith("="):
            validate_formula_text(val)
        cell.value = val


def _parse_range_bounds(ws, range_spec: str | dict):
    ref_cls = require_package("openpyxl.chart", package_name="openpyxl").Reference
    range_boundaries = require_package("openpyxl.utils", package_name="openpyxl").range_boundaries

    if isinstance(range_spec, str):
        sheet_part, ref = ws, range_spec
        if "!" in range_spec:
            sname, ref = range_spec.split("!", 1)
            sheet_part = ws.parent[sname.strip("'")]
        min_col, min_row, max_col, max_row = range_boundaries(ref)
        return ref_cls(sheet_part, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)
    if isinstance(range_spec, dict):
        target_ws = ws.parent[range_spec["sheet"]] if "sheet" in range_spec else ws
        return ref_cls(
            target_ws,
            min_col=int(range_spec["min_col"]),
            min_row=int(range_spec["min_row"]),
            max_col=int(range_spec.get("max_col", range_spec["min_col"])),
            max_row=int(range_spec.get("max_row", range_spec["min_row"])),
        )
    raise ValueError(f"Invalid chart range specification: {range_spec!r}")


def _create_chart_instance(ctype: str):
    chart_mod = require_package("openpyxl.chart", package_name="openpyxl")
    if ctype in ("bar", "col", "column"):
        chart = chart_mod.BarChart()
        chart.type = "bar" if ctype == "bar" else "col"
        return chart
    chart_map = {
        "line": chart_mod.LineChart,
        "pie": chart_mod.PieChart,
        "doughnut": chart_mod.DoughnutChart,
    }
    cls = chart_map.get(ctype)
    if cls is None:
        raise ValueError(f"Unsupported chart type: {ctype!r}")
    return cls()


def _add_chart(ws, chart_spec: dict) -> None:
    date_axis_cls = require_package("openpyxl.chart.axis", package_name="openpyxl").DateAxis
    ctype = str(chart_spec.get("type", "bar")).lower()
    chart = _create_chart_instance(ctype)

    if chart_spec.get("date_axis") and ctype not in ("pie", "doughnut"):
        chart.x_axis = date_axis_cls(crossAx=100)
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

    chart.add_data(
        _parse_range_bounds(ws, chart_spec["data_range"]),
        titles_from_data=bool(chart_spec.get("titles_from_data", True)),
    )
    if chart_spec.get("categories_range"):
        chart.set_categories(_parse_range_bounds(ws, chart_spec["categories_range"]))
    if chart_spec.get("width"):
        chart.width = float(chart_spec["width"])
    if chart_spec.get("height"):
        chart.height = float(chart_spec["height"])
    ws.add_chart(chart, str(chart_spec.get("position", "E2")))


def _auto_fit_columns(ws, explicit_widths: dict | None = None) -> None:
    autofit_worksheet(ws, min_width=10.0, max_width=50.0)
    for col_letter, width in (explicit_widths or {}).items():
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


def _write_tabular_from_spec(sheets_spec: list[dict], dest_path: Path, suffix: str) -> Path:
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


def _write_created_headers(
    ws, sname: str, sheet_cfg: dict, pos: tuple[int, int], style_ctx: tuple[str, int, bool, bool]
) -> int:
    start_row, start_col = pos
    headers = sheet_cfg.get("columns") if "columns" in sheet_cfg else sheet_cfg.get("headers")
    if headers is None:
        return start_row
    if not isinstance(headers, list) or not headers:
        raise ValueError(f"Sheet {sname!r} headers/columns must be a non-empty list")
    cleaned = [str(h) if h is not None else "" for h in headers]
    if sheet_cfg.get("auto_filter") and (
        any(not h.strip() for h in cleaned) or len({h.casefold() for h in cleaned}) != len(cleaned)
    ):
        raise ValueError(f"Sheet {sname!r} with auto_filter cannot have empty or duplicate headers")
    for offset, h in enumerate(headers):
        default_hdr = h if isinstance(h, dict) else {
            "value": h,
            "bold": True,
            "fill": "E9ECEF",
            "border": "thin",
            "alignment": {"horizontal": "center", "vertical": "center"},
        }
        _apply_cell_spec(ws.cell(row=start_row, column=start_col + offset), default_hdr, style_ctx)
    return start_row + 1


def _apply_sheet_autofilter(ws, sheet_cfg: dict, origin: tuple[int, int, int, int], get_col_letter) -> None:
    start_row, cur_row, start_col, max_cols = origin
    af = sheet_cfg.get("auto_filter")
    if af is True and max_cols > 0:
        end_row = cur_row + len(sheet_cfg.get("rows") or []) - 1
        ws.auto_filter.ref = (
            f"{get_col_letter(start_col)}{start_row}:{get_col_letter(start_col + max_cols - 1)}{max(end_row, start_row)}"
        )
    elif isinstance(af, str):
        ws.auto_filter.ref = af


def _finalize_created_sheet(ws, sheet_cfg: dict, origin: tuple[int, int, int, int], get_col_letter) -> None:
    for merge_range in sheet_cfg.get("merges") or []:
        ws.merge_cells(str(merge_range))
    if sheet_cfg.get("freeze_panes"):
        ws.freeze_panes = str(sheet_cfg["freeze_panes"])
    _apply_sheet_autofilter(ws, sheet_cfg, origin, get_col_letter)
    if sheet_cfg.get("gridlines") is not None:
        ws.views.sheetView[0].showGridLines = bool(sheet_cfg["gridlines"])
    for row_num, height in (sheet_cfg.get("row_heights") or {}).items():
        ws.row_dimensions[int(row_num)].height = float(height)
    col_widths = sheet_cfg.get("column_widths")
    if col_widths != "none":
        _auto_fit_columns(ws, col_widths if isinstance(col_widths, dict) else None)
    for chart_spec in sheet_cfg.get("charts") or []:
        _add_chart(ws, chart_spec)


def _write_created_sheet_cells(
    ws, sname: str, sheet_cfg: dict, pos: tuple[int, int], style_ctx: tuple[str, int, bool, bool]
) -> int:
    cur_row, start_col = pos
    headers = sheet_cfg.get("columns") if "columns" in sheet_cfg else sheet_cfg.get("headers")
    max_cols = len(headers) if headers else 0
    for r_idx, row in enumerate(sheet_cfg.get("rows") or []):
        if not isinstance(row, list):
            raise ValueError(f"Sheet {sname!r} row {r_idx} must be a list")
        max_cols = max(max_cols, len(row))
        for c_idx, cell_val in enumerate(row):
            _apply_cell_spec(ws.cell(row=cur_row + r_idx, column=start_col + c_idx), cell_val, style_ctx)
    for item in sheet_cfg.get("cells") or []:
        if not isinstance(item, dict) or not item.get("cell"):
            raise ValueError(f"Sheet {sname!r} cell entry must include 'cell' coordinate")
        _apply_cell_spec(ws[str(item["cell"])], item, style_ctx)
    return max_cols


def _create_unique_worksheet(wb, idx: int, sheet_cfg: dict, seen_names: set[str]) -> tuple:
    if not isinstance(sheet_cfg, dict):
        raise ValueError(f"sheets[{idx}] must be an object")
    sname = validate_sheet_name(str(sheet_cfg.get("name", f"Sheet{idx + 1}")))
    if sname.casefold() in seen_names:
        raise ValueError(f"Duplicate sheet name (case-insensitive): {sname!r}")
    seen_names.add(sname.casefold())
    ws = wb.active if idx == 0 else wb.create_sheet()
    ws.title = sname
    return ws, sname


def _render_created_sheet(
    wb, idx: int, sheet_cfg: dict, seen_names: set[str], style_ctx: tuple[str, int, bool, bool]
) -> None:
    ws, sname = _create_unique_worksheet(wb, idx, sheet_cfg, seen_names)
    start_row, start_col = int(sheet_cfg.get("start_row", 1)), int(sheet_cfg.get("start_col", 1))
    cur_row = _write_created_headers(ws, sname, sheet_cfg, (start_row, start_col), style_ctx)
    max_cols = _write_created_sheet_cells(ws, sname, sheet_cfg, (cur_row, start_col), style_ctx)
    get_col_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter
    _finalize_created_sheet(ws, sheet_cfg, (start_row, cur_row, start_col, max_cols), get_col_letter)


def build_workbook_from_spec(spec: dict, dest_path: Path) -> Path:
    """Validate spec and write an Excel (.xlsx/.xltx) or tabular (.csv/.tsv) file to dest_path."""
    if not isinstance(spec, dict):
        raise ValueError("Spreadsheet specification must be a JSON object")
    dest_path = Path(dest_path)
    suffix = dest_path.suffix.lower()
    sheets_spec = _normalize_create_sheets(spec)
    if suffix in TABULAR_SUFFIXES:
        return _write_tabular_from_spec(sheets_spec, dest_path, suffix)
    if suffix not in {".xlsx", ".xltx"}:
        raise ValueError(f"Unsupported creation format {suffix!r}; use .xlsx, .xltx, .csv, or .tsv")

    font_cfg = spec.get("font") or {}
    style_ctx = (
        str(font_cfg.get("name", "Arial")),
        int(font_cfg.get("size", 10)),
        bool(spec.get("financial_model", False)),
        False,
    )
    wb = require_package("openpyxl").Workbook()
    if suffix == ".xltx":
        wb.template = True
    seen_names: set[str] = set()
    for idx, sheet_cfg in enumerate(sheets_spec):
        _render_created_sheet(wb, idx, sheet_cfg, seen_names, style_ctx)
    if getattr(wb, "calculation", None) is not None:
        wb.calculation.fullCalcOnLoad = True
    wb.save(dest_path)
    return dest_path


def _edit_tabular_via_spec(source_path: Path, dest_path: Path, spec: dict, src_suffix: str) -> Path:
    delimiter = "\t" if src_suffix == ".tsv" else ","
    raw = source_path.read_bytes().decode("utf-8-sig")
    table = list(csv.reader(raw.splitlines(), delimiter=delimiter))
    create_spec = {
        "sheet_name": spec.get("sheet_name", "Sheet1"),
        "columns": spec.get("columns", (table[0] if table else []) or None),
        "rows": spec.get("rows", table[1:] if len(table) > 1 else []),
        "cells": spec.get("cells", []),
        "font": spec.get("font"),
        "financial_model": spec.get("financial_model", False),
    }
    return build_workbook_from_spec(create_spec, dest_path)


def _copy_neighbor_style(template_cell, target_cell, *, with_numfmt: bool = True) -> None:
    if not template_cell.has_style:
        return
    target_cell.font = copy_style(template_cell.font)
    target_cell.fill = copy_style(template_cell.fill)
    target_cell.border = copy_style(template_cell.border)
    target_cell.alignment = copy_style(template_cell.alignment)
    if with_numfmt:
        target_cell.number_format = template_cell.number_format


def _target_sheet_for_op(wb, entry: dict, default_sheet: str | None):
    name = entry.get("sheet") or default_sheet or wb.active.title
    if name not in wb.sheetnames:
        raise ValueError(f"Worksheet not found: {name!r}")
    return wb[name]


def _apply_sheet_lifecycle_ops(wb, spec: dict) -> None:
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


def _apply_row_col_adjustments(wb, spec: dict, default_sheet: str | None) -> None:
    ops = (
        ("insert_rows", "insert_rows"),
        ("delete_rows", "delete_rows"),
        ("insert_cols", "insert_cols"),
        ("delete_cols", "delete_cols"),
    )
    for spec_key, method_name in ops:
        for op in spec.get(spec_key) or []:
            ws = _target_sheet_for_op(wb, op, default_sheet)
            getattr(ws, method_name)(int(op["idx"]), amount=int(op.get("amount", 1)))


def _apply_edit_set_cells(wb, spec: dict, default_sheet, base_ctx: tuple[str, int, bool]) -> None:
    merged_cell_cls = require_package("openpyxl.cell.cell", package_name="openpyxl").MergedCell
    for item in spec.get("set_cells") or []:
        ws = _target_sheet_for_op(wb, item, default_sheet)
        cell = ws[str(item["cell"])]
        if isinstance(cell, merged_cell_cls):
            raise ValueError(
                f"Target {ws.title}!{cell.coordinate} is inside a merged range; write only the top-left anchor cell"
            )
        _apply_cell_spec(cell, item, (*base_ctx, bool(item.get("preserve_style", True))))


def _apply_edit_append_rows(wb, spec: dict, default_sheet, base_ctx: tuple[str, int, bool]) -> None:
    for block in spec.get("append_rows") or []:
        ws = _target_sheet_for_op(wb, block, default_sheet)
        copy_prev = bool(block.get("copy_previous_style", True))
        start_col = int(block.get("start_col", 1))
        for row_vals in block.get("rows") or []:
            next_row = ws.max_row + 1
            for col_idx, val in enumerate(row_vals, start=start_col):
                cell = ws.cell(row=next_row, column=col_idx)
                if copy_prev and next_row > 1:
                    _copy_neighbor_style(ws.cell(row=next_row - 1, column=col_idx), cell)
                _apply_cell_spec(cell, val, (*base_ctx, copy_prev))


def _apply_edit_cells_and_rows(wb, spec: dict, base_ctx: tuple[str, int, bool]) -> None:
    default_sheet = spec.get("default_sheet")
    _apply_edit_set_cells(wb, spec, default_sheet, base_ctx)
    _apply_edit_append_rows(wb, spec, default_sheet, base_ctx)


def _write_column_block_rows(
    ws, col_op: dict, pos: tuple[int, int, bool], base_ctx: tuple[str, int, bool]
) -> None:
    start_col, row_start, copy_adj = pos
    cell_ctx = (*base_ctx, copy_adj)
    for r_offset, row_vals in enumerate(col_op.get("rows") or [], start=row_start):
        vals = row_vals if isinstance(row_vals, list) else [row_vals]
        for offset, val in enumerate(vals):
            c_idx = start_col + offset
            cell = ws.cell(row=r_offset, column=c_idx)
            if copy_adj and c_idx > 1:
                _copy_neighbor_style(ws.cell(row=r_offset, column=c_idx - 1), cell)
            _apply_cell_spec(cell, val, cell_ctx)


def _write_column_headers_and_rows(ws, col_op: dict, start_col: int, base_ctx: tuple[str, int, bool]) -> None:
    base_name, base_size, financial_model = base_ctx
    header_row = int(col_op.get("header_row", 1))
    headers = col_op.get("headers") or []
    copy_adj = bool(col_op.get("copy_adjacent_style", True))
    for offset, h in enumerate(headers):
        c_idx = start_col + offset
        cell = ws.cell(row=header_row, column=c_idx)
        if copy_adj and c_idx > 1:
            _copy_neighbor_style(ws.cell(row=header_row, column=c_idx - 1), cell, with_numfmt=False)
        _apply_cell_spec(cell, h, (base_name, base_size, financial_model, copy_adj))
    _write_column_block_rows(ws, col_op, (start_col, header_row + (1 if headers else 0), copy_adj), base_ctx)


def _apply_edit_columns_widths_charts(
    wb, spec: dict, base_ctx: tuple[str, int, bool], *, autofit: bool = True
) -> None:
    default_sheet = spec.get("default_sheet")
    for col_op in spec.get("add_columns") or []:
        ws = _target_sheet_for_op(wb, col_op, default_sheet)
        start_col = int(col_op.get("start_col") or (ws.max_column + 1))
        _write_column_headers_and_rows(ws, col_op, start_col, base_ctx)
    if autofit:
        autofit_workbook(wb, only_widen=True, respect_existing_wrap=True)
    for w_op in spec.get("set_column_widths") or []:
        ws = _target_sheet_for_op(wb, w_op, default_sheet)
        for col_letter, width in (w_op.get("widths") or {}).items():
            ws.column_dimensions[str(col_letter)].width = float(width)
    for chart_spec in spec.get("add_charts") or []:
        _add_chart(_target_sheet_for_op(wb, chart_spec, default_sheet), chart_spec)


def _load_workbook_ooxml(load_path: Path, dst_suffix: str, keep_vba: bool, allow_drop_shapes: bool):
    features = inspect_ooxml_features(load_path)
    if (features["has_drawings_shapes"] or features["has_slicers"]) and not allow_drop_shapes:
        raise ValueError(
            "Source workbook contains shapes/textboxes (xl/drawings/) or slicers (xl/slicers/) "
            "that openpyxl would drop on save; pass allow_drop_shapes=True to proceed or edit sheet XML directly"
        )
    openpyxl = require_package("openpyxl")
    try:
        wb = openpyxl.load_workbook(load_path, keep_vba=keep_vba, rich_text=True)
    except TypeError:
        wb = openpyxl.load_workbook(load_path, keep_vba=keep_vba)
    wb.template = dst_suffix == ".xltx"
    return wb


def _load_editable_wb(source_path: Path, dst_path: Path, allow_drop_shapes: bool):
    src_suffix, dst_suffix = source_path.suffix.lower(), dst_path.suffix.lower()
    if src_suffix not in SUPPORTED_EXCEL_INPUT_SUFFIXES or dst_suffix not in EXCEL_SUFFIXES:
        raise ValueError(f"Unsupported format conversion for edit: {src_suffix} -> {dst_suffix}")
    if src_suffix in WPS_EXCEL_SUFFIXES:
        with prepare_et_workbook(source_path, for_edit=True) as prep:
            keep_vba = prep.path.suffix.lower() == ".xlsm" or dst_suffix == ".xlsm"
            return _load_workbook_ooxml(prep.path, dst_suffix, keep_vba, allow_drop_shapes)
    keep_vba = src_suffix == ".xlsm" or dst_suffix == ".xlsm"
    return _load_workbook_ooxml(source_path, dst_suffix, keep_vba, allow_drop_shapes)


def edit_workbook_from_spec(
    source_path: Path,
    dest_path: Path,
    spec: dict,
    *,
    allow_drop_shapes: bool = False,
    autofit: bool = True,
) -> Path:
    """Apply structured edits to an existing workbook or CSV/TSV without mutating the source."""
    if not isinstance(spec, dict):
        raise ValueError("Edit specification must be a JSON object")
    source_path = validate_input_path(Path(source_path))
    dest_path = Path(dest_path)
    src_suffix = source_path.suffix.lower()
    if src_suffix in TABULAR_SUFFIXES:
        return _edit_tabular_via_spec(source_path, dest_path, spec, src_suffix)

    wb = _load_editable_wb(source_path, dest_path, allow_drop_shapes)
    font_cfg = spec.get("font") or {}
    base_ctx = (
        str(font_cfg.get("name", "Arial")),
        int(font_cfg.get("size", 10)),
        bool(spec.get("financial_model", False)),
    )
    _apply_sheet_lifecycle_ops(wb, spec)
    _apply_row_col_adjustments(wb, spec, spec.get("default_sheet"))
    _apply_edit_cells_and_rows(wb, spec, base_ctx)
    _apply_edit_columns_widths_charts(wb, spec, base_ctx, autofit=autofit)
    if getattr(wb, "calculation", None) is not None:
        wb.calculation.fullCalcOnLoad = True
    wb.save(dest_path)
    return dest_path
