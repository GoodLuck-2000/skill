"""Config-driven 0-to-1 Excel renderer enforcing corporate_blue visual spec, precision, autofit, audit, and archiving."""

from __future__ import annotations

import argparse
from copy import copy as copy_obj
import datetime
import json
import os
from pathlib import Path
import re
import sys
import tempfile

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from autofit_xlsx import autofit_worksheet
from run_xlsx_task import question_id_configuration
from xlsx_delivery import (
    coerce_tabular_cell,
    load_data_source,
    publish_v2_staged_deliverable,
    reject_windows_or_parent_path,
    validate_formula_text,
    validate_number_format,
    validate_sheet_name,
)

FONT_FAMILY = "微软雅黑"
_DATE_STR_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$")


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _theme_styles():
    styles_mod = require_package("openpyxl.styles", package_name="openpyxl")
    Alignment = styles_mod.Alignment
    Border = styles_mod.Border
    Font = styles_mod.Font
    PatternFill = styles_mod.PatternFill
    Side = styles_mod.Side

    thin_gray = Side(style="thin", color="D1D5DB")
    thin_slate = Side(style="thin", color="CBD5E1")
    thin_hdr_inner = Side(style="thin", color="E2E8F0")
    med_navy = Side(style="medium", color="1E3A5F")
    med_dark = Side(style="medium", color="0F172A")
    thin_total_top = Side(style="thin", color="94A3B8")

    return {
        "title_font": Font(name=FONT_FAMILY, size=14, bold=True, color="1F2937"),
        "title_fill": PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid"),
        "title_align": Alignment(horizontal="center", vertical="center"),
        "header_font": Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF"),
        "header_fill": PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid"),
        "header_align": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "header_border": Border(left=thin_hdr_inner, right=thin_hdr_inner, top=thin_hdr_inner, bottom=med_dark),
        "sub_header_font": Font(name=FONT_FAMILY, size=10, bold=True, color="1E3A5F"),
        "sub_header_fill": PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid"),
        "sub_header_align": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "sub_header_border": Border(left=thin_slate, right=thin_slate, top=thin_slate, bottom=thin_slate),
        "data_font": Font(name=FONT_FAMILY, size=10, bold=False, color="111827"),
        "data_fill": PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        "zebra_fill": PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"),
        "data_border": Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray),
        "total_font": Font(name=FONT_FAMILY, size=10, bold=True, color="111827"),
        "total_fill": PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid"),
        "total_border": Border(left=thin_gray, right=thin_gray, top=thin_total_top, bottom=med_navy),
        "neg_font": Font(name=FONT_FAMILY, size=10, bold=False, color="DC2626"),
        "neg_font_bold": Font(name=FONT_FAMILY, size=10, bold=True, color="DC2626"),
        "neg_fill": PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
        "pos_font": Font(name=FONT_FAMILY, size=10, bold=False, color="16A34A"),
        "pos_font_bold": Font(name=FONT_FAMILY, size=10, bold=True, color="16A34A"),
        "pos_fill": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
        "med_navy": med_navy,
    }


def _data_alignment(value: object, *, is_code: bool = False):
    Alignment = require_package("openpyxl.styles", package_name="openpyxl").Alignment

    if isinstance(value, (datetime.date, datetime.datetime)):
        return Alignment(horizontal="center", vertical="center")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return Alignment(horizontal="right", vertical="center")
    if isinstance(value, str):
        stripped = value.strip()
        if stripped.startswith("="):
            return Alignment(horizontal="right", vertical="center")
        if _DATE_STR_RE.fullmatch(stripped) or is_code:
            return Alignment(horizontal="center", vertical="center")
        if len(stripped) > 1 and stripped.isdigit() and stripped.startswith("0"):
            return Alignment(horizontal="center", vertical="center")
    return Alignment(horizontal="left", vertical="center")


def _apply_outer_box_border(ws, min_row: int, min_col: int, max_row: int, max_col: int, side) -> None:
    Border = require_package("openpyxl.styles", package_name="openpyxl").Border

    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            if r != min_row and r != max_row and c != min_col and c != max_col:
                continue
            cell = ws.cell(row=r, column=c)
            old = cell.border
            cell.border = Border(
                left=side if c == min_col else (copy_obj(old.left) if old else None),
                right=side if c == max_col else (copy_obj(old.right) if old else None),
                top=side if r == min_row else (copy_obj(old.top) if old else None),
                bottom=side if r == max_row else (copy_obj(old.bottom) if old else None),
            )


def _matches_rule(value: object, operator: str, threshold: float) -> bool:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    val = float(value)
    t = float(threshold)
    if operator == "<":
        return val < t
    if operator == "<=":
        return val <= t
    if operator == ">":
        return val > t
    if operator == ">=":
        return val >= t
    if operator in ("==", "="):
        return val == t
    if operator in ("!=", "<>"):
        return val != t
    return False


_CF_OPERATOR_MAP = {
    "<": "lessThan",
    "<=": "lessThanOrEqual",
    ">": "greaterThan",
    ">=": "greaterThanOrEqual",
    "==": "equal",
    "=": "equal",
    "!=": "notEqual",
    "<>": "notEqual",
}


def _resolve_rows(cfg: dict, protected_sources: list[str]) -> list[list[object]]:
    if "data_source" in cfg and cfg["data_source"]:
        src = str(cfg["data_source"])
        protected_sources.append(src)
        return load_data_source(src)
    raw = cfg.get("data") or cfg.get("rows") or []
    return [[coerce_tabular_cell(c) for c in row] for row in raw]


def _render_sub_table(ws, sub_cfg: dict, default_start_row: int, styles: dict, protected_sources: list[str]) -> int:
    start_row = int(sub_cfg.get("start_row") or default_start_row)
    start_col = int(sub_cfg.get("start_col", 1))
    rows = _resolve_rows(sub_cfg, protected_sources)
    if not rows:
        return start_row

    headers = sub_cfg.get("headers")
    if headers:
        header_rows = headers if isinstance(headers[0], list) else [headers]
        body_rows = rows
    else:
        header_rows = [rows[0]]
        body_rows = rows[1:]

    max_cols = max([len(r) for r in header_rows + body_rows] or [1])
    end_col = start_col + max_cols - 1
    cur_row = start_row

    if sub_cfg.get("title"):
        ws.merge_cells(start_row=cur_row, start_column=start_col, end_row=cur_row, end_column=end_col)
        tcell = ws.cell(row=cur_row, column=start_col, value=str(sub_cfg["title"]))
        tcell.font = styles["sub_header_font"]
        tcell.fill = styles["title_fill"]
        tcell.alignment = styles["title_align"]
        ws.row_dimensions[cur_row].height = 24
        _apply_outer_box_border(ws, cur_row, start_col, cur_row, end_col, styles["med_navy"])
        cur_row += 1

    for hrow in header_rows:
        ws.row_dimensions[cur_row].height = 22
        for offset in range(max_cols):
            val = hrow[offset] if offset < len(hrow) else None
            cell = ws.cell(row=cur_row, column=start_col + offset, value=val)
            cell.font = styles["sub_header_font"]
            cell.fill = styles["sub_header_fill"]
            cell.alignment = styles["sub_header_align"]
            cell.border = styles["sub_header_border"]
        cur_row += 1

    data_start = cur_row
    col_formats = sub_cfg.get("col_formats") or {}
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    for row in body_rows:
        ws.row_dimensions[cur_row].height = 20
        for offset in range(max_cols):
            c_idx = start_col + offset
            letter = get_column_letter(c_idx)
            val = row[offset] if offset < len(row) else None
            if isinstance(val, str) and val.startswith("="):
                validate_formula_text(val)
            cell = ws.cell(row=cur_row, column=c_idx, value=val)
            cell.font = styles["data_font"]
            cell.fill = styles["data_fill"]
            cell.alignment = _data_alignment(val)
            cell.border = styles["data_border"]
            if letter in col_formats and col_formats[letter]:
                cell.number_format = validate_number_format(str(col_formats[letter]))
        cur_row += 1

    if body_rows:
        _apply_outer_box_border(ws, data_start, start_col, cur_row - 1, end_col, styles["med_navy"])
    return cur_row


def render_workbook(config: dict, dest_path: Path) -> list[str]:
    """Build workbook matching Section 1 corporate_blue visual specification; returns data_source paths."""
    openpyxl = require_package("openpyxl")
    CellIsRule = require_package("openpyxl.formatting.rule", package_name="openpyxl").CellIsRule
    utils_mod = require_package("openpyxl.utils", package_name="openpyxl")
    column_index_from_string = utils_mod.column_index_from_string
    get_column_letter = utils_mod.get_column_letter

    if not isinstance(config, dict) or not isinstance(config.get("sheets"), list) or not config["sheets"]:
        raise ValueError("Configuration must be a JSON object with a non-empty 'sheets' list")

    wb = openpyxl.Workbook()
    styles = _theme_styles()
    protected_sources: list[str] = []
    seen_names: set[str] = set()

    for idx, sheet_cfg in enumerate(config["sheets"]):
        if not isinstance(sheet_cfg, dict):
            raise ValueError(f"sheets[{idx}] must be an object")
        sname = validate_sheet_name(str(sheet_cfg.get("name", f"Sheet{idx + 1}")))
        if sname.casefold() in seen_names:
            raise ValueError(f"Duplicate sheet name: {sname!r}")
        seen_names.add(sname.casefold())

        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = sname

        headers = sheet_cfg.get("headers") or []
        header_rows = headers if (headers and isinstance(headers[0], list)) else ([headers] if headers else [])
        data_rows = _resolve_rows(sheet_cfg, protected_sources)

        max_cols = max([len(r) for r in header_rows + data_rows] or [1])
        cur_row = 1

        # 1. Title row
        if sheet_cfg.get("title"):
            ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=max_cols)
            tcell = ws.cell(row=cur_row, column=1, value=str(sheet_cfg["title"]))
            tcell.font = styles["title_font"]
            tcell.fill = styles["title_fill"]
            tcell.alignment = styles["title_align"]
            ws.row_dimensions[cur_row].height = 28
            _apply_outer_box_border(ws, cur_row, 1, cur_row, max_cols, styles["med_navy"])
            cur_row += 1

        # 2. Header rows
        for hrow in header_rows:
            ws.row_dimensions[cur_row].height = 24
            for c_idx in range(1, max_cols + 1):
                val = hrow[c_idx - 1] if c_idx - 1 < len(hrow) else None
                cell = ws.cell(row=cur_row, column=c_idx, value=val)
                cell.font = styles["header_font"]
                cell.fill = styles["header_fill"]
                cell.alignment = styles["header_align"]
                cell.border = styles["header_border"]
            cur_row += 1

        # 3. Data rows + highlight_rows (e.g., total row)
        data_start_row = cur_row
        total_data_rows = len(data_rows)
        highlight_map: dict[int, str] = {}
        for h_item in sheet_cfg.get("highlight_rows") or []:
            r_pos = int(h_item["row_index"])
            if r_pos < 0:
                r_pos = total_data_rows + r_pos
            if 0 <= r_pos < total_data_rows:
                highlight_map[r_pos] = str(h_item.get("style", "total"))

        col_formats = {str(k).upper(): str(v) for k, v in (sheet_cfg.get("col_formats") or {}).items()}
        for fmt in col_formats.values():
            validate_number_format(fmt)
        use_zebra = bool(sheet_cfg.get("zebra", False))
        cond_rules = sheet_cfg.get("conditional_rules") or []

        for r_offset, row_vals in enumerate(data_rows):
            ws.row_dimensions[cur_row].height = 20
            is_total = highlight_map.get(r_offset) == "total"
            for c_idx in range(1, max_cols + 1):
                letter = get_column_letter(c_idx)
                val = row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else None
                if isinstance(val, str) and val.startswith("="):
                    validate_formula_text(val)

                cell = ws.cell(row=cur_row, column=c_idx, value=val)
                if is_total:
                    cell.font = styles["total_font"]
                    cell.fill = styles["total_fill"]
                    cell.border = styles["total_border"]
                else:
                    cell.font = styles["data_font"]
                    cell.fill = styles["zebra_fill"] if (use_zebra and r_offset % 2 == 1) else styles["data_fill"]
                    cell.border = styles["data_border"]
                cell.alignment = _data_alignment(val)

                if letter in col_formats:
                    cell.number_format = col_formats[letter]

                # Apply static color matching conditional_rules for literal numeric cells
                for rule in cond_rules:
                    if str(rule.get("col", "")).upper() != letter:
                        continue
                    if _matches_rule(val, str(rule.get("operator", "")), float(rule.get("value", 0))):
                        rstyle = str(rule.get("style", ""))
                        if rstyle == "negative_red":
                            cell.font = styles["neg_font_bold"] if is_total else styles["neg_font"]
                            if rule.get("with_fill"):
                                cell.fill = styles["neg_fill"]
                        elif rstyle == "positive_green":
                            cell.font = styles["pos_font_bold"] if is_total else styles["pos_font"]
                            if rule.get("with_fill"):
                                cell.fill = styles["pos_fill"]
            cur_row += 1

        data_end_row = cur_row - 1

        # Add Excel ConditionalFormatting rules on data columns
        if total_data_rows > 0:
            for rule in cond_rules:
                col_lt = str(rule.get("col", "")).upper()
                op = _CF_OPERATOR_MAP.get(str(rule.get("operator", "")))
                if not col_lt or not op:
                    continue
                rstyle = str(rule.get("style", ""))
                cf_font = styles["neg_font"] if rstyle == "negative_red" else styles["pos_font"]
                cf_fill = (
                    (styles["neg_fill"] if rstyle == "negative_red" else styles["pos_fill"])
                    if rule.get("with_fill")
                    else None
                )
                cf_range = f"{col_lt}{data_start_row}:{col_lt}{data_end_row}"
                ws.conditional_formatting.add(
                    cf_range,
                    CellIsRule(operator=op, formula=[str(rule.get("value", 0))], font=cf_font, fill=cf_fill),
                )

        # Explicit merge_ranges (e.g., multi-row headers)
        for rng in sheet_cfg.get("merge_ranges") or []:
            ws.merge_cells(str(rng))

        # Auto-merge contiguous equal non-empty values in specified columns (excluding total rows)
        if total_data_rows > 1:
            Alignment = require_package("openpyxl.styles", package_name="openpyxl").Alignment

            def _set_vcenter(anchor):
                old_al = anchor.alignment
                anchor.alignment = Alignment(
                    horizontal=old_al.horizontal if old_al else "left",
                    vertical="center",
                    wrap_text=old_al.wrap_text if old_al else False,
                )

            for col_lt in sheet_cfg.get("auto_merge_cols") or []:
                c_idx = column_index_from_string(str(col_lt).upper())
                run_start = None
                run_val = None
                for r_offset in range(total_data_rows):
                    r_num = data_start_row + r_offset
                    is_tot = highlight_map.get(r_offset) == "total"
                    val = None if is_tot else ws.cell(row=r_num, column=c_idx).value
                    if val is not None and val != "" and val == run_val:
                        continue
                    if run_start is not None and r_num - 1 > run_start:
                        ws.merge_cells(start_row=run_start, start_column=c_idx, end_row=r_num - 1, end_column=c_idx)
                        _set_vcenter(ws.cell(row=run_start, column=c_idx))
                    run_start = r_num if (val is not None and val != "") else None
                    run_val = val
                if run_start is not None and data_end_row > run_start:
                    ws.merge_cells(start_row=run_start, start_column=c_idx, end_row=data_end_row, end_column=c_idx)
                    _set_vcenter(ws.cell(row=run_start, column=c_idx))

        if total_data_rows > 0:
            _apply_outer_box_border(ws, data_start_row, 1, data_end_row, max_cols, styles["med_navy"])

        # Sub-tables (e.g., reference_matrix)
        next_sub_row = cur_row + 2
        for sub_cfg in sheet_cfg.get("sub_tables") or []:
            next_sub_row = _render_sub_table(ws, sub_cfg, next_sub_row, styles, protected_sources) + 2

        if sheet_cfg.get("freeze_panes"):
            ws.freeze_panes = str(sheet_cfg["freeze_panes"])

        autofit_worksheet(ws)

    wb.save(dest_path)
    wb.close()
    return protected_sources


def _load_config(config_arg: str) -> tuple[dict, str | None]:
    if config_arg == "-":
        raw = sys.stdin.read()
        if not raw.strip():
            raise ValueError("Empty stdin JSON config")
        return json.loads(raw), None
    path = Path(config_arg)
    if not path.is_file():
        raise ValueError(f"Config file not found: {config_arg}")
    return json.loads(path.read_text(encoding="utf-8")), config_arg


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", default="-", help="JSON config file path or '-' for stdin")
    parser.add_argument("--output", required=True, help="output .xlsx path (bare filename in ./ for delivery)")
    recalc_group = parser.add_mutually_exclusive_group()
    recalc_group.add_argument(
        "--recalc",
        dest="recalc",
        action="store_true",
        help="run LibreOffice formula recalculation before delivery (default: True)",
    )
    recalc_group.add_argument(
        "--no-recalc",
        dest="recalc",
        action="store_false",
        help="skip LibreOffice recalculation before delivery",
    )
    parser.set_defaults(recalc=True)
    parser.add_argument("--timeout", type=int, default=60)
    parser.add_argument("--protect-input", action="append", default=[])
    parser.add_argument("--question-id", help="explicit trusted task ID when router environment is unavailable")

    args = parser.parse_args(argv)
    staged: Path | None = None
    try:
        reject_windows_or_parent_path(args.output, "--output")
        if args.config != "-":
            reject_windows_or_parent_path(args.config, "--config")
        config, cfg_file = _load_config(args.config)
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".render-", suffix=".xlsx", dir=str(out_path.parent))
        os.close(fd)
        staged = Path(tmp_name)

        data_sources = render_workbook(config, staged)
        protected = [*args.protect_input, *data_sources]
        if cfg_file:
            protected.append(cfg_file)

        with question_id_configuration(args.question_id):
            delivery_data, audit_err = publish_v2_staged_deliverable(
                staged,
                args.output,
                protected_inputs=protected,
                do_recalc=args.recalc,
                timeout=args.timeout,
                status="verified",
            )
        if audit_err is not None:
            return _emit({
                "status": "error",
                "data": audit_err,
                "message": f"Render audit failed with {audit_err['total_errors']} formula error(s)",
            }, 1)

        return _emit({
            "status": "ok",
            "data": delivery_data,
            "message": "render, audit, and archive completed",
        }, 0)
    except DependencyError as exc:
        print(f"render_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:
        print(f"render_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)
    finally:
        if staged is not None and staged.exists():
            staged.unlink()


if __name__ == "__main__":
    raise SystemExit(main())
