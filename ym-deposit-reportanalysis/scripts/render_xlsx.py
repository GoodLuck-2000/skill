"""Config-driven Excel renderer enforcing corporate_blue visual spec, autofit, and audit."""

from __future__ import annotations

import argparse
from copy import copy as copy_obj
import datetime
import json
import operator
import os
from pathlib import Path
import re
import sys
import tempfile

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

# pylint: disable=wrong-import-position
from _bootstrap import DependencyError, bootstrap, require_package
from autofit_xlsx import autofit_worksheet
from run_xlsx_task import question_id_configuration
from xlsx_delivery import (
    coerce_tabular_cell,
    ensure_safe_new_output,
    load_cli_json_arg,
    load_data_source,
    publish_v2_staged_deliverable,
    reject_windows_or_parent_path,
    validate_formula_text,
    validate_number_format,
    validate_sheet_name,
)
# pylint: enable=wrong-import-position

bootstrap()

FONT_FAMILY = "微软雅黑"
_DATE_STR_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$")
_RULE_COMPARISONS = {
    "<": operator.lt,
    "<=": operator.le,
    ">": operator.gt,
    ">=": operator.ge,
    "==": operator.eq,
    "=": operator.eq,
    "!=": operator.ne,
    "<>": operator.ne,
}
_COND_STYLE_KEYS = {
    "negative_red": ("neg_font", "neg_font_bold", "neg_fill"),
    "positive_green": ("pos_font", "pos_font_bold", "pos_fill"),
}


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _theme_styles():
    styles_mod = require_package("openpyxl.styles", package_name="openpyxl")
    alignment_cls = styles_mod.Alignment
    border_cls = styles_mod.Border
    font_cls = styles_mod.Font
    fill_cls = styles_mod.PatternFill
    side_cls = styles_mod.Side

    thin_gray = side_cls(style="thin", color="D1D5DB")
    thin_slate = side_cls(style="thin", color="CBD5E1")
    thin_hdr_inner = side_cls(style="thin", color="E2E8F0")
    med_navy = side_cls(style="medium", color="1E3A5F")
    med_dark = side_cls(style="medium", color="0F172A")
    thin_total_top = side_cls(style="thin", color="94A3B8")

    return {
        "title_font": font_cls(name=FONT_FAMILY, size=14, bold=True, color="1F2937"),
        "title_fill": fill_cls(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid"),
        "title_align": alignment_cls(horizontal="center", vertical="center"),
        "header_font": font_cls(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF"),
        "header_fill": fill_cls(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid"),
        "header_align": alignment_cls(horizontal="center", vertical="center", wrap_text=True),
        "header_border": border_cls(
            left=thin_hdr_inner, right=thin_hdr_inner, top=thin_hdr_inner, bottom=med_dark
        ),
        "sub_header_font": font_cls(name=FONT_FAMILY, size=10, bold=True, color="1E3A5F"),
        "sub_header_fill": fill_cls(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid"),
        "sub_header_align": alignment_cls(horizontal="center", vertical="center", wrap_text=True),
        "sub_header_border": border_cls(
            left=thin_slate, right=thin_slate, top=thin_slate, bottom=thin_slate
        ),
        "data_font": font_cls(name=FONT_FAMILY, size=10, bold=False, color="111827"),
        "data_fill": fill_cls(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        "zebra_fill": fill_cls(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"),
        "data_border": border_cls(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray),
        "total_font": font_cls(name=FONT_FAMILY, size=10, bold=True, color="111827"),
        "total_fill": fill_cls(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid"),
        "total_border": border_cls(
            left=thin_gray, right=thin_gray, top=thin_total_top, bottom=med_navy
        ),
        "neg_font": font_cls(name=FONT_FAMILY, size=10, bold=False, color="DC2626"),
        "neg_font_bold": font_cls(name=FONT_FAMILY, size=10, bold=True, color="DC2626"),
        "neg_fill": fill_cls(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
        "pos_font": font_cls(name=FONT_FAMILY, size=10, bold=False, color="16A34A"),
        "pos_font_bold": font_cls(name=FONT_FAMILY, size=10, bold=True, color="16A34A"),
        "pos_fill": fill_cls(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
        "med_navy": med_navy,
    }


def _data_alignment(value: object, *, is_code: bool = False):
    alignment_cls = require_package("openpyxl.styles", package_name="openpyxl").Alignment

    if isinstance(value, (datetime.date, datetime.datetime)):
        return alignment_cls(horizontal="center", vertical="center")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return alignment_cls(horizontal="right", vertical="center")
    if isinstance(value, str):
        stripped = value.strip()
        if stripped.startswith("="):
            return alignment_cls(horizontal="right", vertical="center")
        if _DATE_STR_RE.fullmatch(stripped) or is_code or (len(stripped) > 1 and stripped.isdigit() and stripped.startswith("0")):
            return alignment_cls(horizontal="center", vertical="center")
    return alignment_cls(horizontal="left", vertical="center")


def _apply_outer_box_border(ws, box_bounds: tuple[int, int, int, int], side) -> None:
    border_cls = require_package("openpyxl.styles", package_name="openpyxl").Border
    min_row, min_col, max_row, max_col = box_bounds

    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            if r not in (min_row, max_row) and c not in (min_col, max_col):
                continue
            cell = ws.cell(row=r, column=c)
            old = cell.border
            cell.border = border_cls(
                left=side if c == min_col else (copy_obj(old.left) if old else None),
                right=side if c == max_col else (copy_obj(old.right) if old else None),
                top=side if r == min_row else (copy_obj(old.top) if old else None),
                bottom=side if r == max_row else (copy_obj(old.bottom) if old else None),
            )


def _matches_rule(value: object, op_str: str, threshold: float) -> bool:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    cmp_fn = _RULE_COMPARISONS.get(op_str)
    return cmp_fn(float(value), float(threshold)) if cmp_fn is not None else False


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


def _write_title_banner(
    ws,
    row_num: int,
    col_span: tuple[int, int],
    title_spec: tuple[str, str, int],
    styles: dict,
) -> int:
    start_col, end_col = col_span
    title_text, font_key, row_height = title_spec
    ws.merge_cells(start_row=row_num, start_column=start_col, end_row=row_num, end_column=end_col)
    tcell = ws.cell(row=row_num, column=start_col, value=title_text)
    tcell.font = styles[font_key]
    tcell.fill = styles["title_fill"]
    tcell.alignment = styles["title_align"]
    ws.row_dimensions[row_num].height = row_height
    _apply_outer_box_border(ws, (row_num, start_col, row_num, end_col), styles["med_navy"])
    return row_num + 1


def _write_header_rows(
    ws,
    cur_row: int,
    col_span: tuple[int, int],
    header_rows: list[list[object]],
    style_spec: tuple[dict, str, int],
) -> int:
    start_col, max_cols = col_span
    styles, prefix, row_height = style_spec
    for hrow in header_rows:
        ws.row_dimensions[cur_row].height = row_height
        for offset in range(max_cols):
            val = hrow[offset] if offset < len(hrow) else None
            cell = ws.cell(row=cur_row, column=start_col + offset, value=val)
            cell.font = styles[f"{prefix}_font"]
            cell.fill = styles[f"{prefix}_fill"]
            cell.alignment = styles[f"{prefix}_align"]
            cell.border = styles[f"{prefix}_border"]
        cur_row += 1
    return cur_row


def _write_sub_body_cell(
    ws,
    pos: tuple[int, int, str],
    val: object,
    col_formats: dict,
    styles: dict,
) -> None:
    cur_row, c_idx, letter = pos
    if isinstance(val, str) and val.startswith("="):
        validate_formula_text(val)
    cell = ws.cell(row=cur_row, column=c_idx, value=val)
    cell.font = styles["data_font"]
    cell.fill = styles["data_fill"]
    cell.alignment = _data_alignment(val)
    cell.border = styles["data_border"]
    if letter in col_formats and col_formats[letter]:
        cell.number_format = validate_number_format(str(col_formats[letter]))


def _write_sub_body_row(
    ws, cur_row: int, col_span: tuple[int, int], row: list[object], body_ctx: tuple[dict, dict, object]
) -> None:
    start_col, max_cols = col_span
    col_formats, styles, get_column_letter = body_ctx
    ws.row_dimensions[cur_row].height = 20
    for offset in range(max_cols):
        c_idx = start_col + offset
        val = row[offset] if offset < len(row) else None
        _write_sub_body_cell(ws, (cur_row, c_idx, get_column_letter(c_idx)), val, col_formats, styles)


def _write_sub_body_rows(
    ws,
    cur_row: int,
    col_span: tuple[int, int],
    body_rows: list[list[object]],
    body_ctx: tuple[dict, dict, object],
) -> int:
    start_col, max_cols = col_span
    data_start = cur_row
    for row in body_rows:
        _write_sub_body_row(ws, cur_row, col_span, row, body_ctx)
        cur_row += 1

    if body_rows:
        bounds = (data_start, start_col, cur_row - 1, start_col + max_cols - 1)
        _apply_outer_box_border(ws, bounds, body_ctx[1]["med_navy"])
    return cur_row


def _render_sub_table(
    ws, sub_cfg: dict, default_start_row: int, styles: dict, protected_sources: list[str]
) -> int:
    start_row = int(sub_cfg.get("start_row") or default_start_row)
    start_col = int(sub_cfg.get("start_col", 1))
    rows = _resolve_rows(sub_cfg, protected_sources)
    if not rows:
        return start_row

    headers = sub_cfg.get("headers")
    header_rows = (headers if isinstance(headers[0], list) else [headers]) if headers else [rows[0]]
    body_rows = rows if headers else rows[1:]
    max_cols = max([len(r) for r in header_rows + body_rows] or [1])
    cur_row = start_row

    if sub_cfg.get("title"):
        cur_row = _write_title_banner(
            ws,
            cur_row,
            (start_col, start_col + max_cols - 1),
            (str(sub_cfg["title"]), "sub_header_font", 24),
            styles,
        )

    cur_row = _write_header_rows(
        ws, cur_row, (start_col, max_cols), header_rows, (styles, "sub_header", 22)
    )
    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter
    sub_ctx = (sub_cfg.get("col_formats") or {}, styles, get_column_letter)
    return _write_sub_body_rows(ws, cur_row, (start_col, max_cols), body_rows, sub_ctx)


def _build_highlight_map(sheet_cfg: dict, total_data_rows: int) -> dict[int, str]:
    highlight_map: dict[int, str] = {}
    for h_item in sheet_cfg.get("highlight_rows") or []:
        r_pos = int(h_item["row_index"])
        if r_pos < 0:
            r_pos = total_data_rows + r_pos
        if 0 <= r_pos < total_data_rows:
            highlight_map[r_pos] = str(h_item.get("style", "total"))
    return highlight_map


def _apply_cell_cond_rules(
    cell,
    cell_info: tuple[object, str, bool],
    cond_rules: list[dict],
    styles: dict,
) -> None:
    val, letter, is_total = cell_info
    for rule in cond_rules:
        if str(rule.get("col", "")).upper() != letter:
            continue
        if not _matches_rule(val, str(rule.get("operator", "")), float(rule.get("value", 0))):
            continue
        style_keys = _COND_STYLE_KEYS.get(str(rule.get("style", "")))
        if style_keys is None:
            continue
        font_key, bold_key, fill_key = style_keys
        cell.font = styles[bold_key if is_total else font_key]
        if rule.get("with_fill"):
            cell.fill = styles[fill_key]


def _write_sheet_data_cell(
    ws,
    cell_pos: tuple[int, int, str, bool],
    val: object,
    alt_fill,
    cell_ctx: tuple[dict, list[dict], dict],
) -> None:
    cur_row, c_idx, letter, is_total = cell_pos
    col_formats, cond_rules, styles = cell_ctx
    if isinstance(val, str) and val.startswith("="):
        validate_formula_text(val)

    cell = ws.cell(row=cur_row, column=c_idx, value=val)
    cell.font = styles["total_font" if is_total else "data_font"]
    cell.fill = styles["total_fill"] if is_total else alt_fill
    cell.border = styles["total_border" if is_total else "data_border"]
    cell.alignment = _data_alignment(val)
    if letter in col_formats:
        cell.number_format = col_formats[letter]
    _apply_cell_cond_rules(cell, (val, letter, is_total), cond_rules, styles)


def _write_sheet_data_row(
    ws,
    row_spec: tuple[int, int, int, bool, bool],
    row_vals: list[object],
    row_ctx: tuple[dict, list[dict], dict, object],
) -> None:
    cur_row, r_offset, max_cols, is_total, use_zebra = row_spec
    ws.row_dimensions[cur_row].height = 20
    alt_fill = row_ctx[2]["zebra_fill" if (use_zebra and r_offset % 2 == 1) else "data_fill"]
    for c_idx in range(1, max_cols + 1):
        _write_sheet_data_cell(
            ws,
            (cur_row, c_idx, row_ctx[3](c_idx), is_total),
            row_vals[c_idx - 1] if c_idx - 1 < len(row_vals) else None,
            alt_fill,
            row_ctx[:3],
        )


def _write_sheet_data_rows(
    ws,
    start_row: int,
    max_cols: int,
    data_rows: list[list[object]],
    sheet_ctx: tuple[dict, dict, object],
) -> int:
    sheet_cfg = sheet_ctx[0]
    highlight_map = _build_highlight_map(sheet_cfg, len(data_rows))
    col_formats = {str(k).upper(): str(v) for k, v in (sheet_cfg.get("col_formats") or {}).items()}
    for fmt in col_formats.values():
        validate_number_format(fmt)
    row_ctx = (col_formats, sheet_cfg.get("conditional_rules") or [], sheet_ctx[1], sheet_ctx[2])

    cur_row = start_row
    for r_offset, row_vals in enumerate(data_rows):
        row_spec = (
            cur_row,
            r_offset,
            max_cols,
            highlight_map.get(r_offset) == "total",
            bool(sheet_cfg.get("zebra", False)),
        )
        _write_sheet_data_row(ws, row_spec, row_vals, row_ctx)
        cur_row += 1
    return cur_row


def _add_sheet_cf_rules(
    ws,
    row_span: tuple[int, int],
    cond_rules: list[dict],
    styles: dict,
    cell_is_rule_cls,
) -> None:
    data_start_row, data_end_row = row_span
    for rule in cond_rules:
        col_lt = str(rule.get("col", "")).upper()
        op_name = _CF_OPERATOR_MAP.get(str(rule.get("operator", "")))
        style_keys = _COND_STYLE_KEYS.get(str(rule.get("style", "")))
        if not col_lt or not op_name:
            continue
        font_key, _, fill_key = style_keys or ("pos_font", "pos_font_bold", "pos_fill")
        cf_fill = styles[fill_key] if rule.get("with_fill") else None
        cf_range = f"{col_lt}{data_start_row}:{col_lt}{data_end_row}"
        ws.conditional_formatting.add(
            cf_range,
            cell_is_rule_cls(
                operator=op_name,
                formula=[str(rule.get("value", 0))],
                font=styles[font_key],
                fill=cf_fill,
            ),
        )


def _set_vcenter(anchor, alignment_cls) -> None:
    old_al = anchor.alignment
    anchor.alignment = alignment_cls(
        horizontal=old_al.horizontal if old_al else "left",
        vertical="center",
        wrap_text=old_al.wrap_text if old_al else False,
    )


def _merge_single_column_runs(
    ws,
    c_idx: int,
    row_span: tuple[int, int],
    highlight_map: dict[int, str],
    alignment_cls,
) -> None:
    data_start_row, total_data_rows = row_span
    data_end_row = data_start_row + total_data_rows - 1
    run_start = None
    run_val = None
    for r_offset in range(total_data_rows):
        r_num = data_start_row + r_offset
        val = None if highlight_map.get(r_offset) == "total" else ws.cell(row=r_num, column=c_idx).value
        if val is not None and val != "" and val == run_val:
            continue
        if run_start is not None and r_num - 1 > run_start:
            ws.merge_cells(
                start_row=run_start, start_column=c_idx, end_row=r_num - 1, end_column=c_idx
            )
            _set_vcenter(ws.cell(row=run_start, column=c_idx), alignment_cls)
        run_start = r_num if (val is not None and val != "") else None
        run_val = val
    if run_start is not None and data_end_row > run_start:
        ws.merge_cells(
            start_row=run_start, start_column=c_idx, end_row=data_end_row, end_column=c_idx
        )
        _set_vcenter(ws.cell(row=run_start, column=c_idx), alignment_cls)


def _finalize_sheet_layout(
    ws,
    sheet_cfg: dict,
    data_box: tuple[int, int, int],
    total_data_rows: int,
    context: dict,
) -> None:
    data_start_row, data_end_row, max_cols = data_box
    if total_data_rows > 0:
        _add_sheet_cf_rules(
            ws,
            (data_start_row, data_end_row),
            sheet_cfg.get("conditional_rules") or [],
            context["styles"],
            context["cell_is_rule"],
        )

    for rng in sheet_cfg.get("merge_ranges") or []:
        ws.merge_cells(str(rng))

    if total_data_rows > 1 and sheet_cfg.get("auto_merge_cols"):
        highlight_map = _build_highlight_map(sheet_cfg, total_data_rows)
        for col_lt in sheet_cfg["auto_merge_cols"]:
            c_idx = context["column_index_from_string"](str(col_lt).upper())
            _merge_single_column_runs(
                ws, c_idx, (data_start_row, total_data_rows), highlight_map, context["alignment_cls"]
            )

    if total_data_rows > 0:
        _apply_outer_box_border(
            ws, (data_start_row, 1, data_end_row, max_cols), context["styles"]["med_navy"]
        )


def _render_single_sheet(wb, sheet_spec: tuple[int, dict], context: dict) -> None:
    idx, sheet_cfg = sheet_spec
    if not isinstance(sheet_cfg, dict):
        raise ValueError(f"sheets[{idx}] must be an object")
    sname = validate_sheet_name(str(sheet_cfg.get("name", f"Sheet{idx + 1}")))
    if sname.casefold() in context["seen_names"]:
        raise ValueError(f"Duplicate sheet name: {sname!r}")
    context["seen_names"].add(sname.casefold())

    ws = wb.active if idx == 0 else wb.create_sheet()
    ws.title = sname
    headers = sheet_cfg.get("headers") or []
    header_rows = (
        headers if (headers and isinstance(headers[0], list)) else ([headers] if headers else [])
    )
    data_rows = _resolve_rows(sheet_cfg, context["protected_sources"])
    max_cols = max([len(r) for r in header_rows + data_rows] or [1])
    cur_row = 1

    if sheet_cfg.get("title"):
        cur_row = _write_title_banner(
            ws, cur_row, (1, max_cols), (str(sheet_cfg["title"]), "title_font", 28), context["styles"]
        )
    cur_row = _write_header_rows(
        ws, cur_row, (1, max_cols), header_rows, (context["styles"], "header", 24)
    )

    data_start_row = cur_row
    cur_row = _write_sheet_data_rows(
        ws, cur_row, max_cols, data_rows, (sheet_cfg, context["styles"], context["get_column_letter"])
    )
    _finalize_sheet_layout(
        ws, sheet_cfg, (data_start_row, cur_row - 1, max_cols), len(data_rows), context
    )

    next_sub_row = cur_row + 2
    for sub_cfg in sheet_cfg.get("sub_tables") or []:
        next_sub_row = _render_sub_table(
            ws, sub_cfg, next_sub_row, context["styles"], context["protected_sources"]
        ) + 2

    if sheet_cfg.get("freeze_panes"):
        ws.freeze_panes = str(sheet_cfg["freeze_panes"])
    autofit_worksheet(ws)


def render_workbook(config: dict, dest_path: Path) -> list[str]:
    """Build workbook matching Section 1 corporate_blue visual specification; returns sources."""
    openpyxl = require_package("openpyxl")
    utils_mod = require_package("openpyxl.utils", package_name="openpyxl")
    if not isinstance(config, dict) or not isinstance(config.get("sheets"), list) or not config["sheets"]:
        raise ValueError("Configuration must be a JSON object with a non-empty 'sheets' list")

    wb = openpyxl.Workbook()
    context = {
        "styles": _theme_styles(),
        "protected_sources": [],
        "seen_names": set(),
        "get_column_letter": utils_mod.get_column_letter,
        "column_index_from_string": utils_mod.column_index_from_string,
        "cell_is_rule": require_package("openpyxl.formatting.rule", package_name="openpyxl").CellIsRule,
        "alignment_cls": require_package("openpyxl.styles", package_name="openpyxl").Alignment,
    }
    for idx, sheet_cfg in enumerate(config["sheets"]):
        _render_single_sheet(wb, (idx, sheet_cfg), context)

    if getattr(wb, "calculation", None) is not None:
        wb.calculation.fullCalcOnLoad = True
    wb.save(dest_path)
    wb.close()
    return context["protected_sources"]


def _load_config(config_arg: str) -> tuple[dict, str | None]:
    return load_cli_json_arg(
        config_arg,
        "--config",
        empty_msg="Empty stdin JSON config",
        not_found_msg=f"Config file not found: {config_arg}",
    )


def main(argv=None) -> int:
    """CLI entry point for config-driven Excel rendering, audit, and archiving."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", default="-", help="JSON config file path or '-' for stdin")
    parser.add_argument("--output", required=True, help="output .xlsx path (bare filename in ./ for delivery)")
    recalc_group = parser.add_mutually_exclusive_group()
    recalc_group.add_argument(
        "--recalc",
        dest="recalc",
        action="store_true",
        help="run LibreOffice formula recalculation before delivery (default: False)",
    )
    recalc_group.add_argument(
        "--no-recalc",
        dest="recalc",
        action="store_false",
        help="skip LibreOffice recalculation and run lightweight static audit (default)",
    )
    parser.set_defaults(recalc=False)
    parser.add_argument("--timeout", type=int, default=60)
    parser.add_argument("--protect-input", action="append", default=[])
    parser.add_argument("--question-id", help="explicit trusted task ID when router environment is unavailable")

    args = parser.parse_args(argv)
    staged: Path | None = None
    try:
        reject_windows_or_parent_path(args.output, "--output")
        config, cfg_file = _load_config(args.config)
        out_path = Path(args.output)
        ensure_safe_new_output(out_path, protected_inputs=args.protect_input)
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
    except (OSError, ValueError, TypeError, KeyError, LookupError, ArithmeticError, RuntimeError) as exc:
        print(f"render_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)
    finally:
        if staged is not None and staged.exists():
            staged.unlink()


if __name__ == "__main__":
    raise SystemExit(main())
