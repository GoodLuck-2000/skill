"""Lossless workbook editing & template filling: preserves original styles, formulas, charts, and merges."""

from __future__ import annotations

import argparse
from copy import copy as copy_obj
import json
import os
from pathlib import Path
import sys
import tempfile

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import DependencyError, bootstrap, require_package  # pylint: disable=wrong-import-position
from _et_compat import COMPAT_EXCEL_SUFFIXES, WPS_EXCEL_SUFFIXES, prepare_et_workbook  # pylint: disable=wrong-import-position
from autofit_xlsx import autofit_worksheet  # pylint: disable=wrong-import-position
from run_xlsx_task import question_id_configuration  # pylint: disable=wrong-import-position
from xlsx_delivery import (  # pylint: disable=wrong-import-position
    EXCEL_SUFFIXES,
    coerce_tabular_cell,
    ensure_safe_new_output,
    host_desktop_path_hint,
    inspect_ooxml_features,
    load_cli_json_arg,
    load_data_source,
    publish_v2_staged_deliverable,
    register_runtime_input,
    reject_windows_or_parent_path,
)

bootstrap()


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _resolve_anchor_cell(ws, row: int, col: int):
    """If (row, col) lies in a merged range, return the top-left anchor cell."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return ws.cell(row=row, column=col)


def _snapshot_row_styles(ws, row_idx: int, start_col: int, num_cols: int) -> tuple[float | None, list[dict]]:
    height = ws.row_dimensions[row_idx].height
    styles = []
    for offset in range(num_cols):
        cell = ws.cell(row=row_idx, column=start_col + offset)
        styles.append({
            "font": copy_obj(cell.font) if cell.has_style else None,
            "fill": copy_obj(cell.fill) if cell.has_style else None,
            "border": copy_obj(cell.border) if cell.has_style else None,
            "alignment": copy_obj(cell.alignment) if cell.has_style else None,
            "number_format": cell.number_format if cell.has_style else None,
        })
    return height, styles


def _apply_row_style(ws, row_idx: int, start_col: int, height: float | None, styles: list[dict]) -> None:
    if height is not None:
        ws.row_dimensions[row_idx].height = height
    for offset, st in enumerate(styles):
        cell = ws.cell(row=row_idx, column=start_col + offset)
        if st["font"] is not None:
            cell.font = copy_obj(st["font"])
        if st["fill"] is not None:
            cell.fill = copy_obj(st["fill"])
        if st["border"] is not None:
            cell.border = copy_obj(st["border"])
        if st["alignment"] is not None:
            cell.alignment = copy_obj(st["alignment"])
        if st["number_format"] is not None:
            cell.number_format = st["number_format"]


def _shift_merges_on_insert(ws, start_row: int, amount: int) -> None:
    """Shift merged cell ranges at or below start_row down by amount (openpyxl does not move them)."""
    if amount <= 0:
        return
    to_shift = [rng for rng in list(ws.merged_cells.ranges) if rng.min_row >= start_row]
    for rng in to_shift:
        ws.unmerge_cells(
            start_row=rng.min_row,
            start_column=rng.min_col,
            end_row=rng.max_row,
            end_column=rng.max_col,
        )
    for rng in to_shift:
        ws.merge_cells(
            start_row=rng.min_row + amount,
            start_column=rng.min_col,
            end_row=rng.max_row + amount,
            end_column=rng.max_col,
        )


def _resolve_table_rows(block: dict, protected_sources: list[str]) -> list[list[object]]:
    if "data_source" in block and block["data_source"]:
        src = str(block["data_source"])
        protected_sources.append(src)
        return load_data_source(src)
    return [[coerce_tabular_cell(c) for c in row] for row in (block.get("data") or [])]


def _load_editable_workbook(openpyxl, input_path: Path, dest_path: Path):
    suffix = input_path.suffix.lower()
    dst_suffix = dest_path.suffix.lower()
    keep_vba = suffix == ".xlsm" or dst_suffix == ".xlsm"
    try:
        wb = openpyxl.load_workbook(input_path, data_only=False, keep_vba=keep_vba, rich_text=True)
    except TypeError:
        wb = openpyxl.load_workbook(input_path, data_only=False, keep_vba=keep_vba)
    wb.template = dst_suffix == ".xltx"
    return wb


def _guard_formula_overwrite(ws, anchor, new_val: object, *, allow_overwrite_formula: bool) -> None:
    if allow_overwrite_formula:
        return
    existing = anchor.value
    existing_formula = existing.text if hasattr(existing, "text") and isinstance(existing.text, str) else existing
    if isinstance(existing_formula, str) and existing_formula.startswith("="):
        if isinstance(new_val, str) and new_val.startswith("="):
            return
        raise ValueError(
            f"Refusing to overwrite template formula cell {ws.title}!{anchor.coordinate} "
            f"({existing_formula!r}) with literal value {new_val!r}; "
            "skip formula cells or pass allow_overwrite_formula=true explicitly"
        )


def _write_table_rows(
    ws,
    rows: list[list],
    pos: tuple[int, int],
    style_info: tuple[bool, float | None, list],
    modified_cols: set[int],
    *,
    allow_overwrite_formula: bool = False,
) -> None:
    start_row, start_col = pos
    for r_offset, row_vals in enumerate(rows):
        target_r = start_row + r_offset
        if style_info[0]:
            _apply_row_style(ws, target_r, start_col, style_info[1], style_info[2])
        seen_anchors: set[tuple[int, int]] = set()
        for c_offset, val in enumerate(row_vals):
            anchor = _resolve_anchor_cell(ws, target_r, start_col + c_offset)
            anchor_key = (anchor.row, anchor.column)
            if anchor_key in seen_anchors:
                continue
            seen_anchors.add(anchor_key)
            _guard_formula_overwrite(ws, anchor, val, allow_overwrite_formula=allow_overwrite_formula)
            anchor.value = val
            modified_cols.add(anchor.column)


def _prepare_write_block_style(ws, mode: str, rows: list[list], pos: tuple[int, int]) -> tuple[float | None, list]:
    start_row, start_col = pos
    max_w = max(len(r) for r in rows)
    if mode == "insert":
        ref_row = start_row if start_row <= ws.max_row else max(1, ws.max_row)
        style_data = _snapshot_row_styles(ws, ref_row, start_col, max_w)
        ws.insert_rows(start_row, amount=len(rows))
        _shift_merges_on_insert(ws, start_row, len(rows))
        return style_data
    ref_row = start_row if start_row <= ws.max_row else max(1, start_row - 1)
    return _snapshot_row_styles(ws, ref_row, start_col, max_w)


def _apply_write_tables(ws, blocks: list[dict], coordinate_to_tuple, protected_sources: list[str], modified_cols: set[int]) -> None:
    for block in blocks:
        start_row, start_col = coordinate_to_tuple(str(block.get("start_cell", "A1")).upper())
        rows = _resolve_table_rows(block, protected_sources)
        if not rows:
            continue
        mode = str(block.get("mode", "overwrite")).lower()
        if mode not in ("overwrite", "insert"):
            raise ValueError(f"Unsupported write_tables mode {mode!r}; expected 'overwrite' or 'insert'")
        row_height, row_styles = _prepare_write_block_style(ws, mode, rows, (start_row, start_col))
        _write_table_rows(
            ws,
            rows,
            (start_row, start_col),
            (bool(block.get("clone_row_style", True)), row_height, row_styles),
            modified_cols,
            allow_overwrite_formula=bool(block.get("allow_overwrite_formula", False)),
        )


def _apply_append_rows(ws, blocks: list[dict], protected_sources: list[str], modified_cols: set[int]) -> None:
    for block in blocks:
        rows = _resolve_table_rows(block, protected_sources)
        if not rows:
            continue
        start_col = int(block.get("start_col", 1))
        row_height, row_styles = _snapshot_row_styles(ws, ws.max_row or 1, start_col, max(len(r) for r in rows))
        start_append = (ws.max_row + 1) if ws.max_row else 1
        _write_table_rows(
            ws,
            rows,
            (start_append, start_col),
            (bool(block.get("clone_last_row_style", True)), row_height, row_styles),
            modified_cols,
        )


def _collect_formula_columns(ws) -> set[int]:
    formula_cols: set[int] = set()
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_cols.add(cell.column)
    return formula_cols


def _normalize_update_cells(raw_updates) -> list[tuple[str, object]]:
    if not raw_updates:
        return []
    if isinstance(raw_updates, dict):
        return list(raw_updates.items())
    if isinstance(raw_updates, list):
        pairs: list[tuple[str, object]] = []
        get_column_letter = None
        for idx, item in enumerate(raw_updates):
            if isinstance(item, dict):
                coord = (
                    item.get("cell")
                    or item.get("coord")
                    or item.get("coordinate")
                    or item.get("ref")
                    or item.get("address")
                )
                if coord is None and "row" in item and ("col" in item or "column" in item):
                    if get_column_letter is None:
                        get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter
                    col_raw = item.get("col", item.get("column"))
                    if isinstance(col_raw, int) or (isinstance(col_raw, str) and col_raw.strip().isdigit()):
                        col_letter = get_column_letter(int(col_raw))
                    else:
                        col_letter = str(col_raw).strip().upper()
                    coord = f"{col_letter}{int(item['row'])}"
                if coord is None:
                    raise ValueError(
                        f"update_cells[{idx}] object must specify 'cell'/'coord' (or 'row'+'col') and 'value', "
                        'or pass update_cells as an object like {"B2": 123.45}'
                    )
                val = item["value"] if "value" in item else item.get("val")
                pairs.append((str(coord), val))
            elif isinstance(item, (list, tuple)) and len(item) == 2:
                pairs.append((str(item[0]), item[1]))
            else:
                raise ValueError(
                    f'update_cells[{idx}] must be {{"cell": "B2", "value": ...}} or ["B2", ...], '
                    'or pass update_cells as an object like {"B2": 123.45}'
                )
        return pairs
    raise ValueError('update_cells must be a JSON object like {"B2": 123.45} or a list of {cell, value} items')


def _apply_sheet_ops(
    ws, sheet_ops: dict, helpers: tuple[object, list[str], bool]
) -> None:
    coordinate_to_tuple, protected_sources, autofit_modified = helpers
    allow_overwrite_formula = bool(sheet_ops.get("allow_overwrite_formula", False))
    modified_cols: set[int] = set()
    for coord, val in _normalize_update_cells(sheet_ops.get("update_cells")):
        r, c = coordinate_to_tuple(str(coord).upper())
        anchor = _resolve_anchor_cell(ws, r, c)
        coerced = coerce_tabular_cell(val)
        _guard_formula_overwrite(ws, anchor, coerced, allow_overwrite_formula=allow_overwrite_formula)
        anchor.value = coerced
        modified_cols.add(anchor.column)
    _apply_write_tables(ws, sheet_ops.get("write_tables") or [], coordinate_to_tuple, protected_sources, modified_cols)
    _apply_append_rows(ws, sheet_ops.get("append_rows") or [], protected_sources, modified_cols)
    target_cols = modified_cols | (_collect_formula_columns(ws) if autofit_modified else set())
    if autofit_modified and target_cols:
        autofit_worksheet(ws, columns=target_cols, only_widen=True, respect_existing_wrap=True)


def _run_wb_edits(
    wb, ops: dict, coordinate_to_tuple, autofit_modified: bool
) -> list[str]:
    protected_sources: list[str] = []
    for sname, sheet_ops in ops["sheets"].items():
        if sname not in wb.sheetnames:
            raise ValueError(f"Worksheet not found: {sname!r}")
        if not isinstance(sheet_ops, dict):
            raise ValueError(f"Operations for sheet {sname!r} must be an object")
        _apply_sheet_ops(wb[sname], sheet_ops, (coordinate_to_tuple, protected_sources, autofit_modified))
    return protected_sources


def apply_edits(
    input_path: Path,
    dest_path: Path,
    ops: dict,
    *,
    autofit_modified: bool = True,
) -> list[str]:
    """Load input_path losslessly, apply sheet edits without clobbering styles/formulas, save to dest_path."""
    openpyxl = require_package("openpyxl")
    coordinate_to_tuple = require_package("openpyxl.utils", package_name="openpyxl").coordinate_to_tuple

    if not isinstance(ops, dict) or not isinstance(ops.get("sheets"), dict):
        raise ValueError(
            "Edit instructions must be a JSON object with a 'sheets' mapping, e.g. "
            '{"sheets": {"<工作表名>": {"update_cells": {"B6": 15210.56}, "write_tables": [...], "append_rows": [...]}}}; '
            "bare lists like [{\"row\":6,\"col\":2,\"value\":...}] are unsupported—pass valid JSON via --ops - <<'JSON' ... JSON, "
            "or use run_py.py - <<'PY' with openpyxl + xlsx_delivery.save_workbook_delivery()"
        )

    if input_path.suffix.lower() in COMPAT_EXCEL_SUFFIXES:
        with prepare_et_workbook(input_path, for_edit=True) as prep:
            wb = _load_editable_workbook(openpyxl, prep.path, dest_path)
            try:
                protected_sources = _run_wb_edits(wb, ops, coordinate_to_tuple, autofit_modified)
                if getattr(wb, "calculation", None) is not None:
                    wb.calculation.fullCalcOnLoad = True
                wb.save(dest_path)
            finally:
                wb.close()
            return protected_sources

    wb = _load_editable_workbook(openpyxl, input_path, dest_path)
    try:
        protected_sources = _run_wb_edits(wb, ops, coordinate_to_tuple, autofit_modified)
        if getattr(wb, "calculation", None) is not None:
            wb.calculation.fullCalcOnLoad = True
        wb.save(dest_path)
    finally:
        wb.close()
    return protected_sources


def _load_ops(ops_arg: str) -> tuple[dict, str | None]:
    return load_cli_json_arg(
        ops_arg,
        "--ops",
        empty_msg="Empty stdin JSON edit instructions",
        not_found_msg=f"Ops JSON file not found: {ops_arg}",
    )


def _build_edit_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True, help="source .xlsx/.xlsm/.xltx/.et/.ett file")
    parser.add_argument("--ops", required=True, help="edit operations JSON path or '-' for stdin")
    parser.add_argument("--output", required=True, help="output .xlsx path (bare filename in ./ for delivery)")
    autofit_group = parser.add_mutually_exclusive_group()
    autofit_group.add_argument(
        "--autofit-modified",
        dest="autofit_modified",
        action="store_true",
        help="only widen modified/formula columns without shrinking (default: True)",
    )
    autofit_group.add_argument(
        "--no-autofit-modified",
        dest="autofit_modified",
        action="store_false",
        help="keep original template column widths untouched",
    )
    parser.set_defaults(autofit_modified=True)
    parser.add_argument("--in-place", action="store_true", help="disabled: in-place overwrite of inputs/templates is forbidden")
    recalc_group = parser.add_mutually_exclusive_group()
    recalc_group.add_argument("--recalc", dest="recalc", action="store_true", help="run LibreOffice formula recalculation before delivery (default: False)")
    recalc_group.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation and run lightweight static audit (default)")
    parser.set_defaults(recalc=False)
    parser.add_argument("--timeout", type=int, default=60)
    parser.add_argument("--protect-input", action="append", default=[])
    parser.add_argument("--question-id", help="explicit trusted task ID when router environment is unavailable")
    return parser


def _execute_edit(args: argparse.Namespace) -> tuple[dict, int]:
    staged: Path | None = None
    try:
        reject_windows_or_parent_path(args.input, "--input")
        reject_windows_or_parent_path(args.output, "--output")
        if not args.input.is_file():
            raise ValueError(f"Input file not found: {args.input}{host_desktop_path_hint(args.input)}")
        ops, ops_file = _load_ops(args.ops)
        out_path = Path(args.output)
        if args.in_place:
            suggested_suf = args.input.suffix if args.input.suffix.lower() in EXCEL_SUFFIXES else ".xlsx"
            suggested = f"{args.input.stem}_已填充{suggested_suf}"
            raise ValueError(
                "--in-place is disabled: uploaded templates and inputs must stay untouched in ./; "
                f"use a new --output filename such as {suggested!r}"
            )
        register_runtime_input(args.input)
        pre_protected = [str(args.input), *args.protect_input]
        ensure_safe_new_output(out_path, protected_inputs=pre_protected)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".edit-", suffix=out_path.suffix or ".xlsx", dir=str(out_path.parent))
        os.close(fd)
        staged = Path(tmp_name)
        src_warnings: list[str] = []
        try:
            feats = inspect_ooxml_features(args.input)
            if feats.get("has_drawings_shapes"):
                src_warnings.append("source_has_drawings_shapes: openpyxl save may drop textboxes/shapes under xl/drawings/")
            if feats.get("has_slicers"):
                src_warnings.append("source_has_slicers: openpyxl save may drop slicers under xl/slicers/")
        except Exception:  # pylint: disable=broad-exception-caught
            pass
        data_sources = apply_edits(args.input, staged, ops, autofit_modified=args.autofit_modified)
        protected = [*pre_protected, *data_sources, *([ops_file] if ops_file else [])]
        ensure_safe_new_output(out_path, protected_inputs=protected)
        with question_id_configuration(args.question_id):
            delivery_data, audit_err = publish_v2_staged_deliverable(
                staged, args.output, protected_inputs=protected, do_recalc=args.recalc, timeout=args.timeout, status="edited", allow_overwrite_protected=False
            )
        if audit_err is not None:
            return {"status": "error", "data": audit_err, "message": f"Edit audit failed with {audit_err['total_errors']} formula error(s)"}, 1
        if src_warnings:
            delivery_data.setdefault("warnings", []).extend(src_warnings)
        return {"status": "ok", "data": delivery_data, "message": "edit, audit, and archive completed"}, 0
    finally:
        if staged is not None and staged.exists():
            staged.unlink()


def main(argv=None) -> int:
    """CLI entrypoint for lossless template editing and delivery."""
    args = _build_edit_parser().parse_args(argv)
    try:
        payload, code = _execute_edit(args)
        return _emit(payload, code)
    except DependencyError as exc:
        print(f"edit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:  # pylint: disable=broad-exception-caught
        print(f"edit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
