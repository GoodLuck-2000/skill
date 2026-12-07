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
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

from autofit_xlsx import autofit_worksheet
from run_xlsx_task import question_id_configuration
from xlsx_delivery import (
    coerce_tabular_cell,
    host_desktop_path_hint,
    load_cli_json_arg,
    load_data_source,
    publish_v2_staged_deliverable,
    reject_windows_or_parent_path,
)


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


def apply_edits(
    input_path: Path,
    dest_path: Path,
    ops: dict,
    *,
    autofit_modified: bool = False,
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

    suffix = input_path.suffix.lower()
    keep_vba = suffix == ".xlsm" or dest_path.suffix.lower() == ".xlsm"
    try:
        wb = openpyxl.load_workbook(
            input_path,
            data_only=False,
            keep_vba=keep_vba,
            rich_text=True,
        )
    except TypeError:
        wb = openpyxl.load_workbook(
            input_path,
            data_only=False,
            keep_vba=keep_vba,
        )
    protected_sources: list[str] = []

    try:
        for sname, sheet_ops in ops["sheets"].items():
            if sname not in wb.sheetnames:
                raise ValueError(f"Worksheet not found: {sname!r}")
            if not isinstance(sheet_ops, dict):
                raise ValueError(f"Operations for sheet {sname!r} must be an object")
            ws = wb[sname]
            modified_cols: set[int] = set()

            # 1. update_cells: change ONLY cell.value, preserving all formatting & merged anchors
            for coord, val in (sheet_ops.get("update_cells") or {}).items():
                r, c = coordinate_to_tuple(str(coord).upper())
                anchor = _resolve_anchor_cell(ws, r, c)
                anchor.value = coerce_tabular_cell(val)
                modified_cols.add(anchor.column)

            # 2. write_tables: overwrite or insert rows with optional style cloning
            for block in sheet_ops.get("write_tables") or []:
                start_cell = str(block.get("start_cell", "A1")).upper()
                start_row, start_col = coordinate_to_tuple(start_cell)
                rows = _resolve_table_rows(block, protected_sources)
                if not rows:
                    continue
                mode = str(block.get("mode", "overwrite")).lower()
                if mode not in ("overwrite", "insert"):
                    raise ValueError(f"Unsupported write_tables mode {mode!r}; expected 'overwrite' or 'insert'")
                clone_style = bool(block.get("clone_row_style", True))
                max_w = max(len(r) for r in rows)

                if mode == "insert":
                    ref_row = start_row if start_row <= ws.max_row else max(1, ws.max_row)
                    row_height, row_styles = _snapshot_row_styles(ws, ref_row, start_col, max_w)
                    ws.insert_rows(start_row, amount=len(rows))
                    _shift_merges_on_insert(ws, start_row, len(rows))
                else:
                    ref_row = start_row if start_row <= ws.max_row else max(1, start_row - 1)
                    row_height, row_styles = _snapshot_row_styles(ws, ref_row, start_col, max_w)

                for r_offset, row_vals in enumerate(rows):
                    target_r = start_row + r_offset
                    if clone_style:
                        _apply_row_style(ws, target_r, start_col, row_height, row_styles)
                    for c_offset, val in enumerate(row_vals):
                        target_c = start_col + c_offset
                        anchor = _resolve_anchor_cell(ws, target_r, target_c)
                        anchor.value = val
                        modified_cols.add(anchor.column)

            # 3. append_rows: append below max_row with last-row style cloning
            for block in sheet_ops.get("append_rows") or []:
                rows = _resolve_table_rows(block, protected_sources)
                if not rows:
                    continue
                start_col = int(block.get("start_col", 1))
                clone_style = bool(block.get("clone_last_row_style", True))
                max_w = max(len(r) for r in rows)
                last_row = ws.max_row or 1
                row_height, row_styles = _snapshot_row_styles(ws, last_row, start_col, max_w)

                start_append = (ws.max_row + 1) if ws.max_row else 1
                for r_offset, row_vals in enumerate(rows):
                    target_r = start_append + r_offset
                    if clone_style:
                        _apply_row_style(ws, target_r, start_col, row_height, row_styles)
                    for c_offset, val in enumerate(row_vals):
                        target_c = start_col + c_offset
                        anchor = _resolve_anchor_cell(ws, target_r, target_c)
                        anchor.value = val
                        modified_cols.add(anchor.column)

            if autofit_modified and modified_cols:
                autofit_worksheet(ws, columns=modified_cols, only_widen=True)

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


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, required=True, help="source .xlsx/.xlsm/.xltx file")
    parser.add_argument("--ops", required=True, help="edit operations JSON path or '-' for stdin")
    parser.add_argument("--output", required=True, help="output .xlsx path (bare filename in ./ for delivery)")
    parser.add_argument("--autofit-modified", action="store_true", help="only widen modified columns without shrinking")
    parser.add_argument("--in-place", action="store_true", help="explicitly allow overwriting --input")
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
        reject_windows_or_parent_path(args.input, "--input")
        reject_windows_or_parent_path(args.output, "--output")
        try:
            input_exists = args.input.is_file()
        except OSError:
            input_exists = False
        if not input_exists:
            raise ValueError(f"Input file not found: {args.input}{host_desktop_path_hint(args.input)}")
        ops, ops_file = _load_ops(args.ops)

        out_path = Path(args.output)
        if not args.in_place and out_path.resolve() == args.input.resolve():
            raise ValueError("Output path must not overwrite --input unless --in-place is explicitly specified")

        out_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".edit-", suffix=out_path.suffix or ".xlsx", dir=str(out_path.parent))
        os.close(fd)
        staged = Path(tmp_name)

        data_sources = apply_edits(args.input, staged, ops, autofit_modified=args.autofit_modified)
        protected = [str(args.input), *args.protect_input, *data_sources]
        if ops_file:
            protected.append(ops_file)

        with question_id_configuration(args.question_id):
            delivery_data, audit_err = publish_v2_staged_deliverable(
                staged,
                args.output,
                protected_inputs=protected,
                do_recalc=args.recalc,
                timeout=args.timeout,
                status="edited",
                allow_overwrite_protected=args.in_place,
            )
        if audit_err is not None:
            return _emit({
                "status": "error",
                "data": audit_err,
                "message": f"Edit audit failed with {audit_err['total_errors']} formula error(s)",
            }, 1)

        return _emit({
            "status": "ok",
            "data": delivery_data,
            "message": "edit, audit, and archive completed",
        }, 0)
    except DependencyError as exc:
        print(f"edit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:
        print(f"edit_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)
    finally:
        if staged is not None and staged.exists():
            staged.unlink()


if __name__ == "__main__":
    raise SystemExit(main())
