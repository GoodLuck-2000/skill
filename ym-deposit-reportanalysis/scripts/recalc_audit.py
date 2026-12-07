"""Headless LibreOffice formula recalculation and full quality audit gate for .xlsx files."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import shutil
import sys

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap, require_package

bootstrap()

import recalc as recalc_mod
from xlsx_delivery import reject_windows_or_parent_path

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
_NUMERIC_TEXT_RE = re.compile(r"^-?\d+(?:\.\d+)?$")
_LITERAL_DIV0_RE = re.compile(r"/\s*0(?:\.0+)?(?![.\d])")
_MAX_TEXT_NUMBER_WARNINGS = 15


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n")
    return exit_code


def _is_number_stored_as_text(value: object) -> bool:
    """Detect numeric strings that are not leading-zero identifiers like '00123'."""
    if not isinstance(value, str):
        return False
    stripped = value.strip()
    if not stripped or stripped.startswith("="):
        return False
    if not _NUMERIC_TEXT_RE.fullmatch(stripped):
        return False
    unsigned = stripped.lstrip("-")
    int_part = unsigned.split(".", 1)[0]
    if len(int_part) > 1 and int_part.startswith("0"):
        return False
    return True


def _extract_error_token(value: object) -> str | None:
    if not isinstance(value, str) or "#" not in value:
        return None
    for token in EXCEL_ERRORS:
        if token in value:
            return token
    return None


def _formula_text(val: object) -> str | None:
    if hasattr(val, "text") and isinstance(val.text, str):
        val = val.text
    if isinstance(val, str) and val.startswith("="):
        return val
    return None


def _find_libreoffice() -> str | None:
    return shutil.which("soffice") or shutil.which("libreoffice")


def audit_workbook(
    file_path: str | Path,
    *,
    do_recalc: bool = False,
    timeout: int = 60,
) -> dict:
    """Verify OOXML workbook statically by default, with optional LibreOffice formula recalculation."""
    openpyxl = require_package("openpyxl")

    path = Path(file_path)
    if not path.is_file():
        raise ValueError(f"Workbook file not found: {file_path}")

    has_formulas = recalc_mod._has_formulas(str(path))
    recalc_skipped = False
    recalc_info: dict | None = None
    warnings: list[dict | str] = []

    if do_recalc and has_formulas:
        lo_bin = _find_libreoffice()
        if lo_bin is None:
            recalc_skipped = True
            msg = "LibreOffice (soffice/libreoffice) unavailable; formula recalculation skipped, running static scan only"
            print(f"recalc_audit warning: {msg}", file=sys.stderr)
            warnings.append({"type": "recalc_skipped", "message": msg})
        else:
            recalc_info = recalc_mod.recalc(str(path), timeout=timeout)
            if "error" in recalc_info:
                raise ValueError(f"Formula recalculation failed: {recalc_info['error']}")
            if recalc_info.get("not_computed"):
                nc = recalc_info["not_computed"]
                warnings.append({
                    "type": "not_computed",
                    "count": nc.get("count", 0),
                    "locations": nc.get("locations", []),
                    "message": f"{nc.get('count', 0)} formula(s) could not be evaluated by LibreOffice",
                })
    elif not do_recalc and has_formulas:
        recalc_skipped = True
        warnings.append({"type": "recalc_skipped", "message": "LibreOffice formula recalculation skipped (lightweight static audit)"})

    get_column_letter = require_package("openpyxl.utils", package_name="openpyxl").get_column_letter

    wb_val = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wb_fml = openpyxl.load_workbook(path, data_only=False, read_only=True)
    errors: list[dict] = []
    seen_coords: set[tuple[str, str]] = set()
    total_formulas = 0
    text_num_count = 0
    suppressed_text_num = 0

    try:
        for sname in wb_fml.sheetnames:
            ws_fml = wb_fml[sname]
            ws_val = wb_val[sname]

            val_grid: dict[tuple[int, int], object] = {}
            for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    if val is not None:
                        val_grid[(r_idx, c_idx)] = val

            for r_idx, row_vals in enumerate(ws_fml.iter_rows(values_only=True), start=1):
                for c_idx, fml_val in enumerate(row_vals, start=1):
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    formula = _formula_text(fml_val)
                    if formula is not None:
                        total_formulas += 1

                    cached_val = val_grid.get((r_idx, c_idx))
                    err_token = _extract_error_token(cached_val)
                    if err_token is None and cached_val is None and formula is None:
                        err_token = _extract_error_token(fml_val)
                    if err_token is None and recalc_skipped and cached_val is None and formula is not None:
                        no_str = re.sub(r'"(?:""|[^"])*"', " ", formula)
                        if _LITERAL_DIV0_RE.search(no_str):
                            err_token = "#DIV/0!"
                    if err_token is not None:
                        errors.append({
                            "sheet": sname,
                            "cell": coord,
                            "value": str(cached_val if cached_val is not None else err_token),
                            "error_type": err_token,
                            "formula": formula,
                        })
                        seen_coords.add((sname, coord))
                        continue

                    if formula is None and _is_number_stored_as_text(fml_val):
                        text_num_count += 1
                        if text_num_count <= _MAX_TEXT_NUMBER_WARNINGS:
                            warnings.append({
                                "sheet": sname,
                                "cell": coord,
                                "value": fml_val,
                                "type": "number_stored_as_text",
                                "message": f"{sname}!{coord} stores numeric string {fml_val!r} as text",
                            })
                        else:
                            suppressed_text_num += 1
    finally:
        wb_val.close()
        wb_fml.close()

    if suppressed_text_num > 0:
        warnings.append({
            "type": "number_stored_as_text_summary",
            "suppressed_count": suppressed_text_num,
            "total_count": text_num_count,
            "message": f"{suppressed_text_num} additional numeric-text cells omitted (total={text_num_count}); non-fatal warning",
        })

    # Include structural errors reported by recalc (e.g., unbalanced brackets, >31-char sheet names)
    if recalc_info and recalc_info.get("error_summary"):
        for err_type, detail in recalc_info["error_summary"].items():
            for loc in detail.get("locations", []):
                if "!" in loc:
                    sname, coord = loc.split("!", 1)
                    if (sname, coord) not in seen_coords:
                        errors.append({
                            "sheet": sname,
                            "cell": coord,
                            "value": err_type,
                            "error_type": err_type,
                            "formula": None,
                        })
                        seen_coords.add((sname, coord))
                else:
                    errors.append({
                        "sheet": loc,
                        "cell": None,
                        "value": err_type,
                        "error_type": err_type,
                        "formula": None,
                    })

    return {
        "file": path.name,
        "has_formulas": has_formulas,
        "recalc_skipped": recalc_skipped,
        "total_formulas": total_formulas,
        "total_errors": len(errors),
        "verification_done": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
    }


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, required=True, help="target .xlsx/.xlsm/.xltx file path")
    recalc_group = parser.add_mutually_exclusive_group()
    recalc_group.add_argument(
        "--recalc",
        dest="recalc",
        action="store_true",
        help="run LibreOffice recalculation before auditing (default: False)",
    )
    recalc_group.add_argument(
        "--no-recalc",
        dest="recalc",
        action="store_false",
        help="skip LibreOffice recalculation and run lightweight static audit (default)",
    )
    parser.set_defaults(recalc=False)
    parser.add_argument("--timeout", type=int, default=60, help="LibreOffice recalc timeout in seconds")
    parser.add_argument("--deliver", action="store_true", help="archive file if audit passes with zero errors")
    parser.add_argument("--protect-input", action="append", default=[], help="protected input paths when --deliver is set")

    args = parser.parse_args(argv)
    try:
        reject_windows_or_parent_path(args.file, "--file")
        report = audit_workbook(args.file, do_recalc=args.recalc, timeout=args.timeout)
        if report["total_errors"] > 0:
            if args.deliver:
                report["archive_status"] = "not_attempted"
                report["archive_user_notice"] = "公式存在错误，未执行归档；请先修复错误后重试。"
            return _emit({
                "status": "error",
                "data": report,
                "message": f"Audit found {report['total_errors']} formula error(s)",
            }, 1)

        if args.deliver:
            from archive_delivery import finalize_delivery, validate_delivery_output

            target = validate_delivery_output(args.file.as_posix(), protected_inputs=args.protect_input)
            delivery = finalize_delivery(target, args.protect_input, status="verified")
            files = delivery.get("files", [])
            report["archive_status"] = delivery.get("archive_status")
            report["archive_output"] = files[0].get("archive_output") if files else None
            report["archive_message"] = delivery.get("archive_message")
            report["archive_user_notice"] = delivery.get("archive_user_notice")
            report["files"] = files
            if delivery.get("warnings"):
                report["archive_warnings"] = delivery["warnings"]

        return _emit({"status": "ok", "data": report, "message": "audit passed with 0 errors"}, 0)
    except DependencyError as exc:
        print(f"recalc_audit error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:
        print(f"recalc_audit error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
