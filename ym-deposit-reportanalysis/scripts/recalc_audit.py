"""Headless LibreOffice formula recalculation and full quality audit gate for .xlsx files."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import shutil
import sys

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import DependencyError, bootstrap, require_package  # pylint: disable=wrong-import-position
from archive_delivery import finalize_delivery, validate_delivery_output  # pylint: disable=wrong-import-position
from artifact_files import reject_windows_or_parent_path  # pylint: disable=wrong-import-position
import recalc as recalc_mod  # pylint: disable=wrong-import-position

bootstrap()

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")
_NUMERIC_TEXT_RE = re.compile(r"^-?\d+(?:\.\d+)?$")
_LITERAL_DIV0_RE = re.compile(r"/\s*0(?:\.0+)?(?![.\d])")
_FORBIDDEN_FUNC_RE = re.compile(r"(?<![A-Za-z0-9_.])(?:_xlfn\.)?(XLOOKUP|XMATCH|SORT|FILTER|UNIQUE|SEQUENCE)\s*\(", re.IGNORECASE)
_XLFN_REQUIRED_RE = re.compile(r"(?<![A-Za-z0-9_.])(TEXTJOIN|CONCAT|IFS|SWITCH|MAXIFS|MINIFS)\s*\(", re.IGNORECASE)
_QUOTED_SHEET_REF_RE = re.compile(r"'((?:[^']|'')+)'!")
_PLAIN_SHEET_REF_RE = re.compile(r"""(?<![A-Za-z0-9_.'"\[\]])([A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]*)!""")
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


def _run_or_skip_recalc(
    path: Path,
    has_formulas: bool,
    do_recalc: bool,
    timeout: int,
    warnings: list[dict | str],
) -> tuple[bool, dict | None]:
    if do_recalc and has_formulas:
        if _find_libreoffice() is None:
            msg = "LibreOffice (soffice/libreoffice) unavailable; formula recalculation skipped, running static scan only"
            print(f"recalc_audit warning: {msg}", file=sys.stderr)
            warnings.append({"type": "recalc_skipped", "message": msg})
            return True, None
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
        return False, recalc_info
    if not do_recalc and has_formulas:
        warnings.append({"type": "recalc_skipped", "message": "LibreOffice formula recalculation skipped (lightweight static audit)"})
        return True, None
    return False, None


def _build_val_grid(ws_val) -> dict[tuple[int, int], object]:
    grid: dict[tuple[int, int], object] = {}
    for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            if val is not None:
                grid[(r_idx, c_idx)] = val
    return grid


def _check_static_formula_error(formula: str, valid_sheets_cf: set[str]) -> tuple[str, str] | None:
    stripped = re.sub(r'"(?:""|[^"])*"', " ", formula)
    if stripped.count("(") != stripped.count(")"):
        return "#VALUE!", "unbalanced parentheses in formula"
    if _LITERAL_DIV0_RE.search(stripped):
        return "#DIV/0!", "literal division by zero"
    forb = _FORBIDDEN_FUNC_RE.search(stripped)
    if forb:
        return "#NAME?", f"forbidden modern function {forb.group(1).upper()}"
    xlfn = _XLFN_REQUIRED_RE.search(stripped)
    if xlfn:
        return "#NAME?", f"post-2007 function {xlfn.group(1).upper()} missing _xlfn. prefix"
    if valid_sheets_cf:
        for m in _QUOTED_SHEET_REF_RE.finditer(stripped):
            ref_name = m.group(1).replace("''", "'")
            if "[" in ref_name and "]" in ref_name:
                continue  # external workbook reference
            if ref_name.casefold() not in valid_sheets_cf:
                return "#REF!", f"referenced worksheet {ref_name!r} does not exist"
        no_quoted = _QUOTED_SHEET_REF_RE.sub(" ", stripped)
        for m in _PLAIN_SHEET_REF_RE.finditer(no_quoted):
            ref_name = m.group(1)
            if ref_name.casefold() not in valid_sheets_cf:
                return "#REF!", f"referenced worksheet {ref_name!r} does not exist"
    return None


def _inspect_audit_cell(
    sname: str,
    coord: str,
    fml_val: object,
    cached_val: object,
    state: dict,
) -> None:
    formula = _formula_text(fml_val)
    if formula is not None:
        state["total_formulas"] += 1
    err_token = _extract_error_token(cached_val)
    static_detail: str | None = None
    if err_token is None and cached_val is None and formula is None:
        err_token = _extract_error_token(fml_val)
    if err_token is None and state["recalc_skipped"] and formula is not None:
        static_hit = _check_static_formula_error(formula, state.get("valid_sheets_cf") or set())
        if static_hit is not None:
            err_token, static_detail = static_hit
    if err_token is not None:
        err_entry = {
            "sheet": sname,
            "cell": coord,
            "value": str(cached_val if cached_val is not None else err_token),
            "error_type": err_token,
            "formula": formula,
        }
        if static_detail:
            err_entry["detail"] = static_detail
        state["errors"].append(err_entry)
        state["seen_coords"].add((sname, coord))
        return
    if formula is None and _is_number_stored_as_text(fml_val):
        state["text_num_count"] += 1
        if state["text_num_count"] <= _MAX_TEXT_NUMBER_WARNINGS:
            state["warnings"].append({
                "sheet": sname,
                "cell": coord,
                "value": fml_val,
                "type": "number_stored_as_text",
                "message": f"{sname}!{coord} stores numeric string {fml_val!r} as text",
            })
        else:
            state["suppressed_text_num"] += 1


def _append_recalc_struct_errors(recalc_info: dict | None, errors: list[dict], seen_coords: set[tuple[str, str]]) -> None:
    if not (recalc_info and recalc_info.get("error_summary")):
        return
    for err_type, detail in recalc_info["error_summary"].items():
        for loc in detail.get("locations", []):
            if "!" not in loc:
                errors.append({"sheet": loc, "cell": None, "value": err_type, "error_type": err_type, "formula": None})
                continue
            sname, coord = loc.split("!", 1)
            if (sname, coord) not in seen_coords:
                errors.append({"sheet": sname, "cell": coord, "value": err_type, "error_type": err_type, "formula": None})
                seen_coords.add((sname, coord))


def _scan_workbook_cells(wb_val, wb_fml, get_column_letter, state: dict) -> None:
    try:
        state["valid_sheets_cf"] = {n.casefold() for n in wb_fml.sheetnames}
        for sname in wb_fml.sheetnames:
            val_grid = _build_val_grid(wb_val[sname])
            for r_idx, row_vals in enumerate(wb_fml[sname].iter_rows(values_only=True), start=1):
                for c_idx, fml_val in enumerate(row_vals, start=1):
                    _inspect_audit_cell(sname, f"{get_column_letter(c_idx)}{r_idx}", fml_val, val_grid.get((r_idx, c_idx)), state)
    finally:
        wb_val.close()
        wb_fml.close()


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

    has_formulas = recalc_mod.has_formulas(str(path))
    warnings: list[dict | str] = []
    recalc_skipped, recalc_info = _run_or_skip_recalc(path, has_formulas, do_recalc, timeout, warnings)
    state = {
        "recalc_skipped": recalc_skipped,
        "errors": [],
        "warnings": warnings,
        "seen_coords": set(),
        "total_formulas": 0,
        "text_num_count": 0,
        "suppressed_text_num": 0,
    }
    _scan_workbook_cells(
        openpyxl.load_workbook(path, data_only=True, read_only=True),
        openpyxl.load_workbook(path, data_only=False, read_only=True),
        require_package("openpyxl.utils", package_name="openpyxl").get_column_letter,
        state,
    )

    if state["suppressed_text_num"] > 0:
        warnings.append({
            "type": "number_stored_as_text_summary",
            "suppressed_count": state["suppressed_text_num"],
            "total_count": state["text_num_count"],
            "message": f"{state['suppressed_text_num']} additional numeric-text cells omitted (total={state['text_num_count']}); non-fatal warning",
        })
    _append_recalc_struct_errors(recalc_info, state["errors"], state["seen_coords"])
    return {
        "file": path.name,
        "has_formulas": has_formulas,
        "recalc_skipped": recalc_skipped,
        "total_formulas": state["total_formulas"],
        "total_errors": len(state["errors"]),
        "verification_done": len(state["errors"]) == 0,
        "errors": state["errors"],
        "warnings": warnings,
    }


def main(argv=None) -> int:
    """CLI entrypoint for workbook audit and optional archival."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, required=True, help="target .xlsx/.xlsm/.xltx file path")
    recalc_group = parser.add_mutually_exclusive_group()
    recalc_group.add_argument("--recalc", dest="recalc", action="store_true", help="run LibreOffice recalculation before auditing (default: False)")
    recalc_group.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation and run lightweight static audit (default)")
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
            return _emit({"status": "error", "data": report, "message": f"Audit found {report['total_errors']} formula error(s)"}, 1)

        if args.deliver:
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
    except (OSError, ValueError, TypeError, KeyError, RuntimeError) as exc:
        print(f"recalc_audit error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
