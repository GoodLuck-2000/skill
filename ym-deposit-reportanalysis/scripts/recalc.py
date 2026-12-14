"""
Excel Formula Recalculation Script
Recalculates all formulas in an Excel file using LibreOffice

LibreOffice recalculates a copy of the workbook. Only the values it computed are then written
into the workbook itself, so nothing else in the file is rewritten.
"""

import io
import json
import os
from pathlib import Path
import platform
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from xml.parsers import expat
import zipfile

try:
    from defusedxml.ElementTree import iterparse as _defused_iterparse
except ImportError:
    _defused_iterparse = None

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

# pylint: disable=wrong-import-position
from _bootstrap import DependencyError, bootstrap, require_package
from _recalc_xml import (
    EXCEL_ERRORS,
    MAIN_NS,
    MAX_MERGE_CHECKS,
    TOO_LONG,
    UNBALANCED,
    error_in,
    hidden_by_a_merge,
    merged_ranges,
    rich_text,
    row_major,
    sheet_names,
    workbook_part,
    worksheets,
    write_values,
)
import archive_delivery
from office.soffice import get_soffice_env, run_soffice
# pylint: enable=wrong-import-position

bootstrap()

MACRO_FILENAME = "Module1.xba"
SOFFICE_MISSING = "soffice not found on PATH; LibreOffice is required to recalculate"

MAX_LOCATIONS = 100

RECALCULATE_MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()
      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>"""


def has_gtimeout():
    """Return True if GNU gtimeout is available on PATH (macOS)."""
    try:
        subprocess.run(
            ["gtimeout", "--version"], capture_output=True, timeout=1, check=False
        )
        return True
    except (FileNotFoundError, subprocess.TimeoutExpired):
        return False


def _stamp(path):
    st = os.stat(path)
    return st.st_mtime_ns, st.st_size


def setup_libreoffice_macro(profile_dir: Path, timeout=30):
    """Initialize LibreOffice profile and install StarBasic RecalculateAndSave macro."""
    url = profile_dir.as_uri()
    try:
        run_soffice(
            ["--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
            capture_output=True,
            timeout=timeout,
        )
    except FileNotFoundError:
        return None, SOFFICE_MISSING
    except subprocess.TimeoutExpired:
        return None, "LibreOffice timed out creating its profile; formulas were NOT recalculated"

    macro_dir = profile_dir / "user" / "basic" / "Standard"
    if not macro_dir.exists():
        return None, "LibreOffice did not create a usable profile; formulas were NOT recalculated"

    try:
        (macro_dir / MACRO_FILENAME).write_text(RECALCULATE_MACRO)
    except OSError as e:
        return None, f"Could not install the recalculation macro: {e}"

    return url, None


def _existing_cells(ws):
    if not hasattr(ws, "iter_rows"):
        return []
    cells_map = getattr(ws, "_cells")
    return [cells_map[key] for key in sorted(cells_map)]


def _is_workbook(path):
    try:
        with zipfile.ZipFile(path) as archive:
            return workbook_part(archive) is not None
    except (OSError, zipfile.BadZipFile, expat.ExpatError, ValueError, KeyError):
        return False


def _part_that_is_not_xml(path):
    with zipfile.ZipFile(path) as archive:
        for item in archive.infolist():
            if not item.filename.endswith((".xml", ".rels")) or item.file_size > 50_000_000:
                continue
            data = archive.read(item)
            plain = data.replace(b"\x00", b"") if b"\x00" in data[:64] else data
            if b"<!" in plain:
                continue
            try:
                expat.ParserCreate().Parse(data, True)
            except expat.ExpatError as e:
                return f"{item.filename} is not well-formed XML: {e}"
    return None


def has_formulas(path):
    """Return True if any worksheet XML part appears to contain Excel formula elements."""
    try:
        with zipfile.ZipFile(path) as archive:
            for _, part_name in worksheets(archive, any_namespace=True):
                raw = archive.read(part_name)
                plain = raw.replace(b"\x00", b"") if b"\x00" in raw[:64] else raw
                if re.search(rb"<(?:\w+:)?f[\s/>]", plain):
                    return True
                if b"<!" not in plain:
                    expat.ParserCreate().Parse(raw, True)
        return False
    except (OSError, zipfile.BadZipFile, expat.ExpatError, ValueError, KeyError):
        return True


_has_formulas = has_formulas


def _no_formula_report(filename: str, abs_path: str) -> dict:
    outcome = report(filename)
    if "error" not in outcome:
        return outcome
    broken = _part_that_is_not_xml(abs_path)
    if broken:
        return {"error": f"{broken}; {filename} is unchanged"}
    return {"status": "success", "total_errors": 0, "error_summary": {}, "total_formulas": 0}


def _validate_recalc_target(filename: str) -> tuple[str | None, dict | None]:
    if not Path(filename).exists():
        return None, {"error": f"File {filename} does not exist"}
    abs_path = os.path.realpath(filename)
    if not _is_workbook(abs_path):
        return None, {"error": f"{filename} is not an .xlsx or .xlsm workbook; recalc.py cannot read it"}
    if not has_formulas(abs_path):
        return None, _no_formula_report(filename, abs_path)
    if not (os.access(abs_path, os.W_OK) and os.access(os.path.dirname(abs_path), os.W_OK)):
        return None, {"error": f"{filename} or its folder is not writable; recalc.py needs to write to both"}
    try:
        get_soffice_env()
    except (OSError, ValueError, RuntimeError) as e:
        return None, {"error": f"Could not prepare the LibreOffice environment: {e}"}
    return abs_path, None


def recalc(filename, timeout=30, force=False):
    """Recalculate workbook formulas via headless LibreOffice and patch calculated values back in."""
    del force
    abs_path, early = _validate_recalc_target(filename)
    if early is not None:
        return early

    work = tempfile.mkdtemp(prefix="recalc-lo-")
    try:
        work_copy = os.path.join(work, "copy", os.path.basename(abs_path))
        profile_dir = Path(work) / "profile"
        try:
            os.mkdir(os.path.dirname(work_copy))
            shutil.copyfile(abs_path, work_copy)
            profile_dir.mkdir()
        except OSError as e:
            return {"error": f"Could not copy {filename} for LibreOffice to work on: {e}"}
        return _recalc_with_profile(filename, abs_path, work_copy, timeout, profile_dir)
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _run_libreoffice_copy(work_copy: str, profile_url: str, timeout: int) -> str | None:
    cmd = [
        "soffice",
        "--headless",
        "--norestore",
        f"-env:UserInstallation={profile_url}",
        "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application",
        work_copy,
    ]
    if platform.system() == "Linux" and shutil.which("timeout"):
        cmd = ["timeout", str(timeout)] + cmd
    elif platform.system() == "Darwin" and has_gtimeout():
        cmd = ["gtimeout", str(timeout)] + cmd

    timed_out = f"LibreOffice timed out after {timeout}s; formulas were NOT recalculated. Re-run with a longer timeout."
    try:
        result = subprocess.run(
            cmd, capture_output=True, text=True, env=get_soffice_env(), timeout=timeout + 15, check=False
        )
    except subprocess.TimeoutExpired:
        return timed_out
    except FileNotFoundError:
        return SOFFICE_MISSING

    if result.returncode == 124:
        return timed_out
    if result.returncode != 0:
        detail = (result.stderr or "").strip() or f"soffice exited {result.returncode}"
        return f"LibreOffice failed to recalculate: {detail}"
    return None


def _recalc_with_profile(filename, abs_path, work_copy, timeout, profile_dir: Path):
    started = time.monotonic()
    profile_url, err = setup_libreoffice_macro(profile_dir, timeout=timeout)
    if err:
        return {"error": err}

    remaining = max(5, int(timeout - (time.monotonic() - started)))
    before = _stamp(work_copy)
    run_err = _run_libreoffice_copy(work_copy, profile_url, remaining)
    if run_err:
        return {"error": run_err}

    try:
        rewritten = _stamp(work_copy) != before
    except OSError:
        rewritten = False
    if not rewritten:
        return {
            "error": (
                "LibreOffice exited cleanly but never rewrote its copy of the file, so nothing was "
                "recalculated. Run it again; if the same happens, LibreOffice is not running the "
                "recalculation macro on this machine."
            )
        }

    try:
        found = write_values(abs_path, work_copy)
    except (OSError, ValueError, RuntimeError, zipfile.BadZipFile, expat.ExpatError) as e:
        why = f"which is unchanged: {str(e) or type(e).__name__}"
        return {"error": f"Could not write the new values into {filename}, {why}"}

    return report(filename, found)


def _scan_shared_strings_errors(archive: zipfile.ZipFile) -> tuple[dict[int, str], set[int]]:
    shared_errors, shared_equals = {}, set()
    if "xl/sharedStrings.xml" not in archive.namelist():
        return shared_errors, shared_equals
    with archive.open("xl/sharedStrings.xml") as part:
        index = 0
        for _, node in _defused_iterparse(part):
            if node.tag != f"{MAIN_NS}si":
                continue
            text = rich_text(node).replace("x005F_", "")
            err = error_in(text)
            if err:
                shared_errors[index] = err
            if text.startswith("="):
                shared_equals.add(index)
            index += 1
            node.clear()
    return shared_errors, shared_equals


def _scan_cell_node(node, shared_errors: dict[int, str], shared_equals: set[int]) -> tuple[bool, str | None]:
    formula = node.find(f"{MAIN_NS}f")
    is_formula = formula is not None and formula.get("t") != "dataTable"
    err = None
    cell_type = node.get("t", "n")
    if cell_type == "s":
        index = int(node.findtext(f"{MAIN_NS}v"))
        err = shared_errors.get(index)
        is_formula = is_formula or (formula is None and index in shared_equals)
    elif cell_type not in ("n", "b", "d"):
        inline = node.find(f"{MAIN_NS}is")
        text = node.findtext(f"{MAIN_NS}v") if inline is None else rich_text(inline)
        err = error_in(text or "")
        is_formula = is_formula or (formula is None and (text or "").startswith("="))
    return is_formula, err


def _scan_sheet_errors(
    sheet_name: str, xml: bytes, shared_info: tuple[dict[int, str], set[int]], state: dict
) -> None:
    shared_errors, shared_equals = shared_info
    found = []
    merged = merged_ranges(xml)
    for _, node in _defused_iterparse(io.BytesIO(xml)):
        if node.tag == f"{MAIN_NS}row":
            node.clear()
        if node.tag != f"{MAIN_NS}c":
            continue
        if node.get("r") is None:
            raise ValueError("a cell without its address")
        is_formula, err = _scan_cell_node(node, shared_errors, shared_equals)
        if not is_formula and not err:
            continue
        row, column = row_major(node.get("r"))
        state["merge_checks"] += len(merged)
        if state["merge_checks"] > MAX_MERGE_CHECKS:
            raise ValueError("too many merged ranges for this many cells")
        if hidden_by_a_merge(merged, row, column):
            continue
        state["formula_count"] += is_formula
        if err:
            found.append(((row, column), err, node.get("r")))
    for _, err, coordinate in sorted(found):
        state["error_details"][err].append(f"{sheet_name}!{coordinate}")


def _scan_xml(filename):
    if _defused_iterparse is None:
        raise ImportError("defusedxml is not installed")
    state: dict = {
        "error_details": {err: [] for err in EXCEL_ERRORS},
        "formula_count": 0,
        "merge_checks": 0,
    }
    with zipfile.ZipFile(filename) as archive:
        shared_info = _scan_shared_strings_errors(archive)
        for sheet_name, part_name in worksheets(archive):
            _scan_sheet_errors(sheet_name, archive.read(part_name), shared_info, state)
    return state["error_details"], state["formula_count"]


def _scan_with_openpyxl(filename):
    load_workbook = require_package("openpyxl").load_workbook
    array_formula_cls = require_package("openpyxl.worksheet.formula", package_name="openpyxl").ArrayFormula

    error_details = {err: [] for err in EXCEL_ERRORS}
    wb = load_workbook(filename, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for cell in _existing_cells(ws):
            if isinstance(cell.value, str):
                err = error_in(cell.value)
                if err:
                    error_details[err].append(f"{sheet_name}!{cell.coordinate}")
    wb.close()

    wb_formulas = load_workbook(filename, data_only=False)
    formula_count = 0
    for sheet_name in wb_formulas.sheetnames:
        ws = wb_formulas[sheet_name]
        for cell in _existing_cells(ws):
            v = cell.value
            if isinstance(v, array_formula_cls):
                v = v.text
            if isinstance(v, str) and v.startswith("="):
                formula_count += 1
    wb_formulas.close()

    return error_details, formula_count


def _sheet_names_too_long(filename):
    try:
        with zipfile.ZipFile(filename) as archive:
            return [name for name in sheet_names(archive) if len(name or "") > 31]
    except (OSError, zipfile.BadZipFile, ValueError):
        return []


def report(filename, found=None):
    """Verify cached formula values and XML integrity; return error summary dictionary."""
    try:
        try:
            error_details, formula_count = _scan_xml(filename)
        except Exception:  # pylint: disable=broad-exception-caught
            error_details, formula_count = _scan_with_openpyxl(filename)
    except DependencyError as e:
        return {"error": str(e), "error_code": "DEPENDENCY_ERROR"}
    except Exception as e:  # pylint: disable=broad-exception-caught
        return {"error": str(e)}

    found = found or {}
    kept = found.get("not_computed", [])
    apart = set(kept) | set(found.get("#NAME?", ()))
    in_file = [where for where in error_details["#NAME?"] if where not in apart]
    error_details["#NAME?"] = in_file + found.get("#NAME?", [])
    for error in EXCEL_ERRORS:
        if error != "#NAME?":
            error_details[error] += found.get(error, [])
    error_details[UNBALANCED] = found.get(UNBALANCED, [])
    error_details[TOO_LONG] = _sheet_names_too_long(filename)

    total_errors = sum(len(locations) for locations in error_details.values())
    result = {
        "status": "success" if total_errors == 0 else "errors_found",
        "total_errors": total_errors,
        "error_summary": {},
    }

    for err_type, locations in error_details.items():
        if locations:
            entry = {"count": len(locations), "locations": locations[:MAX_LOCATIONS]}
            if len(locations) > MAX_LOCATIONS:
                entry["locations_truncated"] = len(locations) - MAX_LOCATIONS
            result["error_summary"][err_type] = entry

    result["total_formulas"] = formula_count
    if kept:
        result["not_computed"] = {"count": len(kept), "locations": kept[:MAX_LOCATIONS]}
        if len(kept) > MAX_LOCATIONS:
            result["not_computed"]["locations_truncated"] = len(kept) - MAX_LOCATIONS
    return result


_report = report


def _parse_recalc_args(raw_args: list[str]) -> tuple[list[str], bool, list[str]]:
    deliver = False
    protect_inputs: list[str] = []
    args: list[str] = []
    i = 0
    while i < len(raw_args):
        token = raw_args[i]
        if token == "--force":
            i += 1
        elif token == "--deliver":
            deliver = True
            i += 1
        elif token == "--protect-input":
            if i + 1 >= len(raw_args):
                print(json.dumps({"error": "--protect-input requires a path argument"}, indent=2))
                sys.exit(2)
            protect_inputs.append(raw_args[i + 1])
            i += 2
        elif token.startswith("--protect-input="):
            protect_inputs.append(token.split("=", 1)[1])
            i += 1
        else:
            args.append(token)
            i += 1
    return args, deliver, protect_inputs


def _print_usage_and_exit() -> None:
    print("""Usage: python recalc.py <excel_file> [timeout_seconds] [--force] [--deliver] [--protect-input PATH]

Recalculates all formulas in an Excel file using LibreOffice.
Returns JSON with status, total_errors, total_formulas, error_summary, and optional not_computed.
With --deliver, archives the clean recalculated file (only when total_errors == 0).
On any failure the JSON has an 'error' key and no 'status'. --force is accepted and ignored.""")
    sys.exit(1)


def _deliver_recalc_result(filename: str, result: dict, protect_inputs: list[str]) -> None:
    if result.get("total_errors", 0) > 0:
        result["archive_status"] = "not_attempted"
        result["archive_user_notice"] = "公式存在错误，未执行归档；请先修复错误后重试。"
        print(json.dumps(result, indent=2, ensure_ascii=False))
        sys.exit(1)
    target = archive_delivery.validate_delivery_output(Path(filename).as_posix(), protected_inputs=protect_inputs)
    delivery = archive_delivery.finalize_delivery(target, protect_inputs, status=result["status"])
    files = delivery.get("files", [])
    result["archive_status"] = delivery.get("archive_status")
    result["archive_output"] = files[0].get("archive_output") if files else None
    result["archive_message"] = delivery.get("archive_message")
    result["archive_user_notice"] = delivery.get("archive_user_notice")
    result["files"] = files
    if delivery.get("warnings"):
        result["warnings"] = delivery["warnings"]


def main():
    """CLI entry point for LibreOffice formula recalculation and optional archiving."""
    signal.signal(signal.SIGTERM, lambda *_: sys.exit(143))
    raw_args = sys.argv[1:]
    args, deliver, protect_inputs = _parse_recalc_args(raw_args)
    if not args:
        _print_usage_and_exit()

    filename = args[0]
    try:
        timeout = int(args[1]) if len(args) > 1 else 30
    except ValueError:
        print(json.dumps({"error": f"timeout must be an integer number of seconds, got {args[1]!r}"}, indent=2))
        sys.exit(1)

    result = recalc(filename, timeout, force="--force" in raw_args)
    if deliver and "error" not in result:
        _deliver_recalc_result(filename, result, protect_inputs)
    print(json.dumps(result, indent=2, ensure_ascii=False))
    sys.exit(1 if "error" in result else 0)


if __name__ == "__main__":
    main()
