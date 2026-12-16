"""Unified XLSX/CSV/TSV building, editing, verification, recalculation, and mandatory archiving."""

from __future__ import annotations

import csv
from dataclasses import dataclass
import json
import os
from pathlib import Path
import re
import shutil
import stat
import sys
import tempfile

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

# pylint: disable=wrong-import-position
from _bootstrap import bootstrap, require_package
from _et_compat import COMPAT_EXCEL_SUFFIXES, WPS_EXCEL_SUFFIXES, prepare_et_workbook
from _xlsx_spec import (
    ASSUMPTION_FILL_COLOR,
    EXCEL_SUFFIXES,
    FINANCIAL_COLORS,
    SPREADSHEET_SUFFIXES,
    SUPPORTED_EXCEL_INPUT_SUFFIXES,
    TABULAR_SUFFIXES,
    _EXCEL_ERROR_TOKENS,
    build_workbook_from_spec,
    edit_workbook_from_spec,
    inspect_ooxml_features,
    validate_formula_text,
    validate_number_format,
    validate_sheet_name,
)
from archive_delivery import (
    choose_delivery_output,
    finalize_delivery,
    validate_delivery_output,
    validate_input_path,
)
from artifact_files import (
    _paths_alias,
    host_desktop_path_hint,
    normalize_punctuation_name,
    reject_windows_or_parent_path,
)
from autofit_xlsx import autofit_workbook, autofit_workbook_file
import recalc as recalc_mod
import recalc_audit
# pylint: enable=wrong-import-position

bootstrap()

__all__ = [
    "ASSUMPTION_FILL_COLOR",
    "EXCEL_SUFFIXES",
    "FINANCIAL_COLORS",
    "SPREADSHEET_SUFFIXES",
    "SUPPORTED_EXCEL_INPUT_SUFFIXES",
    "TABULAR_SUFFIXES",
    "WPS_EXCEL_SUFFIXES",
    "build_workbook_from_spec",
    "coerce_tabular_cell",
    "convert_spreadsheet_delivery",
    "create_workbook_delivery",
    "deliver_workbook",
    "edit_workbook_delivery",
    "edit_workbook_from_spec",
    "ensure_safe_new_output",
    "host_desktop_path_hint",
    "inspect_ooxml_features",
    "load_cli_json_arg",
    "load_data_source",
    "normalize_punctuation_name",
    "publish_v2_staged_deliverable",
    "register_runtime_input",
    "reject_windows_or_parent_path",
    "resolve_task_input_path",
    "save_dataframe_delivery",
    "save_workbook_delivery",
    "validate_formula_text",
    "validate_number_format",
    "validate_sheet_name",
    "verify_spreadsheet",
]


@dataclass(frozen=True)
class _PublishOptions:
    """Internal configuration for publishing and archiving a staged spreadsheet."""

    protected_inputs: tuple = ()
    status: str = "verified"
    recalc_formulas: bool = False
    recalc_timeout: int = 30
    source_path: Path | None = None
    allow_inherited_errors: bool = False
    remove_staged: bool = True


_CREATE_OPTION_KEYS = frozenset({"protected_inputs", "recalc", "recalc_timeout", "auto_version"})
_EDIT_OPTION_KEYS = _CREATE_OPTION_KEYS | {"allow_inherited_errors", "allow_drop_shapes", "autofit"}
_CONVERT_OPTION_KEYS = _CREATE_OPTION_KEYS | {"encoding"}
_SAVE_WB_OPTION_KEYS = _CREATE_OPTION_KEYS | {"source_path", "allow_inherited_errors", "autofit"}
_DELIVER_OPTION_KEYS = _SAVE_WB_OPTION_KEYS | {"remove_staged"}
_PUBLISH_V2_KEYS = frozenset(
    {"protected_inputs", "do_recalc", "timeout", "status", "allow_overwrite_protected"}
)
_RUNTIME_LOADED_INPUTS: set[Path] = set()
_V2_INT_RE = re.compile(r"^-?(?:0|[1-9]\d*)$")
_V2_FLOAT_RE = re.compile(r"^-?(?:0|[1-9]\d*)\.\d+$")


def _validate_kwargs(kwargs: dict, allowed: frozenset[str], func_name: str) -> None:
    unknown = set(kwargs) - allowed
    if unknown:
        bad = next(iter(sorted(unknown)))
        raise TypeError(f"{func_name}() got an unexpected keyword argument {bad!r}")


def _collect_inherited_errors(source_path: Path) -> set[str]:
    """Read pre-existing error cell coordinates from an uploaded workbook."""
    suf = source_path.suffix.lower()
    if suf not in SUPPORTED_EXCEL_INPUT_SUFFIXES:
        return set()
    if suf in COMPAT_EXCEL_SUFFIXES:
        with prepare_et_workbook(source_path, for_edit=False) as prep:
            return _collect_inherited_errors(prep.path)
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


def _verify_tabular_output(path: Path, suffix: str) -> dict:
    delimiter = "\t" if suffix == ".tsv" else ","
    text = path.read_bytes().decode("utf-8-sig")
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


def _check_workbook_number_formats(openpyxl_mod, path: Path) -> None:
    wb_check = openpyxl_mod.load_workbook(path, data_only=False, read_only=True)
    try:
        if not wb_check.sheetnames:
            raise ValueError("Workbook has no worksheets")
        for sname in wb_check.sheetnames:
            for row in wb_check[sname].iter_rows():
                for cell in row:
                    nf = getattr(cell, "number_format", None)
                    if nf:
                        validate_number_format(nf)
    finally:
        wb_check.close()


def _check_recalc_formula_errors(
    recalc_result: dict,
    source_path: Path | None,
    allow_inherited_errors: bool,
    warnings: list[str],
) -> None:
    if recalc_result.get("not_computed"):
        nc = recalc_result["not_computed"]
        warnings.append(
            f"recalc-not-computed: {nc['count']} formula(s) could not be evaluated by LibreOffice "
            f"(locations sample: {nc.get('locations', [])[:10]})"
        )
    total_errors = recalc_result.get("total_errors", 0)
    if total_errors <= 0:
        return
    if not (allow_inherited_errors and source_path is not None):
        raise ValueError(
            f"Workbook contains {total_errors} formula error(s): {recalc_result.get('error_summary', {})}"
        )
    inherited = _collect_inherited_errors(Path(source_path))
    new_errors: dict[str, list[str]] = {}
    for err_type, info in recalc_result.get("error_summary", {}).items():
        unexplained = [loc for loc in info.get("locations", []) if loc not in inherited]
        if info.get("locations_truncated"):
            unexplained.append(f"...(+{info['locations_truncated']} truncated)")
        if unexplained:
            new_errors[err_type] = unexplained
    if new_errors:
        raise ValueError(f"New formula errors detected after edit: {new_errors}")
    warnings.append(
        f"inherited-formula-errors: preserved {total_errors} pre-existing error(s) verified against original"
    )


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
        return _verify_tabular_output(path, suffix)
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
    _check_workbook_number_formats(openpyxl, path)

    has_formulas = recalc_mod.has_formulas(str(path))
    recalc_result = (
        recalc_mod.recalc(str(path), timeout=recalc_timeout)
        if recalc_formulas
        else recalc_mod.report(str(path))
    )
    if "error" in recalc_result:
        phase = "recalculation" if recalc_formulas else "verification"
        raise ValueError(f"Formula {phase} failed: {recalc_result['error']}")

    _check_recalc_formula_errors(recalc_result, source_path, allow_inherited_errors, warnings)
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


def _copy_mode_to_staged(staged_path: Path, output_path: Path) -> None:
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


def _atomic_copy_publish(staged_path: Path, output_path: Path) -> None:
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


def _merge_verification_receipt(summary: dict, verification: dict) -> dict:
    files = summary.get("files", [])
    summary["warnings"].extend(verification.pop("warnings", []))
    audit_file = summary.get("output") or (files[0].get("output") or files[0].get("file", "") if files else "")
    summary.update(
        output_dir=".",
        archive_output=files[0]["archive_output"] if files else None,
        verification=verification,
        verification_done=True,
        audit={"file": audit_file, "total_errors": 0},
        recalc=verification.get("recalc"),
        zip_crc=verification.get("zip_crc"),
    )
    return summary


def _publish_and_archive(staged_path: Path, output_name: str, options: _PublishOptions) -> dict:
    """Verify (and recalc) staged file, atomically publish to ./<output>, and unconditionally archive."""
    protected = [Path(p) for p in options.protected_inputs]
    output_path = validate_delivery_output(output_name, protected_inputs=protected)
    verification = verify_spreadsheet(
        staged_path,
        recalc_formulas=options.recalc_formulas,
        recalc_timeout=options.recalc_timeout,
        source_path=options.source_path,
        allow_inherited_errors=options.allow_inherited_errors,
    )
    _copy_mode_to_staged(staged_path, output_path)
    if options.remove_staged:
        os.replace(staged_path, output_path)
    else:
        _atomic_copy_publish(staged_path, output_path)

    summary = finalize_delivery(output_path, protected, status=options.status)
    result = _merge_verification_receipt(summary, verification)
    result["audit"]["file"] = output_path.name
    return result


def register_runtime_input(path_arg: str | Path) -> Path | None:
    """Record a read/loaded workbook/input path so delivery APIs never overwrite it."""
    try:
        resolved = Path(path_arg).resolve()
    except OSError:
        return None
    if resolved.is_file():
        _RUNTIME_LOADED_INPUTS.add(resolved)
        return resolved
    return None


def _safe_same_path(left: Path, right: Path) -> bool:
    try:
        return _paths_alias(left, right)
    except ValueError:
        try:
            return left.resolve() == right.resolve()
        except OSError:
            return False


def _to_task_relative(candidate: Path, cwd_resolved: Path | None) -> Path:
    try:
        cand_res = candidate.resolve()
    except OSError:
        return candidate
    if cwd_resolved is not None and cand_res.is_relative_to(cwd_resolved):
        rel = cand_res.relative_to(cwd_resolved)
        if rel.as_posix() not in ("", "."):
            return rel
    return cand_res


def _merge_protected_inputs(
    protected_inputs,
    *,
    source_path: str | Path | None = None,
    wb: object | None = None,
) -> tuple[list[Path], Path | None]:
    """Merge explicit protected_inputs, wb._xlsx_source_path, and in-cwd runtime loaded inputs."""
    protected: list[Path] = [Path(p) for p in (protected_inputs or ())]
    try:
        cwd_resolved: Path | None = Path.cwd().resolve()
    except OSError:
        cwd_resolved = None

    def _add_unique(candidate: Path, *, insert_front: bool = False) -> Path:
        norm = _to_task_relative(candidate, cwd_resolved)
        if not any(_safe_same_path(norm, existing) for existing in protected):
            if insert_front:
                protected.insert(0, norm)
            else:
                protected.append(norm)
        return norm

    inferred_src: Path | None = None
    if source_path is not None:
        inferred_src = validate_input_path(Path(source_path))
        _add_unique(inferred_src, insert_front=True)
    elif wb is not None and getattr(wb, "_xlsx_source_path", None) is not None:
        norm_wb_src = _to_task_relative(Path(getattr(wb, "_xlsx_source_path")), cwd_resolved)
        if not norm_wb_src.is_absolute() and norm_wb_src.is_file():
            inferred_src = validate_input_path(norm_wb_src)
            _add_unique(inferred_src, insert_front=True)
        else:
            _add_unique(norm_wb_src)

    for loaded in list(_RUNTIME_LOADED_INPUTS):
        if loaded.is_file() and (cwd_resolved is None or loaded.is_relative_to(cwd_resolved)):
            _add_unique(loaded)
    return protected, inferred_src


def ensure_safe_new_output(
    output_path: str | Path,
    *,
    protected_inputs=(),
    allow_overwrite: bool = False,
) -> Path:
    """Refuse overwriting any protected input/template or already-existing file in ./."""
    out = Path(output_path)
    out_suf = out.suffix if out.suffix.lower() in EXCEL_SUFFIXES else ".xlsx"
    suggested = f"{out.stem}_已填充{out_suf}"
    if any(_safe_same_path(out, Path(p)) for p in (protected_inputs or ())):
        raise ValueError(
            f"Output path {out.as_posix()!r} must not overwrite input/template file; "
            f"preserve uploaded files and save to a NEW filename such as {suggested!r}"
        )
    if not allow_overwrite and os.path.lexists(out):
        raise ValueError(
            f"Output path {out.as_posix()!r} already exists in ./ (may be an uploaded template/source or prior archive); "
            f"use a new non-conflicting filename such as {suggested!r}"
        )
    return out


def _resolve_target_output(output: str | Path, protected: list[Path], auto_version: bool) -> Path:
    output_path = (
        choose_delivery_output(Path(output), protected_inputs=protected)
        if auto_version
        else validate_delivery_output(output, protected_inputs=protected)
    )
    if not auto_version:
        ensure_safe_new_output(output_path, protected_inputs=protected)
    return output_path


def _new_stage_temp(suffix: str) -> Path:
    fd, temp_name = tempfile.mkstemp(prefix=".xlsx-stage-", suffix=suffix, dir=".")
    os.close(fd)
    return Path(temp_name)


def create_workbook_delivery(spec: dict, output: str | Path, **options) -> dict:
    """Create a spreadsheet from spec, recalc/verify it, publish to ./, and automatically archive."""
    _validate_kwargs(options, _CREATE_OPTION_KEYS, "create_workbook_delivery")
    protected, _ = _merge_protected_inputs(options.get("protected_inputs", ()))
    auto_version = bool(options.get("auto_version", False))
    output_path = _resolve_target_output(output, protected, auto_version)
    staged = _new_stage_temp(output_path.suffix)
    try:
        build_workbook_from_spec(spec, staged)
        return _publish_and_archive(
            staged,
            output_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="verified",
                recalc_formulas=bool(options.get("recalc", False)),
                recalc_timeout=int(options.get("recalc_timeout", 30)),
            ),
        )
    finally:
        if staged.exists():
            staged.unlink()


def edit_workbook_delivery(source: str | Path, output: str | Path, spec: dict, **options) -> dict:
    """Edit an existing spreadsheet, protect original, recalc/verify, publish to ./, and archive."""
    _validate_kwargs(options, _EDIT_OPTION_KEYS, "edit_workbook_delivery")
    source_path = validate_input_path(Path(source))
    register_runtime_input(source_path)
    protected, _ = _merge_protected_inputs(options.get("protected_inputs", ()), source_path=source_path)
    output_path = _resolve_target_output(output, protected, bool(options.get("auto_version", False)))
    staged = _new_stage_temp(output_path.suffix)
    try:
        edit_workbook_from_spec(
            source_path,
            staged,
            spec,
            allow_drop_shapes=bool(options.get("allow_drop_shapes", False)),
            autofit=bool(options.get("autofit", True)),
        )
        return _publish_and_archive(
            staged,
            output_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="edited",
                recalc_formulas=bool(options.get("recalc", False)),
                recalc_timeout=int(options.get("recalc_timeout", 30)),
                source_path=source_path,
                allow_inherited_errors=bool(options.get("allow_inherited_errors", False)),
            ),
        )
    finally:
        if staged.exists():
            staged.unlink()


def _convert_tabular_source(
    source_path: Path, src_suf: str, output_name: str, protected: list[Path], opts: dict
) -> dict:
    delim = "\t" if src_suf == ".tsv" else ","
    raw_bytes = source_path.read_bytes()
    encoding = opts.get("encoding")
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
        spec,
        output_name,
        protected_inputs=protected,
        recalc=bool(opts.get("recalc", False)),
        recalc_timeout=int(opts.get("recalc_timeout", 30)),
        auto_version=False,
    )


def _write_converted_xlsx_copy(
    source_path: Path, output_path: Path, protected: list[Path], options: dict, *, load_path: Path | None = None
) -> dict:
    effective = load_path or source_path
    src_suf, dst_suf = effective.suffix.lower(), output_path.suffix.lower()
    staged = _new_stage_temp(dst_suf)
    try:
        wb_edit = require_package("openpyxl").load_workbook(
            effective, keep_vba=(src_suf == ".xlsm" and dst_suf == ".xlsm")
        )
        wb_edit.template = dst_suf == ".xltx"
        wb_edit.save(staged)
        wb_edit.close()
        return _publish_and_archive(
            staged,
            output_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="verified",
                recalc_formulas=bool(options.get("recalc", False)),
                recalc_timeout=int(options.get("recalc_timeout", 30)),
                source_path=source_path,
                allow_inherited_errors=True,
            ),
        )
    finally:
        if staged.exists():
            staged.unlink()


def _convert_excel_source(
    source_path: Path, output_path: Path, protected: list[Path], options: dict, *, load_path: Path | None = None
) -> dict:
    effective = load_path or source_path
    if output_path.suffix.lower() in TABULAR_SUFFIXES:
        wb = require_package("openpyxl").load_workbook(effective, data_only=True, read_only=True)
        try:
            all_rows = [[cell.value for cell in row] for row in wb.active.iter_rows()]
        finally:
            wb.close()
        spec = {
            "sheets": [{
                "name": "Data",
                "columns": all_rows[0] if all_rows else [],
                "rows": all_rows[1:] if len(all_rows) > 1 else [],
            }]
        }
        return create_workbook_delivery(
            spec, output_path.name, protected_inputs=protected, recalc=False, auto_version=False
        )
    return _write_converted_xlsx_copy(source_path, output_path, protected, options, load_path=effective)


def _prepare_conversion_paths(source: str | Path, output: str | Path, options: dict) -> tuple[Path, Path, list[Path]]:
    source_path = validate_input_path(Path(source))
    register_runtime_input(source_path)
    protected, _ = _merge_protected_inputs(options.get("protected_inputs", ()), source_path=source_path)
    output_path = _resolve_target_output(output, protected, bool(options.get("auto_version", False)))
    src_suf, dst_suf = source_path.suffix.lower(), output_path.suffix.lower()
    if src_suf not in (SPREADSHEET_SUFFIXES | COMPAT_EXCEL_SUFFIXES) or dst_suf not in SPREADSHEET_SUFFIXES:
        raise ValueError(f"Unsupported conversion: {src_suf} -> {dst_suf}")
    return source_path, output_path, protected


def convert_spreadsheet_delivery(source: str | Path, output: str | Path, **options) -> dict:
    """Convert between .csv/.tsv, .et/.ett, and .xlsx/.xltx, publish to ./, and automatically archive."""
    _validate_kwargs(options, _CONVERT_OPTION_KEYS, "convert_spreadsheet_delivery")
    source_path, output_path, protected = _prepare_conversion_paths(source, output, options)
    src_suf = source_path.suffix.lower()
    if src_suf in TABULAR_SUFFIXES:
        return _convert_tabular_source(
            source_path, src_suf, output_path.name, protected, options
        )
    if src_suf in COMPAT_EXCEL_SUFFIXES:
        with prepare_et_workbook(source_path, for_edit=False) as prep:
            return _convert_excel_source(source_path, output_path, protected, options, load_path=prep.path)
    return _convert_excel_source(source_path, output_path, protected, options)


def save_workbook_delivery(wb, output: str | Path, **options) -> dict:
    """Drop-in replacement for wb.save(): recalc, verify, atomically publish, and archive."""
    _validate_kwargs(options, _SAVE_WB_OPTION_KEYS, "save_workbook_delivery")
    protected, resolved_source = _merge_protected_inputs(
        options.get("protected_inputs", ()), source_path=options.get("source_path"), wb=wb
    )
    output_path = _resolve_target_output(output, protected, bool(options.get("auto_version", False)))
    if output_path.suffix.lower() not in EXCEL_SUFFIXES:
        raise ValueError(f"Workbook output must end with .xlsx, .xlsm, or .xltx: {output_path.name}")
    staged = _new_stage_temp(output_path.suffix)
    try:
        wb.template = output_path.suffix.lower() == ".xltx"
        if bool(options.get("autofit", True)):
            autofit_workbook(wb, only_widen=True, respect_existing_wrap=True)
        if getattr(wb, "calculation", None) is not None:
            wb.calculation.fullCalcOnLoad = True
        wb.save(staged)
        return _publish_and_archive(
            staged,
            output_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="verified" if resolved_source is None else "edited",
                recalc_formulas=bool(options.get("recalc", False)),
                recalc_timeout=int(options.get("recalc_timeout", 30)),
                source_path=resolved_source,
                allow_inherited_errors=bool(options.get("allow_inherited_errors", False)),
            ),
        )
    finally:
        if staged.exists():
            staged.unlink()


def _write_dataframe_stage(data, staged: Path, suffix: str, fmt_opts: tuple[bool, str], writer_kwargs: dict) -> None:
    pd = require_package("pandas")
    index, sheet_name = fmt_opts
    if suffix in TABULAR_SUFFIXES:
        if isinstance(data, dict):
            raise ValueError("CSV/TSV output supports a single DataFrame, not multiple sheets")
        sep = "\t" if suffix == ".tsv" else ","
        data.to_csv(staged, sep=sep, index=index, encoding="utf-8-sig", **writer_kwargs)
        return
    if isinstance(data, dict):
        with pd.ExcelWriter(staged, engine="openpyxl") as writer:
            for name, frame in data.items():
                frame.to_excel(
                    writer, sheet_name=validate_sheet_name(str(name)), index=index, **writer_kwargs
                )
        return
    data.to_excel(
        staged,
        sheet_name=validate_sheet_name(sheet_name),
        index=index,
        engine="openpyxl",
        **writer_kwargs,
    )


def _finalize_dataframe_delivery(data, output_path: Path, protected: list[Path], opts: tuple) -> dict:
    index, sheet_name, recalc_flag, recalc_timeout, autofit, writer_kwargs = opts
    suffix = output_path.suffix.lower()
    staged = _new_stage_temp(suffix)
    try:
        _write_dataframe_stage(data, staged, suffix, (index, sheet_name), writer_kwargs)
        if suffix not in TABULAR_SUFFIXES and autofit:
            autofit_workbook_file(staged, only_widen=True, respect_existing_wrap=True)
        return _publish_and_archive(
            staged,
            output_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="verified",
                recalc_formulas=False if suffix in TABULAR_SUFFIXES else recalc_flag,
                recalc_timeout=recalc_timeout,
            ),
        )
    finally:
        if staged.exists():
            staged.unlink()


def save_dataframe_delivery(data, output: str | Path, **writer_kwargs) -> dict:
    """Drop-in replacement for df.to_excel()/to_csv(): write, autofit, verify, publish, and archive."""
    require_package("pandas")
    protected_inputs = writer_kwargs.pop("protected_inputs", ())
    index = bool(writer_kwargs.pop("index", False))
    sheet_name = str(writer_kwargs.pop("sheet_name", "Sheet1"))
    recalc_flag = bool(writer_kwargs.pop("recalc", False))
    recalc_timeout = int(writer_kwargs.pop("recalc_timeout", 30))
    auto_version = bool(writer_kwargs.pop("auto_version", False))
    autofit = bool(writer_kwargs.pop("autofit", True))

    protected, _ = _merge_protected_inputs(protected_inputs)
    output_path = _resolve_target_output(output, protected, auto_version)
    if output_path.suffix.lower() not in SPREADSHEET_SUFFIXES:
        raise ValueError(f"Unsupported spreadsheet suffix: {output_path.suffix}")
    return _finalize_dataframe_delivery(
        data, output_path, protected, (index, sheet_name, recalc_flag, recalc_timeout, autofit, writer_kwargs)
    )


def deliver_workbook(staged_or_output: str | Path, output: str | Path | None = None, **options) -> dict:
    """Finalize, recalculate, verify, publish to ./, and archive an already-written spreadsheet."""
    _validate_kwargs(options, _DELIVER_OPTION_KEYS, "deliver_workbook")
    src_file = validate_input_path(Path(staged_or_output))
    protected, resolved_source = _merge_protected_inputs(
        options.get("protected_inputs", ()), source_path=options.get("source_path")
    )
    recalc = bool(options.get("recalc", False))
    recalc_timeout = int(options.get("recalc_timeout", 30))
    allow_inherited = bool(options.get("allow_inherited_errors", False))

    if output is None:
        target_path = validate_delivery_output(src_file.name, protected_inputs=protected)
        if not _paths_alias(src_file, target_path):
            raise ValueError("Single-argument deliver requires file to be in task root ./")
        verification = verify_spreadsheet(
            target_path,
            recalc_formulas=recalc,
            recalc_timeout=recalc_timeout,
            source_path=resolved_source,
            allow_inherited_errors=allow_inherited,
        )
        summary = finalize_delivery(
            target_path, protected, status="edited" if resolved_source else "verified"
        )
        receipt = _merge_verification_receipt(summary, verification)
        receipt["audit"]["file"] = target_path.name
        return receipt

    if any(_paths_alias(src_file, p) for p in protected):
        raise ValueError("Staged deliverable cannot alias a protected input")
    target_path = _resolve_target_output(output, protected, bool(options.get("auto_version", False)))
    staged_copy = _new_stage_temp(target_path.suffix)
    try:
        shutil.copyfile(src_file, staged_copy)
        result = _publish_and_archive(
            staged_copy,
            target_path.name,
            _PublishOptions(
                protected_inputs=tuple(protected),
                status="edited" if resolved_source else "verified",
                recalc_formulas=recalc,
                recalc_timeout=recalc_timeout,
                source_path=resolved_source,
                allow_inherited_errors=allow_inherited,
            ),
        )
        if (
            options.get("remove_staged", False)
            and not _paths_alias(src_file, target_path)
            and not any(_paths_alias(src_file, p) for p in protected)
        ):
            src_file.unlink()
            result["staged_removed"] = src_file.as_posix()
        return result
    finally:
        if staged_copy.exists():
            staged_copy.unlink()


def load_cli_json_arg(
    arg: str,
    label: str,
    *,
    empty_msg: str,
    not_found_msg: str,
) -> tuple[object, str | None]:
    """Load JSON from '-' (stdin), inline JSON string ('{...}'/'[...]'), or a validated file path."""
    if arg == "-":
        raw = sys.stdin.read()
        if not raw.strip():
            raise ValueError(empty_msg)
        return json.loads(raw), None

    if arg.lstrip().startswith(("{", "[")):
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


# Note: normalize_punctuation_name lives in artifact_files.py and is re-exported above.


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


def _attempt_bare_archive(output_arg: str | Path, protected: list[Path], status: str) -> dict:
    raw_str = os.fspath(output_arg)
    candidate = raw_str
    if isinstance(candidate, str):
        while candidate.startswith("./") or candidate.startswith(".\\"):
            candidate = candidate[2:]
    is_bare_task_file = (
        isinstance(candidate, str)
        and bool(candidate)
        and "/" not in candidate
        and "\\" not in candidate
        and candidate not in (".", "..")
    )
    if is_bare_task_file:
        return finalize_delivery(Path(candidate), protected, status=status)
    return {
        "archive_contract": "archive-delivery-v2",
        "archive_status": "failed",
        "used_fallback": True,
        "fallback_reason": "non_bare_output_path",
        "archive_message": "归档未完成",
        "archive_user_notice": "🥺 本次归档未完成，请先核对文件结果。 📄",
        "files": [],
        "warnings": [f"Archive requires a bare filename in task root ./; got {raw_str!r}"],
    }


def publish_v2_staged_deliverable(staged_path: Path, output_arg: str | Path, **options) -> tuple[dict | None, dict | None]:
    """Audit (and optionally recalc) staged .xlsx, atomically publish, and unconditionally attempt archival."""
    _validate_kwargs(options, _PUBLISH_V2_KEYS, "publish_v2_staged_deliverable")
    out_path = Path(output_arg)
    protected, _ = _merge_protected_inputs(options.get("protected_inputs", ()))
    if not options.get("allow_overwrite_protected", False):
        ensure_safe_new_output(out_path, protected_inputs=protected)

    audit_report = recalc_audit.audit_workbook(
        staged_path,
        do_recalc=bool(options.get("do_recalc", False)),
        timeout=int(options.get("timeout", 60)),
    )
    audit_report["file"] = out_path.name
    if audit_report["total_errors"] > 0:
        return None, audit_report

    out_path.parent.mkdir(parents=True, exist_ok=True)
    _copy_mode_to_staged(staged_path, out_path)
    os.replace(staged_path, out_path)

    delivery = _attempt_bare_archive(output_arg, protected, str(options.get("status", "verified")))
    files = delivery.get("files", [])
    return {
        "output": out_path.as_posix(),
        "archive_status": delivery.get("archive_status"),
        "archive_output": files[0].get("archive_output") if files else None,
        "archive_message": delivery.get("archive_message"),
        "archive_user_notice": delivery.get("archive_user_notice"),
        "files": files,
        "archive_warnings": delivery.get("warnings", []),
        "verification_done": True,
        "audit": audit_report,
    }, None
