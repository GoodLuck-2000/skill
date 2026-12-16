"""Inspect .xlsx/.xlsm/.xltx/.et/.ett/.csv/.tsv/.xls spreadsheets safely with summary and bounded slices."""

from __future__ import annotations

import argparse
from contextlib import redirect_stdout
from functools import partial
import io
import json
import math
from pathlib import Path
import posixpath
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

if __package__ in (None, ""):
    _SCRIPTS_DIR = str(Path(__file__).resolve().parent)
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)

# pylint: disable=wrong-import-position
from _bootstrap import DependencyError, bootstrap, require_package
from _et_compat import (
    WPS_EXCEL_SUFFIXES,
    WPS_TEXT_SUFFIXES,
    UnsupportedETError,
    cfb_sheets_to_inspect_payload,
    describe_et_capabilities,
    inspect_cfb_or_zip_et,
    inspect_et_grid_fallback,
    prepare_et_workbook,
    sniff_et_format,
)
from _inspect_fallbacks import (
    CELL_COORD_RE,
    CFB_SIGNATURE,
    MAX_DEFAULT_SLICE_COLS,
    InspectQuery,
    build_grid_summary_and_slice,
    col_to_index,
    collect_sparse_preview_rows,
    grid_cell_value,
    inspect_csv,
    inspect_xls,
    null_cell_getter,
    parse_cols_spec,
    parse_rows_spec,
    parse_xml_bytes,
    resolve_sheet_name,
)
from office.runtime import check_runtime
from xlsx_delivery import (
    EXCEL_SUFFIXES,
    TABULAR_SUFFIXES,
    host_desktop_path_hint,
    inspect_ooxml_features,
    resolve_task_input_path,
)
# pylint: enable=wrong-import-position

bootstrap()

UNSUPPORTED_WPS_SUFFIXES = WPS_TEXT_SUFFIXES
_INSPECT_OPTION_KEYS = frozenset({"cols", "unmerge_fill", "max_cell_len"})
_ZIP_MERGE_RE = re.compile(rb'<(?:\w+:)?mergeCell\b[^>]*\bref="([^"]+)"')
_ZIP_DIM_RE = re.compile(rb'<(?:\w+:)?dimension\b[^>]*\bref="([^"]+)"')
_ZIP_FORMULA_RE = re.compile(rb'<(?:\w+:)?f[\s/>]')


def _emit(payload: dict, exit_code: int = 0) -> int:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False) + "\n")
    return exit_code


def _merged_grid_value(
    slice_grid: dict[tuple[int, int], object],
    merge_extra: dict[tuple[int, int], object],
    r: int,
    c: int,
) -> object:
    return slice_grid[(r, c)] if (r, c) in slice_grid else merge_extra.get((r, c))


def _parse_merge_ref(ref: str) -> tuple[int, int, int, int] | None:
    parts = ref.split(":")
    if len(parts) == 1:
        m = CELL_COORD_RE.match(parts[0].strip())
        if not m:
            return None
        r, c = int(m.group(2)), col_to_index(m.group(1))
        return (r, r, c, c)
    if len(parts) == 2:
        m1 = CELL_COORD_RE.match(parts[0].strip())
        m2 = CELL_COORD_RE.match(parts[1].strip())
        if not m1 or not m2:
            return None
        return (int(m1.group(2)), int(m2.group(2)), col_to_index(m1.group(1)), col_to_index(m2.group(1)))
    return None


def _load_ooxml_shared_strings(zf: zipfile.ZipFile, norm_to_raw: dict[str, str]) -> list[str]:
    shared_strings: list[str] = []
    if "xl/sharedstrings.xml" not in norm_to_raw:
        return shared_strings
    sst_root = parse_xml_bytes(zf.read(norm_to_raw["xl/sharedstrings.xml"]))
    for si in sst_root:
        if si.tag.rsplit("}", 1)[-1] != "si":
            continue
        parts: list[str] = []
        for child in si:
            ctag = child.tag.rsplit("}", 1)[-1]
            if ctag == "t":
                parts.append(child.text or "")
            elif ctag == "r":
                parts.extend(sub.text or "" for sub in child if sub.tag.rsplit("}", 1)[-1] == "t")
        shared_strings.append("".join(parts))
    return shared_strings


def _load_ooxml_sheet_entries(
    zf: zipfile.ZipFile, norm_to_raw: dict[str, str]
) -> list[tuple[str, str | None, str]]:
    rels_map: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in norm_to_raw:
        rels_root = parse_xml_bytes(zf.read(norm_to_raw["xl/_rels/workbook.xml.rels"]))
        for rel in rels_root:
            rid = rel.get("Id")
            tgt = (rel.get("Target") or "").replace("\\", "/").lstrip("/")
            if rid and tgt:
                joined = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
                rels_map[rid] = posixpath.normpath(joined).lstrip("./").lower()

    sheet_entries: list[tuple[str, str | None, str]] = []
    if "xl/workbook.xml" in norm_to_raw:
        wb_root = parse_xml_bytes(zf.read(norm_to_raw["xl/workbook.xml"]))
        for elem in wb_root.iter():
            if elem.tag.rsplit("}", 1)[-1] == "sheet":
                sname = elem.get("name", "")
                rid = next((v for k, v in elem.attrib.items() if k.endswith("}id") or k == "id"), None)
                sstate = elem.get("state") or "visible"
                sheet_entries.append((sname, rels_map.get(rid or ""), sstate))
    return sheet_entries


def _parse_ooxml_numeric(raw_txt: str) -> object:
    try:
        num = int(raw_txt) if re.fullmatch(r"-?\d+", raw_txt) else float(raw_txt)
        return None if (isinstance(num, float) and (math.isnan(num) or math.isinf(num))) else num
    except ValueError:
        return raw_txt


def _decode_ooxml_cell(
    elem, shared_strings: list[str], pos_hint: tuple[int, int] = (0, 0)
) -> tuple[int, int, object, bool]:
    match = CELL_COORD_RE.match((elem.get("r") or "").strip())
    if match:
        r_idx, c_idx = int(match.group(2)), col_to_index(match.group(1))
    else:
        r_idx = max(1, pos_hint[0])
        c_idx = pos_hint[1] + 1
    children = {child.tag.rsplit("}", 1)[-1]: child for child in elem}
    f_el, v_el, is_el = children.get("f"), children.get("v"), children.get("is")
    has_formula = f_el is not None and bool((f_el.text or "").strip())
    ctype = elem.get("t", "")
    val: object = None
    if ctype == "inlineStr" and is_el is not None:
        val = "".join(el.text or "" for el in is_el.iter() if el.tag.rsplit("}", 1)[-1] == "t")
    elif v_el is not None and v_el.text is not None:
        if ctype == "s":
            try:
                val = shared_strings[int(v_el.text)]
            except (ValueError, IndexError):
                val = v_el.text
        elif ctype == "b":
            val = v_el.text.strip() in ("1", "true", "True")
        elif ctype in ("str", "e"):
            val = v_el.text.strip()
        else:
            val = _parse_ooxml_numeric(v_el.text.strip())
    elif f_el is not None and f_el.text:
        val = "=" + f_el.text
    return r_idx, c_idx, val, has_formula


def _consume_ooxml_elem(elem, shared_strings: list[str], state: dict) -> None:
    tag = elem.tag.rsplit("}", 1)[-1]
    if tag == "mergeCell":
        ref = elem.get("ref")
        if ref:
            state["merges"].append(ref)
            bounds = _parse_merge_ref(ref)
            if bounds:
                state["merge_bounds"].append(bounds)
                state["max_r"] = max(state["max_r"], bounds[1])
                state["max_c"] = max(state["max_c"], bounds[3])
    elif tag == "row":
        r_attr = (elem.get("r") or "").strip()
        state["cur_row"] = int(r_attr) if r_attr.isdigit() else (state["cur_row"] + 1)
        state["cur_col"] = 0
    elif tag == "c":
        r_idx, c_idx, val, has_formula = _decode_ooxml_cell(
            elem, shared_strings, (state["cur_row"], state["cur_col"])
        )
        state["cur_row"], state["cur_col"] = r_idx, c_idx
        state["formula_count"] += int(has_formula)
        if val is not None:
            state["grid"][(r_idx, c_idx)] = val
            state["max_r"] = max(state["max_r"], r_idx)
            state["max_c"] = max(state["max_c"], c_idx)


def _parse_ooxml_ws_meta(
    raw_xml: bytes, sname: str, shared_strings: list[str], max_cell_len: int, *, sheet_state: str = "visible"
) -> dict:
    state: dict = {
        "grid": {}, "merges": [], "merge_bounds": [], "formula_count": 0, "max_r": 0, "max_c": 0,
        "cur_row": 0, "cur_col": 0,
    }
    for elem in parse_xml_bytes(raw_xml).iter():
        _consume_ooxml_elem(elem, shared_strings, state)

    getter = partial(grid_cell_value, state["grid"])
    preview, data_max_col = collect_sparse_preview_rows(state["grid"], max_cell_len)
    return {
        "name": sname,
        **({"sheet_state": sheet_state} if sheet_state != "visible" else {}),
        "max_row": state["max_r"],
        "max_col": state["max_c"],
        "data_max_row": max((r for (r, _c) in state["grid"]), default=min(state["max_r"], 200)),
        "data_max_col": data_max_col or min(state["max_c"], MAX_DEFAULT_SLICE_COLS),
        "merges": state["merges"],
        "merge_bounds": state["merge_bounds"],
        "formula_count": state["formula_count"],
        "preview_rows": preview,
        "cell_getter": getter,
    }


def _fallback_sheet_meta(
    zf: zipfile.ZipFile,
    norm_to_raw: dict[str, str],
    sheet_spec: tuple[int, str, str | None, str],
    shared_strings: list[str],
    max_cell_len: int,
) -> dict:
    idx, sname, tgt_norm, sstate = sheet_spec
    if not tgt_norm or tgt_norm not in norm_to_raw:
        guess = f"xl/worksheets/sheet{idx}.xml"
        tgt_norm = guess if guess in norm_to_raw else None
    if tgt_norm and "chartsheet" in tgt_norm:
        return {
            "name": sname, "sheet_type": "chartsheet",
            **({"sheet_state": sstate} if sstate != "visible" else {}),
            "max_row": 0, "max_col": 0,
            "data_max_row": 0, "data_max_col": 0, "merges": [], "merge_bounds": [],
            "formula_count": 0, "preview_rows": [], "cell_getter": null_cell_getter,
        }
    if tgt_norm and tgt_norm in norm_to_raw:
        return _parse_ooxml_ws_meta(
            zf.read(norm_to_raw[tgt_norm]), sname, shared_strings, max_cell_len, sheet_state=sstate
        )
    return {
        "name": sname,
        **({"sheet_state": sstate} if sstate != "visible" else {}),
        "max_row": 0, "max_col": 0, "data_max_row": 0, "data_max_col": 0,
        "merges": [], "merge_bounds": [], "formula_count": 0, "preview_rows": [],
        "cell_getter": null_cell_getter,
    }


def _inspect_xlsx_xml_fallback(path: Path, features: dict, query: InspectQuery) -> dict:
    """Stdlib OOXML parser fallback when openpyxl fails on corrupt styles/drawings/NaN cells."""
    with zipfile.ZipFile(path, "r") as zf:
        norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
        shared_strings = _load_ooxml_shared_strings(zf, norm_to_raw)
        sheet_entries = _load_ooxml_sheet_entries(zf, norm_to_raw)
        sheet_names = [s for s, _, _ in sheet_entries]
        sheets_meta = [
            _fallback_sheet_meta(zf, norm_to_raw, (idx, sname, tgt, sstate), shared_strings, query.max_cell_len)
            for idx, (sname, tgt, sstate) in enumerate(sheet_entries, start=1)
        ]

    extra = {
        "has_drawings_shapes": features["has_drawings_shapes"],
        "has_slicers": features["has_slicers"],
    }
    return build_grid_summary_and_slice(
        (path.name, path.suffix.lower().lstrip("."), extra), sheet_names, sheets_meta, query
    )


def _scan_single_zip_sheet(zf: zipfile.ZipFile, norm_to_raw: dict[str, str], tgt_norm: str | None) -> dict:
    is_chart = bool(tgt_norm and "chartsheet" in tgt_norm)
    merges: list[str] = []
    merge_bounds: list[tuple[int, int, int, int]] = []
    formula_count = 0
    dim_max_row = 0
    dim_max_col = 0
    if not is_chart and tgt_norm and tgt_norm in norm_to_raw:
        raw_xml = zf.read(norm_to_raw[tgt_norm])
        for match_bytes in _ZIP_MERGE_RE.findall(raw_xml):
            ref = match_bytes.decode("utf-8", "replace")
            merges.append(ref)
            bounds = _parse_merge_ref(ref)
            if bounds:
                merge_bounds.append(bounds)
        formula_count = len(_ZIP_FORMULA_RE.findall(raw_xml))
        dim_m = _ZIP_DIM_RE.search(raw_xml[:4096])
        if dim_m:
            dim_b = _parse_merge_ref(dim_m.group(1).decode("utf-8", "replace"))
            if dim_b:
                dim_max_row, dim_max_col = dim_b[1], dim_b[3]
    return {
        "is_chartsheet": is_chart,
        "merges": merges,
        "merge_bounds": merge_bounds,
        "formula_count": formula_count,
        "dim_max_row": dim_max_row,
        "dim_max_col": dim_max_col,
    }


def _scan_xlsx_zip_sheets(path: Path) -> dict[str, dict]:
    """Read merge ranges, dimensions, and formula counts directly from .xlsx worksheet XML."""
    info_map: dict[str, dict] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
            if "xl/workbook.xml" not in norm_to_raw:
                return info_map
            sheet_entries = _load_ooxml_sheet_entries(zf, norm_to_raw)
            for idx, (sname, tgt_norm, _sstate) in enumerate(sheet_entries, start=1):
                if not tgt_norm or tgt_norm not in norm_to_raw:
                    guess = f"xl/worksheets/sheet{idx}.xml"
                    tgt_norm = guess if guess in norm_to_raw else None
                info_map[sname] = _scan_single_zip_sheet(zf, norm_to_raw, tgt_norm)
    except (OSError, zipfile.BadZipFile, ET.ParseError, ValueError, KeyError):
        return {}
    return info_map


def _stream_openpyxl_grid(wb_f, wb_v, sname: str, bounds: tuple[int, int, int]) -> dict[tuple[int, int], object]:
    min_r, max_r, max_c = bounds
    grid: dict[tuple[int, int], object] = {}
    if max_r < min_r or max_c < 1 or sname not in wb_f.sheetnames:
        return grid
    ws_f = wb_f[sname]
    if not hasattr(ws_f, "iter_rows"):
        return grid
    ws_v = wb_v[sname] if sname in wb_v.sheetnames else None
    if ws_v is not None and hasattr(ws_v, "iter_rows"):
        for r_idx, row_vals in enumerate(
            ws_v.iter_rows(min_row=min_r, max_row=max_r, min_col=1, max_col=max_c, values_only=True),
            start=min_r,
        ):
            for c_idx, val in enumerate(row_vals, start=1):
                if val is not None:
                    grid[(r_idx, c_idx)] = val
    for r_idx, row_vals in enumerate(
        ws_f.iter_rows(min_row=min_r, max_row=max_r, min_col=1, max_col=max_c, values_only=True),
        start=min_r,
    ):
        for c_idx, fval in enumerate(row_vals, start=1):
            if (r_idx, c_idx) not in grid and fval is not None:
                grid[(r_idx, c_idx)] = fval
    return grid


def _resolve_openpyxl_dims(ws_f, zmeta: dict) -> tuple[int, int, list[str], list[tuple[int, int, int, int]]]:
    max_row = ws_f.max_row or zmeta.get("dim_max_row") or 0
    max_col = ws_f.max_column or zmeta.get("dim_max_col") or 0
    if (max_row == 0 or max_col == 0) and hasattr(ws_f, "calculate_dimension"):
        try:
            ws_f.calculate_dimension(force=True)
        except Exception:  # pylint: disable=broad-exception-caught
            pass
        max_row = ws_f.max_row or max_row or 0
        max_col = ws_f.max_column or max_col or 0
    merges = list(zmeta.get("merges") or [])
    merge_bounds = list(zmeta.get("merge_bounds") or [])
    for (_, r2, _, c2) in merge_bounds:
        max_row, max_col = max(max_row, r2), max(max_col, c2)
    return max_row, max_col, merges, merge_bounds


def _openpyxl_preview_meta(wb_pair: tuple, sname: str, dims: tuple, zmeta: dict, max_cell_len: int) -> dict:
    max_row, max_col, merges, merge_bounds = dims
    scan_c = min(max_col or MAX_DEFAULT_SLICE_COLS, MAX_DEFAULT_SLICE_COLS)
    scan_r = min(max_row, 80) if max_row > 0 else 80
    preview_grid = _stream_openpyxl_grid(wb_pair[0], wb_pair[1], sname, (1, scan_r, scan_c))
    preview, data_max_col = collect_sparse_preview_rows(preview_grid, max_cell_len)
    return {
        "name": sname,
        "max_row": max_row,
        "max_col": max_col,
        "data_max_row": max_row,
        "data_max_col": data_max_col if data_max_col > 0 else max_col,
        "merges": merges,
        "merge_bounds": merge_bounds,
        "formula_count": int(zmeta.get("formula_count") or 0),
        "preview_rows": preview,
        "cell_getter": null_cell_getter,
    }


def _openpyxl_slice_meta(wb_pair: tuple, sname: str, dims: tuple, zmeta: dict, query: InspectQuery) -> dict:
    max_row, max_col, merges, merge_bounds = dims
    req_r_start, req_r_end = parse_rows_spec(query.rows_spec, max_row)
    eff_c = (
        min(max_col, MAX_DEFAULT_SLICE_COLS)
        if (query.cols_spec is None and max_col > MAX_DEFAULT_SLICE_COLS)
        else max_col
    )
    _, req_c_end = parse_cols_spec(query.cols_spec, eff_c)
    slice_grid = (
        _stream_openpyxl_grid(wb_pair[0], wb_pair[1], sname, (1, max(req_r_end, 1), max(req_c_end, 1)))
        if max(req_r_end, 1) >= req_r_start
        else {}
    )
    merge_extra = {
        (r1, c1): slice_grid[(r1, c1)]
        for (r1, r2, c1, _c2) in (merge_bounds if query.unmerge_fill else ())
        if not (r2 < req_r_start or r1 > req_r_end) and (r1, c1) in slice_grid
    }
    return {
        "name": sname,
        "max_row": max_row,
        "max_col": max_col,
        "data_max_row": max_row,
        "data_max_col": max((c for (_r, c) in slice_grid), default=0) or max_col,
        "merges": merges,
        "merge_bounds": merge_bounds,
        "formula_count": int(zmeta.get("formula_count") or 0),
        "preview_rows": [],
        "cell_getter": partial(_merged_grid_value, slice_grid, merge_extra),
    }


def _make_openpyxl_sheet_meta(
    wb_pair: tuple, sname: str, zmeta: dict, query: InspectQuery, *, need_preview: bool
) -> dict:
    ws_f = wb_pair[0][sname]
    sstate = getattr(ws_f, "sheet_state", None) or "visible"
    if not hasattr(ws_f, "iter_rows") or zmeta.get("is_chartsheet"):
        return {
            "name": sname,
            "sheet_type": "chartsheet",
            **({"sheet_state": sstate} if sstate != "visible" else {}),
            "max_row": 0,
            "max_col": 0,
            "data_max_row": 0,
            "data_max_col": 0,
            "merges": [],
            "merge_bounds": [],
            "formula_count": 0,
            "preview_rows": [],
            "cell_getter": null_cell_getter,
        }
    dims = _resolve_openpyxl_dims(ws_f, zmeta)
    meta = (
        _openpyxl_preview_meta(wb_pair, sname, dims, zmeta, query.max_cell_len)
        if need_preview
        else _openpyxl_slice_meta(wb_pair, sname, dims, zmeta, query)
    )
    if sstate != "visible":
        meta["sheet_state"] = sstate
    return meta


def _inspect_excel(path: Path, query: InspectQuery) -> dict:
    openpyxl = require_package("openpyxl")
    features = inspect_ooxml_features(path)
    zip_sheet_info = _scan_xlsx_zip_sheets(path) if path.suffix.lower() in EXCEL_SUFFIXES else {}
    wb_f = None
    wb_v = None
    try:
        wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
        wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:  # pylint: disable=broad-exception-caught
        if wb_f is not None:
            wb_f.close()
        if wb_v is not None:
            wb_v.close()
        return _inspect_xlsx_xml_fallback(path, features, query)

    try:
        sheet_names = list(wb_f.sheetnames)
        if query.mode == "summary":
            sheets_meta = [
                _make_openpyxl_sheet_meta((wb_f, wb_v), sname, zip_sheet_info.get(sname, {}), query, need_preview=True)
                for sname in sheet_names
            ]
        else:
            target_name = resolve_sheet_name(sheet_names, query.sheet_name)
            sheets_meta = [
                _make_openpyxl_sheet_meta(
                    (wb_f, wb_v), target_name, zip_sheet_info.get(target_name, {}), query, need_preview=False
                )
            ]

        extra = {
            "has_drawings_shapes": features["has_drawings_shapes"],
            "has_slicers": features["has_slicers"],
        }
        return build_grid_summary_and_slice(
            (path.name, path.suffix.lower().lstrip("."), extra), sheet_names, sheets_meta, query
        )
    finally:
        wb_f.close()
        wb_v.close()


def _inspect_et_spreadsheet(path: Path, query: InspectQuery) -> dict:
    kind = sniff_et_format(path)
    suffix_label = path.suffix.lower().lstrip(".") or "et"
    if kind == "ooxml_zip":
        with prepare_et_workbook(path, for_edit=False) as prep:
            res = _inspect_excel(prep.path, query)
            res["file"] = path.name
            res["format"] = f"{suffix_label}-ooxml"
            res["conversion_backend"] = prep.backend
            if query.mode == "summary":
                res["et_capabilities"] = describe_et_capabilities(path, prep.backend, lossy=prep.lossy)
            if prep.warning:
                res["warnings"] = [prep.warning]
            return res
    if kind == "cfb_encrypted":
        raise UnsupportedETError(
            f"输入文件 {path.name!r} 已启用密码加密保护，沙箱无法直接解密；"
            "请先在 WPS 中取消密码并另存为未加密的 .xlsx 后重新上传。"
        )
    if kind in ("cfb", "other_zip"):
        mode, obj = inspect_cfb_or_zip_et(path, kind, for_edit=False)
        if mode == "prepared":
            with obj as prep:
                res = _inspect_excel(prep.path, query)
                res["file"] = path.name
                res["format"] = f"{suffix_label}-{'ooxml' if prep.backend == 'cfb-ooxml' else prep.backend}"
                res["conversion_backend"] = prep.backend
                if query.mode == "summary":
                    res["et_capabilities"] = describe_et_capabilities(path, prep.backend, lossy=prep.lossy)
                if prep.warning:
                    res["warnings"] = [prep.warning]
                return res
        backend, raw_sheets = obj
        return cfb_sheets_to_inspect_payload(path, backend, raw_sheets, query)
    if kind in ("html", "xml2003", "text"):
        return inspect_et_grid_fallback(path, kind, query)
    raise UnsupportedETError(
        f"无法识别 {path.name!r} 的 .et/.ett 文件格式（非 OOXML、CFB 或文本表格）；"
        "请在 WPS 中另存为 .xlsx 后重新上传。"
    )


def inspect_file(
    file_path: str | Path,
    *,
    mode: str = "summary",
    sheet: str | None = None,
    rows: str = "1:20",
    **options,
) -> dict:
    """Inspect .xlsx/.xlsm/.xltx/.et/.ett/.csv/.tsv/.xls spreadsheets safely with bounded slices."""
    unknown = set(options) - _INSPECT_OPTION_KEYS
    if unknown:
        bad = next(iter(sorted(unknown)))
        raise TypeError(f"inspect_file() got an unexpected keyword argument {bad!r}")
    query = InspectQuery(
        mode=mode,
        sheet_name=sheet,
        rows_spec=rows,
        cols_spec=options.get("cols"),
        unmerge_fill=bool(options.get("unmerge_fill", False)),
        max_cell_len=int(options.get("max_cell_len", 100)),
    )
    path, resolved_file = resolve_task_input_path(file_path, "--file")
    try:
        is_file = path.is_file()
    except OSError:
        is_file = False
    if not is_file:
        raise ValueError(
            f"Input file not found or not a regular file: {file_path}{host_desktop_path_hint(file_path)}"
        )
    suffix = path.suffix.lower()
    if suffix in UNSUPPORTED_WPS_SUFFIXES:
        raise ValueError("不支持读取 WPS 文字格式：.wps 请使用 wps skill")

    if suffix in WPS_EXCEL_SUFFIXES:
        result = _inspect_et_spreadsheet(path, query)
    elif suffix == ".xls":
        result = inspect_xls(path, query)
    else:
        with path.open("rb") as fh:
            if fh.read(8) == CFB_SIGNATURE:
                raise ValueError(
                    "输入文件为 CFB 二进制容器（非原生 OOXML）；若为旧版 .xls 请使用 .xls 扩展名，"
                    "若为加密文件请先解密，若为 WPS/ET 请使用 .et/.ett 扩展名或另存为 .xlsx"
                )
        if suffix in TABULAR_SUFFIXES:
            result = inspect_csv(path, query)
        elif suffix in EXCEL_SUFFIXES:
            result = _inspect_excel(path, query)
        else:
            raise ValueError(f"Unsupported file format: {suffix}")

    if resolved_file:
        result["resolved_file"] = resolved_file
    return result


# Compatibility alias for callers writing `from inspect_xlsx import inspect_xlsx`
inspect_xlsx = inspect_file


def _parse_range_arg(range_spec: str) -> tuple[str | None, str | None, str | None]:
    """Parse A1:Z30, 'Sheet 1'!A1:Z30, or B5 into (sheet, rows_spec, cols_spec)."""
    raw = range_spec.strip()
    sheet_part: str | None = None
    ref = raw
    if "!" in raw:
        sp, ref = raw.split("!", 1)
        sp = sp.strip()
        if sp.startswith("'") and sp.endswith("'") and len(sp) >= 2:
            sp = sp[1:-1].replace("''", "'")
        sheet_part = sp or None
    ref = ref.strip().replace("$", "")
    parts = [p.strip() for p in ref.split(":")]
    if len(parts) == 1:
        m = CELL_COORD_RE.match(parts[0])
        if m:
            return sheet_part, m.group(2), m.group(1).upper()
        if parts[0].isalpha():
            return sheet_part, None, parts[0].upper()
        if parts[0].isdigit():
            return sheet_part, parts[0], None
        raise ValueError(f"Invalid --range specification: {range_spec!r}")
    if len(parts) == 2:
        m1, m2 = CELL_COORD_RE.match(parts[0]), CELL_COORD_RE.match(parts[1])
        if m1 and m2:
            c1, r1 = m1.group(1).upper(), int(m1.group(2))
            c2, r2 = m2.group(1).upper(), int(m2.group(2))
            if r2 < r1:
                raise ValueError(f"Invalid --range row bounds: {range_spec!r}")
            return sheet_part, f"{r1}:{r2}", f"{c1}:{c2}"
        if parts[0].isalpha() and parts[1].isalpha():
            return sheet_part, None, f"{parts[0].upper()}:{parts[1].upper()}"
        if parts[0].isdigit() and parts[1].isdigit():
            return sheet_part, f"{parts[0]}:{parts[1]}", None
    raise ValueError(f"Invalid --range specification: {range_spec!r}")


def _build_inspect_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file_pos", nargs="?", help="target .xlsx/.xlsm/.xltx/.et/.ett/.csv/.tsv/.xls file path")
    parser.add_argument("--file", type=str, help="target .xlsx/.xlsm/.xltx/.et/.ett/.csv/.tsv/.xls file path")
    parser.add_argument("--mode", choices=("summary", "slice"), default=None)
    parser.add_argument("--sheet", help="target sheet name (defaults to first sheet)")
    parser.add_argument("--rows", default=None, help="1-based inclusive row range, e.g. 1:20")
    parser.add_argument("--cols", help="column letter range, e.g. A:Z")
    parser.add_argument("--range", dest="cell_range", help="Excel range alias such as A1:Z30 (implies slice mode)")
    parser.add_argument("--max-rows", type=int, default=None, help="alias for --rows 1:N")
    parser.add_argument("--unmerge-fill", action="store_true", help="forward-fill merged cell values in slice mode")
    parser.add_argument("--max-cell-len", type=int, default=100, help="truncate single cell preview beyond N chars")
    parser.add_argument("--max-output-chars", type=int, default=20000, help="stdout JSON char limit (0 = unlimited)")
    parser.add_argument("--check", action="store_true", help="run read-only runtime self-check")
    return parser


def _run_inspect_self_check() -> int:
    buf = io.StringIO()
    with redirect_stdout(buf):
        ok = check_runtime(require_openpyxl=True)
    diag_lines = [line for line in buf.getvalue().splitlines() if line.strip()]
    if not ok:
        print("check_kind=environment artifact_validation=not_run", file=sys.stderr)
        err_data = {"error_code": "DEPENDENCY_ERROR", "diagnostics": diag_lines}
        return _emit(
            {"status": "error", "data": err_data, "message": "DEPENDENCY_ERROR: runtime environment check failed"},
            1,
        )
    ok_data = {
        "read_check": "read-check-ok",
        "check_kind": "environment",
        "artifact_validation": "not_run",
        "diagnostics": diag_lines,
    }
    return _emit({"status": "ok", "data": ok_data, "message": "read-check-ok"}, 0)


def _resolve_cli_query(args: argparse.Namespace) -> InspectQuery:
    sheet, rows_spec, cols_spec = args.sheet, args.rows, args.cols
    if args.cell_range:
        r_sheet, r_rows, r_cols = _parse_range_arg(args.cell_range)
        sheet = sheet if sheet is not None else r_sheet
        rows_spec = rows_spec if rows_spec is not None else r_rows
        cols_spec = cols_spec if cols_spec is not None else r_cols
    if rows_spec is None and args.max_rows is not None:
        if args.max_rows < 1:
            raise ValueError("--max-rows must be >= 1")
        rows_spec = f"1:{args.max_rows}"
    has_slice_flag = any((args.cell_range, args.rows is not None, args.cols is not None, args.max_rows is not None))
    return InspectQuery(
        mode=args.mode or ("slice" if has_slice_flag else "summary"),
        sheet_name=sheet,
        rows_spec=rows_spec or "1:20",
        cols_spec=cols_spec,
        unmerge_fill=args.unmerge_fill,
        max_cell_len=args.max_cell_len,
    )


def _enforce_output_limit(payload: dict, max_output_chars: int, mode: str) -> None:
    if not max_output_chars or max_output_chars <= 0:
        return
    encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    data = payload["data"]
    if len(encoded) > max_output_chars and mode == "summary":
        for merge_cap, prev_cap, col_cap, str_cap in ((10, 4, 20, 40), (3, 2, 12, 24), (0, 1, 8, 20)):
            for sheet_entry in data.get("sheets", []):
                if isinstance(sheet_entry.get("merged_cells"), list):
                    sheet_entry["merged_cells"] = sheet_entry["merged_cells"][:merge_cap]
                if isinstance(sheet_entry.get("preview_rows"), list):
                    sheet_entry["preview_rows"] = [
                        {
                            "row": pr.get("row"),
                            "values": [
                                (v[:str_cap] + "...") if isinstance(v, str) and len(v) > str_cap else v
                                for v in pr.get("values", [])[:col_cap]
                            ],
                        }
                        for pr in sheet_entry["preview_rows"][:prev_cap]
                    ]
            data["summary_compacted"] = True
            encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
            if len(encoded) <= max_output_chars:
                break
    if len(encoded) > max_output_chars:
        dim_hint = (
            f" (sheet={data.get('sheet')!r} size={data.get('sheet_max_row')}x{data.get('sheet_max_col')})"
            if mode == "slice"
            else ""
        )
        raise ValueError(
            f"Output ({len(encoded)} chars) exceeds --max-output-chars={max_output_chars}{dim_hint}; "
            "narrow --rows 1:15 --cols A:N, use --mode summary, or process full tables via run_py.py"
        )


def main(argv=None) -> int:
    """CLI entry point for spreadsheet summary/slice inspection and runtime check."""
    args = _build_inspect_parser().parse_args(argv)
    if args.check:
        return _run_inspect_self_check()

    target_file = args.file if args.file is not None else args.file_pos
    if not target_file:
        return _emit({"status": "error", "data": None, "message": "--file is required unless --check is passed"}, 2)

    try:
        query = _resolve_cli_query(args)
        data = inspect_file(
            target_file,
            mode=query.mode,
            sheet=query.sheet_name,
            rows=query.rows_spec,
            cols=query.cols_spec,
            unmerge_fill=query.unmerge_fill,
            max_cell_len=query.max_cell_len,
        )
        payload = {"status": "ok", "data": data, "message": "inspect ok"}
        _enforce_output_limit(payload, args.max_output_chars, query.mode)
        return _emit(payload, 0)
    except DependencyError as exc:
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": {"error_code": "DEPENDENCY_ERROR"}, "message": str(exc)}, 1)
    except Exception as exc:  # pylint: disable=broad-exception-caught
        print(f"inspect_xlsx error: {exc}", file=sys.stderr)
        return _emit({"status": "error", "data": None, "message": str(exc)}, 1)


if __name__ == "__main__":
    raise SystemExit(main())
