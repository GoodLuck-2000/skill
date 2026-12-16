"""Bridge between the vendored pure-stdlib et_engine and _et_compat.py grid/workbook structures."""

from __future__ import annotations

import datetime
from decimal import Decimal
import math
import re

from _et_biff_styles import decode_biff8_style_table, extract_sheet_default_dims, extract_sheet_dimensions
from _inspect_fallbacks import CELL_COORD_RE, col_to_index

_ISO_DATE_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
_ISO_DATETIME_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?")


class ETEngineEncryptedError(ValueError):
    """Raised when et_engine detects an encrypted compound or OOXML workbook."""


def _parse_iso_date_value(iso_text: str) -> object | None:
    text = iso_text.strip()
    m = _ISO_DATE_RE.match(text)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m2 = _ISO_DATETIME_RE.match(text)
    if m2:
        try:
            micro = int((m2.group(7) or "0")[:6].ljust(6, "0")) if m2.group(7) else 0
            return datetime.datetime(
                int(m2.group(1)),
                int(m2.group(2)),
                int(m2.group(3)),
                int(m2.group(4)),
                int(m2.group(5)),
                int(m2.group(6)),
                micro,
            )
        except ValueError:
            return None
    return None


def _coerce_cell_value(cell: dict) -> object | None:
    ctype = cell.get("type")
    if ctype == "blank":
        return None
    iso_date = cell.get("iso_date")
    if isinstance(iso_date, str) and iso_date.strip():
        parsed_dt = _parse_iso_date_value(iso_date)
        if parsed_dt is not None:
            return parsed_dt
    val = cell.get("value")
    if val is None:
        return None
    if isinstance(val, Decimal):
        if not val.is_finite():
            return None
        try:
            if val == val.to_integral_value() and abs(val) <= Decimal(10**15):
                return int(val)
        except Exception:  # pylint: disable=broad-exception-caught
            pass
        fval = float(val)
        return None if (math.isnan(fval) or math.isinf(fval)) else fval
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return None
    return val


def _parse_merge_item(item: object) -> tuple[int, int, int, int] | None:
    if isinstance(item, dict):
        bounds = item.get("bounds_zero_based")
        if isinstance(bounds, (list, tuple)) and len(bounds) == 4 and all(isinstance(x, int) for x in bounds):
            r1, r2, c1, c2 = bounds
            if 0 <= r1 <= r2 and 0 <= c1 <= c2:
                return (r1 + 1, r2 + 1, c1 + 1, c2 + 1)
        ref = item.get("range")
    elif isinstance(item, str):
        ref = item
    else:
        return None
    if not isinstance(ref, str) or ":" not in ref:
        return None
    left, right = ref.split(":", 1)
    m1 = CELL_COORD_RE.match(left.strip())
    m2 = CELL_COORD_RE.match(right.strip())
    if not m1 or not m2:
        return None
    r1, c1 = int(m1.group(2)), col_to_index(m1.group(1))
    r2, c2 = int(m2.group(2)), col_to_index(m2.group(1))
    if 1 <= r1 <= r2 and 1 <= c1 <= c2:
        return (r1, r2, c1, c2)
    return None


def _convert_sheet(sheet_obj: dict, idx: int, biff_style_table: dict[int, dict], result: dict) -> dict:
    grid: dict[tuple[int, int], object] = {}
    num_formats: dict[tuple[int, int], str] = {}
    cell_xfs: dict[tuple[int, int], int] = {}
    raw_cells = sheet_obj.get("cells")
    if isinstance(raw_cells, dict):
        for coord, cell in raw_cells.items():
            if not isinstance(coord, str) or not isinstance(cell, dict):
                continue
            m = CELL_COORD_RE.match(coord.strip())
            if not m:
                continue
            r_idx = int(m.group(2))
            c_idx = col_to_index(m.group(1))
            xf_idx = cell.get("xf_index")
            if isinstance(xf_idx, int) and xf_idx >= 0:
                cell_xfs[(r_idx, c_idx)] = xf_idx
            val = _coerce_cell_value(cell)
            if val is not None:
                grid[(r_idx, c_idx)] = val
            fmt = cell.get("custom_format_raw") or cell.get("number_format")
            if isinstance(fmt, str) and fmt.strip():
                num_formats[(r_idx, c_idx)] = fmt
    merges: list[tuple[int, int, int, int]] = []
    for item in sheet_obj.get("merges") or ():
        parsed = _parse_merge_item(item)
        if parsed is not None:
            merges.append(parsed)
    hidden_raw = sheet_obj.get("hidden_state", 0)
    if hidden_raw == 1:
        sheet_state = "hidden"
    elif hidden_raw == 2:
        sheet_state = "veryHidden"
    else:
        sheet_state = "visible"
    sname = str(sheet_obj.get("name") or f"Sheet{idx + 1}")
    row_dims, col_dims, row_xfs, col_xfs = extract_sheet_dimensions(sheet_obj)
    def_row_h, def_col_w = extract_sheet_default_dims(result, sname)
    return {
        "name": sname,
        "grid": grid,
        "num_formats": num_formats,
        "merges": merges,
        "sheet_state": sheet_state,
        "biff_style_table": biff_style_table,
        "cell_xfs": cell_xfs,
        "row_dims": row_dims,
        "col_dims": col_dims,
        "row_xfs": row_xfs,
        "col_xfs": col_xfs,
        "default_row_height": def_row_h,
        "default_col_width": def_col_w,
    }


def _extract_diagnostics(result: dict) -> dict:
    issues = result.get("issues") or []
    codes: list[str] = []
    for item in issues:
        if isinstance(item, dict):
            code = item.get("code")
            if isinstance(code, str) and code and code not in codes:
                codes.append(code)
                if len(codes) >= 10:
                    break
    return {
        "engine_status": result.get("status"),
        "engine_format": result.get("format"),
        "omissions_affect_cell_values": bool(result.get("omissions_affect_cell_values")),
        "missing_formula_cache": bool(result.get("missing_formula_cache")),
        "cell_value_coverage": result.get("cell_value_coverage"),
        "issue_codes": codes,
    }


def read_via_et_engine(raw: bytes, *, source: str | None = None) -> tuple[list[dict], dict] | None:
    """Parse .et/.ett/.xls bytes via the embedded pure-stdlib et_engine.

    Returns ``(sheets, diagnostics)`` on success, or ``None`` if the input is unsupported
    or requires fallback (e.g. CFB-embedded OOXML zip or older Expat < 2.6 on OOXML).
    Raises ``ETEngineEncryptedError`` if the container is encrypted.
    """
    try:
        from et_engine import parse_et_bytes  # pylint: disable=import-outside-toplevel
    except ImportError:
        return None

    try:
        result = parse_et_bytes(raw, source=source)
    except Exception as exc:  # pylint: disable=broad-exception-caught
        status = getattr(exc, "status", "")
        msg = str(exc)
        if status == "encrypted_unsupported" or "encrypted" in msg.lower():
            raise ETEngineEncryptedError(
                f"输入文件 {source or ''} 已启用密码加密保护，沙箱无法直接解密；"
                "请先在 WPS/Excel 中取消密码并另存为未加密的 .xlsx 后重新上传。"
            ) from exc
        return None

    if not isinstance(result, dict):
        return None
    status = result.get("status")
    if status == "encrypted_unsupported":
        raise ETEngineEncryptedError(
            f"输入文件 {source or ''} 已启用密码加密保护，沙箱无法直接解密；"
            "请先在 WPS/Excel 中取消密码并另存为未加密的 .xlsx 后重新上传。"
        )
    if status not in ("ok", "partial"):
        return None

    raw_sheets = result.get("sheets") or []
    if not raw_sheets:
        return None

    # Prefer actual worksheet substreams when mixed with non-applicable chart/macro substreams.
    applicable = [s for s in raw_sheets if isinstance(s, dict) and s.get("read_status") != "not_applicable"]
    chosen = applicable or [s for s in raw_sheets if isinstance(s, dict)]
    if not chosen:
        return None

    biff_style_table = decode_biff8_style_table(result)
    sheets = [_convert_sheet(s, idx, biff_style_table, result) for idx, s in enumerate(chosen)]
    return sheets, _extract_diagnostics(result)
