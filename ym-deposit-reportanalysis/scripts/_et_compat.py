"""Compatibility layer for reading, inspecting, and converting WPS .et/.ett and legacy .xls workbooks."""

from __future__ import annotations

from dataclasses import dataclass
import datetime
import hashlib
import importlib
import io
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
import zipfile

from _biff_compat import BiffEncryptedError, extract_cfb_streams, read_cfb_biff_auto, scan_cfb_stream_names
from _et_biff_styles import apply_biff8_styles_to_worksheet
from _et_engine_bridge import ETEngineEncryptedError, read_via_et_engine
from _bootstrap import require_package
from _inspect_fallbacks import (
    CFB_SIGNATURE,
    InspectQuery,
    build_grid_summary_and_slice,
    build_html_grid_sheets,
    build_sparse_grid_sheet_meta,
    build_xml2003_grid_sheets,
    classify_text_table_bytes,
    decode_text_bytes,
    extract_csv_sheet,
    inspect_text_disguised_spreadsheet,
    parse_xml_bytes,
)
from office.soffice import find_soffice_binary, run_soffice

WPS_EXCEL_SUFFIXES = frozenset({".et", ".ett"})
LEGACY_EXCEL_SUFFIXES = frozenset({".xls"})
COMPAT_EXCEL_SUFFIXES = WPS_EXCEL_SUFFIXES | LEGACY_EXCEL_SUFFIXES
WPS_TEXT_SUFFIXES = frozenset({".wps"})
ZIP_SIGNATURES = (b"PK\x03\x04", b"PK\x05\x06")

_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_WB_MAIN_TYPES = {
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "xlsm": "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "xltx": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "xltm": "application/vnd.ms-excel.template.macroEnabled.main+xml",
}
_STD_PART_CONTENT_TYPES = (
    ("/xl/worksheets/", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"),
    ("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
    ("/xl/sharedstrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"),
    ("/xl/theme/", "application/vnd.openxmlformats-officedocument.theme+xml"),
    ("/xl/calcchain.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"),
)
_VALID_ALL_WB_TYPES = frozenset(_WB_MAIN_TYPES.values())
_VALID_WORKBOOK_ONLY_TYPES = frozenset({_WB_MAIN_TYPES["xlsx"], _WB_MAIN_TYPES["xlsm"]})
_ENCRYPTED_STREAMS = frozenset({"EncryptedPackage", "EncryptionInfo", "EncryptedSummary"})
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_XML_DECL_ENCODING_RE = re.compile(rb"^\s*<\?xml[^>]*encoding=['\"]([^'\"]+)['\"][^>]*\?>", re.IGNORECASE)
_INVALID_TITLE_RE = re.compile(r"[\\/?*\[\]:]")
_CORE_OOXML_CASE = {
    "[content_types].xml": "[Content_Types].xml",
    "_rels/.rels": "_rels/.rels",
    "xl/workbook.xml": "xl/workbook.xml",
    "xl/_rels/workbook.xml.rels": "xl/_rels/workbook.xml.rels",
}
_DEFAULT_ROOT_RELS = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    b'<Relationship Id="rId1" '
    b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    b'Target="xl/workbook.xml"/>'
    b"</Relationships>"
)
_ROOT_KEEP_PREFIXES = ("_rels/", "[content_types].xml", "docprops/", "customxml/", "xl/")
_SNIFF_HEAD_BYTES = 8192


class UnsupportedETError(ValueError):
    """Raised when an .et/.ett/.xls file cannot be decoded in the current environment."""


@dataclass
class PreparedETWorkbook:
    """Managed temporary OOXML workbook materialized from an .et/.ett/.xls source."""

    path: Path
    source_path: Path
    tmp_dir: Path
    kind: str
    backend: str
    lossy: bool
    warning: str | None = None
    owns_tmp_dir: bool = True

    def cleanup(self) -> None:
        """Remove temporary working directory owned by this prepared copy."""
        if self.owns_tmp_dir and self.tmp_dir and self.tmp_dir.exists():
            shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def __enter__(self) -> PreparedETWorkbook:
        return self

    def __exit__(self, _exc_type, _exc, _tb) -> None:
        self.cleanup()


def describe_et_capabilities(path: Path, backend: str, *, lossy: bool) -> dict:
    """Return structured capability flags for .et/.ett/.xls files (all readable inputs can be filled into .xlsx)."""
    if not lossy:
        template_mode = "lossless"
        reason = f"lossless_{backend}"
    else:
        template_mode = "rebuilt_xlsx"
        reason = f"rebuilt_xlsx_from_{backend}_preserving_layout_merges_and_formats"
    return {
        "readable": True,
        "editable_template": True,
        "template_mode": template_mode,
        "lossy_read": lossy,
        "backend": backend,
        "source_suffix": path.suffix.lower(),
        "reason": reason,
    }


def _make_staging_dir(prefix: str) -> Path:
    try:
        return Path(tempfile.mkdtemp(prefix=prefix))
    except OSError:
        return Path(tempfile.mkdtemp(prefix=f".{prefix}", dir="."))


def _cache_allowed() -> bool:
    if os.environ.get("_YM_DISABLE_ET_CACHE") == "1":
        return False
    # Bypass persistent disk cache if unit tests have monkeypatched converters or injected fake decoder modules.
    if convert_et_via_soffice is not _ORIG_CONVERT_ET_VIA_SOFFICE:
        return False
    for mod_name in ("xlrd", "python_calamine"):
        mod = sys.modules.get(mod_name)
        if mod is not None and not getattr(mod, "__file__", None):
            return False
    return True


def _get_cache_entry_dir(src: Path, *, for_edit: bool) -> Path | None:
    if not _cache_allowed():
        return None
    try:
        st = src.stat()
        key_raw = f"{src.resolve()}|{st.st_mtime_ns}|{st.st_size}|{int(for_edit)}|v5"
        digest = hashlib.sha256(key_raw.encode("utf-8")).hexdigest()[:24]
        uid = os.getuid() if hasattr(os, "getuid") else 0
        root = Path(tempfile.gettempdir()) / f"ym_et_cache_{uid}"
        root.mkdir(parents=True, exist_ok=True)
        return root / digest
    except OSError:
        return None


def _try_load_cached_et(src: Path, *, for_edit: bool) -> PreparedETWorkbook | None:
    entry_dir = _get_cache_entry_dir(src, for_edit=for_edit)
    if entry_dir is None:
        return None
    meta_path = entry_dir / "meta.json"
    if not meta_path.is_file():
        return None
    try:
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        cached_file = entry_dir / str(meta["filename"])
        if not cached_file.is_file() or cached_file.stat().st_size == 0:
            return None
        return PreparedETWorkbook(
            path=cached_file,
            source_path=src,
            tmp_dir=entry_dir,
            kind=str(meta["kind"]),
            backend=str(meta["backend"]),
            lossy=bool(meta["lossy"]),
            warning=meta.get("warning"),
            owns_tmp_dir=False,
        )
    except (OSError, ValueError, KeyError, TypeError):
        return None


def _store_cached_et(prep: PreparedETWorkbook, *, for_edit: bool) -> PreparedETWorkbook:
    entry_dir = _get_cache_entry_dir(prep.source_path, for_edit=for_edit)
    if entry_dir is None or not prep.path.is_file():
        return prep
    try:
        entry_dir.mkdir(parents=True, exist_ok=True)
        dst_name = f"cached{prep.path.suffix.lower() or '.xlsx'}"
        dst_file = entry_dir / dst_name
        tmp_copy = entry_dir / f".tmp_{os.getpid()}_{dst_name}"
        shutil.copyfile(prep.path, tmp_copy)
        os.replace(tmp_copy, dst_file)
        meta = {
            "filename": dst_name,
            "kind": prep.kind,
            "backend": prep.backend,
            "lossy": prep.lossy,
            "warning": prep.warning,
        }
        tmp_meta = entry_dir / f".tmp_{os.getpid()}_meta.json"
        tmp_meta.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp_meta, entry_dir / "meta.json")
        prep.cleanup()
        return PreparedETWorkbook(
            path=dst_file,
            source_path=prep.source_path,
            tmp_dir=entry_dir,
            kind=prep.kind,
            backend=prep.backend,
            lossy=prep.lossy,
            warning=prep.warning,
            owns_tmp_dir=False,
        )
    except OSError:
        return prep


def _sniff_zip_format(path: Path) -> str:
    try:
        with zipfile.ZipFile(path, "r") as zf:
            norm_names = {n.replace("\\", "/").lstrip("./").lower() for n in zf.namelist()}
        if "[content_types].xml" in norm_names and ("xl/workbook.xml" in norm_names or "workbook.xml" in norm_names):
            return "ooxml_zip"
        return "other_zip"
    except (OSError, zipfile.BadZipFile):
        return "unknown"


def sniff_et_format(path: Path) -> str:
    """Classify an .et/.ett/.xls file by magic bytes and internal structure without unnecessary full reads."""
    with path.open("rb") as fh:
        head = fh.read(_SNIFF_HEAD_BYTES)
    if head.startswith(CFB_SIGNATURE):
        raw = path.read_bytes()
        return "cfb_encrypted" if (scan_cfb_stream_names(raw) & _ENCRYPTED_STREAMS) else "cfb"
    if head.startswith(ZIP_SIGNATURES) and zipfile.is_zipfile(path):
        return _sniff_zip_format(path)
    text_kind = classify_text_table_bytes(head)
    if text_kind is not None:
        return text_kind[0]
    raw = path.read_bytes()
    text_kind_full = classify_text_table_bytes(raw)
    return text_kind_full[0] if text_kind_full is not None else "unknown"


def _std_ct_for_part(low_part: str) -> str | None:
    for prefix, std_ct in _STD_PART_CONTENT_TYPES:
        if prefix.endswith("/") and low_part.startswith(prefix):
            return std_ct
        if low_part == prefix:
            return std_ct
    return None


def _is_proprietary_ct(ct_val: str) -> bool:
    low = ct_val.lower()
    return "kingsoft" in low or "wps-office" in low or ".et." in low


def _normalize_ct_override_elem(elem, target_ct: str, *, promote_root: bool) -> tuple[bool, bool]:
    orig_part = elem.get("PartName") or ""
    part_name = orig_part.strip().replace("\\", "/")
    if part_name and not part_name.startswith("/"):
        part_name = "/" + part_name
    changed = part_name != orig_part
    if changed and part_name:
        elem.set("PartName", part_name)
    low = part_name.lower()
    if promote_root and low and not low.startswith(("/xl/", "/docprops/", "/customxml/", "/_rels/")):
        part_name = f"/xl{part_name}"
        elem.set("PartName", part_name)
        low = part_name.lower()
        changed = True
    if low == "/xl/workbook.xml":
        if elem.get("ContentType") != target_ct:
            elem.set("ContentType", target_ct)
            changed = True
        return True, changed
    cur_ct = elem.get("ContentType") or ""
    if _is_proprietary_ct(cur_ct):
        std_ct = _std_ct_for_part(low)
        if std_ct and cur_ct != std_ct:
            elem.set("ContentType", std_ct)
            changed = True
    return False, changed


def _patch_content_types_xml(ct_bytes: bytes, target_ext: str, *, promote_root: bool = False) -> bytes | None:
    target_ct = _WB_MAIN_TYPES[target_ext]
    root = parse_xml_bytes(ct_bytes)
    ET.register_namespace("", _CONTENT_TYPES_NS)
    found = False
    changed = ct_bytes.lstrip().startswith(b"\xef\xbb\xbf")
    for elem in root:
        if elem.tag.rsplit("}", 1)[-1] == "Override":
            is_wb, item_changed = _normalize_ct_override_elem(elem, target_ct, promote_root=promote_root)
            found = found or is_wb
            changed = changed or item_changed
    if not found:
        override = ET.Element(f"{{{_CONTENT_TYPES_NS}}}Override")
        override.set("PartName", "/xl/workbook.xml")
        override.set("ContentType", target_ct)
        root.append(override)
        changed = True
    if not changed:
        return None
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _patch_workbook_rels_xml(rels_bytes: bytes, *, promote_root: bool) -> bytes | None:
    try:
        root = parse_xml_bytes(rels_bytes)
    except (ET.ParseError, ValueError):
        return None
    ET.register_namespace("", _RELS_NS)
    changed = rels_bytes.lstrip().startswith(b"\xef\xbb\xbf")
    for elem in root:
        if elem.tag.rsplit("}", 1)[-1] != "Relationship":
            continue
        if (elem.get("TargetMode") or "Internal").lower() == "external":
            continue
        orig_tgt = elem.get("Target") or ""
        tgt = orig_tgt.strip().replace("\\", "/")
        if tgt.startswith("/xl/"):
            tgt = tgt[4:]
        elif promote_root and tgt.startswith("/"):
            tgt = tgt.lstrip("/")
        if tgt != orig_tgt:
            elem.set("Target", tgt)
            changed = True
    if not changed:
        return None
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _sanitize_xml_member_bytes(raw_xml: bytes) -> bytes:
    """Normalize UTF-8 BOM, non-UTF-8 (GBK/GB18030) encoding declarations, and illegal control chars."""
    needs_clean = raw_xml.startswith(b"\xef\xbb\xbf")
    if not needs_clean:
        enc_m = _XML_DECL_ENCODING_RE.match(raw_xml[:256])
        if enc_m and enc_m.group(1).lower() not in (b"utf-8", b"utf8", b"ascii"):
            needs_clean = True
    if not needs_clean and _ILLEGAL_XML_RE.search(raw_xml.decode("latin-1")):
        needs_clean = True
    if not needs_clean:
        return raw_xml
    try:
        text, _enc = decode_text_bytes(raw_xml)
    except ValueError:
        return raw_xml
    cleaned = text.lstrip("\ufeff")
    cleaned = re.sub(r"^\s*<\?xml[^>]*\?>", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', cleaned, count=1, flags=re.I)
    cleaned = _ILLEGAL_XML_RE.sub("", cleaned)
    return cleaned.encode("utf-8")


def _needs_ooxml_zip_rewrite(zf: zipfile.ZipFile, norm_to_raw: dict[str, str], target_ext: str, *, force_wb: bool) -> bool:
    if "_rels/.rels" not in norm_to_raw or "xl/workbook.xml" not in norm_to_raw:
        return True
    for norm_key, expected_name in _CORE_OOXML_CASE.items():
        if norm_key in norm_to_raw and norm_to_raw[norm_key] != expected_name:
            return True
    if any("\\" in raw or raw.startswith("./") for raw in norm_to_raw.values()):
        return True
    ct_xml = zf.read(norm_to_raw["[content_types].xml"])
    if ct_xml.startswith(b"\xef\xbb\xbf"):
        return True
    try:
        root = parse_xml_bytes(ct_xml)
    except (ET.ParseError, ValueError) as exc:
        raise ValueError(f"Invalid OOXML [Content_Types].xml in .et/.ett archive: {exc}") from exc
    allowed = _VALID_WORKBOOK_ONLY_TYPES if force_wb else _VALID_ALL_WB_TYPES
    target_ct = _WB_MAIN_TYPES[target_ext]
    wb_ok = False
    for elem in root:
        if elem.tag.rsplit("}", 1)[-1] != "Override":
            continue
        pname = (elem.get("PartName") or "").strip()
        cur_ct = elem.get("ContentType") or ""
        if "\\" in pname or (pname and not pname.startswith("/")):
            return True
        if pname.lower() == "/xl/workbook.xml":
            if cur_ct not in allowed or (force_wb and cur_ct != target_ct):
                return True
            wb_ok = True
        elif _is_proprietary_ct(cur_ct):
            return True
    if not wb_ok:
        return True
    for check_key in ("xl/workbook.xml", "xl/styles.xml", "xl/_rels/workbook.xml.rels"):
        if check_key in norm_to_raw:
            head = zf.read(norm_to_raw[check_key])[:256]
            if head.startswith(b"\xef\xbb\xbf") or b"\\" in head:
                return True
            enc_m = _XML_DECL_ENCODING_RE.match(head)
            if enc_m and enc_m.group(1).lower() not in (b"utf-8", b"utf8", b"ascii"):
                return True
    return False


def _map_ooxml_out_name(raw_name: str, *, promote_root: bool) -> str:
    clean_name = raw_name.replace("\\", "/").lstrip("./")
    norm_name = clean_name.lower()
    if promote_root and clean_name and not norm_name.startswith(_ROOT_KEEP_PREFIXES):
        clean_name = f"xl/{clean_name}"
        norm_name = clean_name.lower()
    elif promote_root and norm_name == "_rels/workbook.xml.rels":
        clean_name = "xl/_rels/workbook.xml.rels"
        norm_name = clean_name.lower()
    return _CORE_OOXML_CASE.get(norm_name, clean_name)


def _write_normalized_ooxml_zip(src: Path, dst: Path, target_ext: str) -> None:
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w") as zout:
        norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zin.namelist()}
        promote_root = "xl/workbook.xml" not in norm_to_raw and "workbook.xml" in norm_to_raw
        ct_raw_name = norm_to_raw["[content_types].xml"]
        patched_ct = _patch_content_types_xml(zin.read(ct_raw_name), target_ext, promote_root=promote_root)
        written_rels = False
        for info in zin.infolist():
            out_name = _map_ooxml_out_name(info.filename, promote_root=promote_root)
            out_low = out_name.lower()
            if out_low == "_rels/.rels":
                written_rels = True
            new_info = zipfile.ZipInfo(out_name, info.date_time)
            new_info.compress_type = zipfile.ZIP_DEFLATED if info.compress_type == zipfile.ZIP_DEFLATED else info.compress_type
            if info.filename == ct_raw_name and patched_ct is not None:
                payload = patched_ct
            elif promote_root and out_low == "_rels/.rels":
                payload = _DEFAULT_ROOT_RELS
            else:
                raw_payload = zin.read(info.filename)
                if out_low == "xl/_rels/workbook.xml.rels":
                    patched_wb_rels = _patch_workbook_rels_xml(raw_payload, promote_root=promote_root)
                    payload = patched_wb_rels if patched_wb_rels is not None else _sanitize_xml_member_bytes(raw_payload)
                elif out_low.endswith((".xml", ".rels")):
                    payload = _sanitize_xml_member_bytes(raw_payload)
                else:
                    payload = raw_payload
            zout.writestr(new_info, payload)
        if not written_rels:
            zout.writestr("_rels/.rels", _DEFAULT_ROOT_RELS)


def _extract_ooxml_sheets_stdlib(xlsx_path: Path) -> list[dict]:
    """Stdlib OOXML fallback reader for rebuilding a clean temporary .xlsx when openpyxl fails on WPS quirks."""
    import posixpath

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
        shared_strings: list[str] = []
        if "xl/sharedstrings.xml" in norm_to_raw:
            sst_root = parse_xml_bytes(zf.read(norm_to_raw["xl/sharedstrings.xml"]))
            for si in sst_root:
                if si.tag.rsplit("}", 1)[-1] == "si":
                    shared_strings.append("".join(el.text or "" for el in si.iter() if el.tag.rsplit("}", 1)[-1] == "t"))

        rels_map: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in norm_to_raw:
            r_root = parse_xml_bytes(zf.read(norm_to_raw["xl/_rels/workbook.xml.rels"]))
            for rel in r_root:
                if rel.tag.rsplit("}", 1)[-1] == "Relationship":
                    rid = rel.get("Id")
                    tgt = (rel.get("Target") or "").replace("\\", "/")
                    if rid and tgt:
                        full = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join("xl", tgt))
                        rels_map[rid] = full.lower()

        wb_root = parse_xml_bytes(zf.read(norm_to_raw["xl/workbook.xml"]))
        sheets: list[dict] = []
        idx = 0
        for el in wb_root.iter():
            if el.tag.rsplit("}", 1)[-1] != "sheet":
                continue
            idx += 1
            sname = el.get("name") or f"Sheet{idx}"
            sstate = el.get("state") or "visible"
            rid = next((v for k, v in el.attrib.items() if k.endswith("}id") or k == "id"), None)
            tgt = rels_map.get(rid or "")
            if not tgt or tgt not in norm_to_raw:
                guess = f"xl/worksheets/sheet{idx}.xml"
                tgt = guess if guess in norm_to_raw else None
            if not tgt or "chartsheet" in tgt:
                continue
            ws_root = parse_xml_bytes(zf.read(norm_to_raw[tgt]))
            grid: dict[tuple[int, int], object] = {}
            merges: list[tuple[int, int, int, int]] = []
            cur_row = 0
            for child in ws_root.iter():
                tag = child.tag.rsplit("}", 1)[-1]
                if tag == "row":
                    r_attr = child.get("r")
                    cur_row = int(r_attr) if (r_attr and r_attr.isdigit()) else (cur_row + 1)
                    cur_col = 0
                    for c_el in child:
                        if c_el.tag.rsplit("}", 1)[-1] != "c":
                            continue
                        ref = c_el.get("r") or ""
                        m = re.fullmatch(r"([A-Za-z]+)(\d+)", ref)
                        if m:
                            c_idx = 0
                            for ch in m.group(1).upper():
                                c_idx = c_idx * 26 + (ord(ch) - ord("A") + 1)
                            r_idx = int(m.group(2))
                            cur_col = c_idx
                        else:
                            cur_col += 1
                            r_idx, c_idx = cur_row, cur_col
                        ctype = c_el.get("t") or ""
                        v_el = next((x for x in c_el if x.tag.rsplit("}", 1)[-1] == "v"), None)
                        is_el = next((x for x in c_el if x.tag.rsplit("}", 1)[-1] == "is"), None)
                        val: object = None
                        if ctype == "s" and v_el is not None and v_el.text and v_el.text.isdigit():
                            si_i = int(v_el.text)
                            val = shared_strings[si_i] if si_i < len(shared_strings) else ""
                        elif ctype == "inlineStr" and is_el is not None:
                            val = "".join(x.text or "" for x in is_el.iter() if x.tag.rsplit("}", 1)[-1] == "t")
                        elif ctype == "b" and v_el is not None:
                            val = v_el.text == "1"
                        elif v_el is not None and v_el.text is not None:
                            raw_t = v_el.text
                            if ctype in ("str", "e"):
                                val = raw_t
                            else:
                                try:
                                    fval = float(raw_t)
                                    val = int(fval) if fval.is_integer() and "." not in raw_t and "e" not in raw_t.lower() else fval
                                except ValueError:
                                    val = raw_t
                        if val is not None:
                            grid[(r_idx, c_idx)] = val
                elif tag == "mergeCell":
                    mref = child.get("ref") or ""
                    mm = re.fullmatch(r"([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)", mref)
                    if mm:
                        c1 = sum((ord(ch) - 64) * (26**i) for i, ch in enumerate(reversed(mm.group(1).upper())))
                        c2 = sum((ord(ch) - 64) * (26**i) for i, ch in enumerate(reversed(mm.group(3).upper())))
                        merges.append((int(mm.group(2)), int(mm.group(4)), c1, c2))
            sheets.append({"name": sname, "sheet_state": sstate, "grid": grid, "merges": merges})
        return sheets




def rebuild_ooxml_et_via_xml_fallback(src: Path, ooxml_xlsx: Path) -> PreparedETWorkbook | None:
    """Rebuild a clean openpyxl-readable .xlsx from a quirky OOXML .et/.ett using et_engine or stdlib XML."""
    try:
        eng_res = read_via_et_engine(ooxml_xlsx.read_bytes(), source=src.name)
    except ETEngineEncryptedError as exc:
        raise UnsupportedETError(str(exc)) from exc
    if eng_res is not None:
        sheets, diag = eng_res
        if sheets:
            sheets[0]["_et_diagnostics"] = diag
            return _materialize_grid_sheets_to_xlsx(src, sheets, "ooxml_zip", "et-engine-ooxml")
    rebuilt_sheets = _extract_ooxml_sheets_stdlib(ooxml_xlsx)
    if not rebuilt_sheets:
        return None
    return _materialize_grid_sheets_to_xlsx(src, rebuilt_sheets, "ooxml_zip", "ooxml-xml-rebuild")

def _probe_openpyxl_readable(path: Path) -> bool:
    try:
        openpyxl = require_package("openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            _ = list(wb.sheetnames)
        finally:
            wb.close()
        return True
    except Exception:  # pylint: disable=broad-exception-caught
        return False


def _prepare_ooxml_et_copy(src: Path, *, force_workbook: bool = True, for_edit: bool = False) -> PreparedETWorkbook:
    tmp_dir = _make_staging_dir("et_ooxml_")
    try:
        with zipfile.ZipFile(src, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                raise UnsupportedETError(f"Corrupt ZIP member {bad!r} in {src.name}")
            norm_to_raw = {n.replace("\\", "/").lstrip("./").lower(): n for n in zf.namelist()}
            if "[content_types].xml" not in norm_to_raw or (
                "xl/workbook.xml" not in norm_to_raw and "workbook.xml" not in norm_to_raw
            ):
                raise UnsupportedETError(f"压缩包 {src.name!r} 缺少 OOXML 必需工作簿组件，请另存为 .xlsx 后上传。")
            ct_bytes = zf.read(norm_to_raw["[content_types].xml"])
            is_xlsm = "xl/vbaproject.bin" in norm_to_raw or "vbaproject.bin" in norm_to_raw or b"macroEnabled" in ct_bytes
            target_ext = "xlsm" if is_xlsm else "xlsx"
            need_rewrite = _needs_ooxml_zip_rewrite(zf, norm_to_raw, target_ext, force_wb=force_workbook)

        dst = tmp_dir / f"source.{target_ext}"
        if need_rewrite:
            _write_normalized_ooxml_zip(src, dst, target_ext)
        else:
            shutil.copyfile(src, dst)

        # preserve original OOXML parts for inspect/read XML fallbacks; run_py uses rebuild_ooxml_et_via_xml_fallback on openpyxl errors

        return PreparedETWorkbook(
            path=dst,
            source_path=src,
            tmp_dir=tmp_dir,
            kind="ooxml_zip",
            backend="ooxml-zip",
            lossy=False,
        )
    except (zipfile.BadZipFile, ET.ParseError, KeyError, ValueError) as exc:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        if True:
            try:
                eng_res = read_via_et_engine(src.read_bytes(), source=src.name)
            except ETEngineEncryptedError as enc_exc:
                raise UnsupportedETError(str(enc_exc)) from enc_exc
            if eng_res is not None:
                eng_sheets, eng_diag = eng_res
                if eng_sheets:
                    eng_sheets[0]["_et_diagnostics"] = eng_diag
                    return _materialize_grid_sheets_to_xlsx(src, eng_sheets, "ooxml_zip", "et-engine-ooxml")
        if isinstance(exc, UnsupportedETError):
            raise
        raise UnsupportedETError(f"无法解析 OOXML .et/.ett 文件 {src.name!r}: {exc}；请在 WPS 另存为 .xlsx 后重传。") from exc
    except Exception:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise


def _has_soffice_converter() -> bool:
    return bool(find_soffice_binary())


def _is_soffice_output_mojibake(xlsx_path: Path) -> bool:
    """Detect when LibreOffice silently fell back to Text/CSV import on a binary .et stream."""
    try:
        openpyxl = require_package("openpyxl")
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        try:
            if not wb.sheetnames:
                return True
            ws = wb[wb.sheetnames[0]]
            max_col = ws.max_column or 0
            sample_texts: list[str] = []
            for row in ws.iter_rows(min_row=1, max_row=15, max_col=5, values_only=True):
                non_empty = [v for v in row if v is not None and str(v).strip() != ""]
                if len(non_empty) > 1:
                    return False
                for v in non_empty:
                    if isinstance(v, str):
                        sample_texts.append(v)
            if not sample_texts:
                # Reject completely empty workbooks produced when LibreOffice fails to import a proprietary binary stream.
                has_any_cell = False
                for sn in wb.sheetnames:
                    for row in wb[sn].iter_rows(min_row=1, max_row=20, max_col=20, values_only=True):
                        if any(v is not None and str(v).strip() != "" for v in row):
                            has_any_cell = True
                            break
                    if has_any_cell:
                        break
                return not has_any_cell
            if max_col > 2:
                return False
            joined = "".join(sample_texts)[:512]
            if "\xd0\xcf\x11\xe0" in joined or "ÐÏ\x11à" in joined or "ÐÏ_x0011_à" in joined:
                return True
            ooxml_ctrl_hits = len(re.findall(r"_x00(?:0[0-8bcef]|1[0-9a-f])_", joined, re.I))
            if ooxml_ctrl_hits >= 3:
                return True
            bad_chars = sum(1 for ch in joined if ch == "\ufffd" or (ord(ch) < 32 and ch not in "\t\r\n"))
            return len(joined) >= 8 and (bad_chars / len(joined)) > 0.25
        finally:
            wb.close()
    except Exception:  # pylint: disable=broad-exception-caught
        return False


def convert_et_via_soffice(src: Path, timeout: int = 10) -> PreparedETWorkbook | None:
    """Convert .et/.ett/.xls to a temporary .xlsx using headless LibreOffice if installed and compatible."""
    if not _has_soffice_converter():
        return None
    tmp_dir = _make_staging_dir("et_soffice_")
    try:
        in_dir = tmp_dir / "in"
        out_dir = tmp_dir / "out"
        in_dir.mkdir(parents=True, exist_ok=True)
        out_dir.mkdir(parents=True, exist_ok=True)
        in_suffix = src.suffix.lower()
        # If CFB .et/.ett contains a standard BIFF stream name, naming the staging copy .xls improves Calc filter match.
        if in_suffix in WPS_EXCEL_SUFFIXES:
            try:
                raw_head = src.read_bytes()
                if raw_head.startswith(CFB_SIGNATURE):
                    snames = {s.lower() for s in scan_cfb_stream_names(raw_head)}
                    if snames & {"workbook", "book"}:
                        in_suffix = ".xls"
            except OSError:
                pass
        safe_input = in_dir / f"source{in_suffix}"
        shutil.copyfile(src, safe_input)
        run_soffice(
            ["--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(safe_input)],
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )
        converted = out_dir / "source.xlsx"
        if not converted.is_file() or converted.stat().st_size == 0 or not zipfile.is_zipfile(converted):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            return None
        with zipfile.ZipFile(converted, "r") as zf:
            norm_names = {n.replace("\\", "/").lstrip("./").lower() for n in zf.namelist()}
            if "xl/workbook.xml" not in norm_names or "[content_types].xml" not in norm_names:
                shutil.rmtree(tmp_dir, ignore_errors=True)
                return None
        if _is_soffice_output_mojibake(converted):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            return None
        return PreparedETWorkbook(
            path=converted,
            source_path=src,
            tmp_dir=tmp_dir,
            kind="cfb",
            backend="soffice",
            lossy=False,
            warning="已通过 LibreOffice 将 .et/.ett 转换为 .xlsx 处理；若含 WPS 专属复杂图表/宏请核对样式。",
        )
    except (OSError, subprocess.TimeoutExpired, zipfile.BadZipFile, RuntimeError):
        shutil.rmtree(tmp_dir, ignore_errors=True)
        return None


_ORIG_CONVERT_ET_VIA_SOFFICE = convert_et_via_soffice


def _xlrd_cell_value(ws, datemode: int, xlrd_mod, r_idx: int, c_idx: int):
    cell = ws.cell(r_idx, c_idx)
    if cell.ctype == xlrd_mod.XL_CELL_EMPTY:
        return None
    if cell.ctype == xlrd_mod.XL_CELL_DATE:
        dt = xlrd_mod.xldate_as_datetime(cell.value, datemode)
        if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
            return dt.date()
        return dt
    if cell.ctype == xlrd_mod.XL_CELL_BOOLEAN:
        return bool(cell.value)
    return cell.value


def _try_read_xlrd_sheets(raw: bytes) -> list[dict] | None:
    try:
        xlrd_mod = importlib.import_module("xlrd")
        book = xlrd_mod.open_workbook(file_contents=raw, formatting_info=False)
    except Exception:  # pylint: disable=broad-exception-caught
        return None
    sheets: list[dict] = []
    for ws in book.sheets():
        rows = [
            [_xlrd_cell_value(ws, book.datemode, xlrd_mod, r, c) for c in range(ws.ncols)]
            for r in range(ws.nrows)
        ]
        merges = [(r1 + 1, r2, c1 + 1, c2) for (r1, r2, c1, c2) in ws.merged_cells]
        sheets.append({"name": ws.name, "rows": rows, "merges": merges})
    return sheets or None


def _try_read_calamine_sheets(raw: bytes) -> list[dict] | None:
    try:
        calamine_mod = importlib.import_module("python_calamine")
        book = calamine_mod.CalamineWorkbook.from_object(io.BytesIO(raw))
    except Exception:  # pylint: disable=broad-exception-caught
        return None
    sheets: list[dict] = []
    for sname in book.sheet_names:
        rows = book.get_sheet_by_name(sname).to_python(skip_empty_area=False)
        cleaned_rows = [
            [
                val.date() if (isinstance(val, datetime.datetime) and val.hour == val.minute == val.second == 0) else val
                for val in row
            ]
            for row in rows
        ]
        sheets.append({"name": sname, "rows": cleaned_rows, "merges": []})
    return sheets or None


def _prepare_cfb_ooxml_bytes(src: Path, zip_bytes: bytes, *, for_edit: bool = False) -> PreparedETWorkbook:
    tmp_dir = _make_staging_dir("et_cfbooxml_")
    raw_zip = tmp_dir / "embedded.et"
    raw_zip.write_bytes(zip_bytes)
    try:
        prep = _prepare_ooxml_et_copy(raw_zip, force_workbook=True, for_edit=for_edit)
        prep.source_path = src
        prep.backend = "cfb-ooxml"
        return prep
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def read_cfb_sheets_via_python(src: Path) -> tuple[str, list[dict]] | None:
    """Read legacy binary CFB .et/.ett/.xls sheet values via et_engine, xlrd, calamine, or stdlib BIFF."""
    raw = src.read_bytes()
    try:
        eng_res = read_via_et_engine(raw, source=src.name)
    except ETEngineEncryptedError as exc:
        raise UnsupportedETError(str(exc)) from exc
    if eng_res is not None:
        sheets, diag = eng_res
        if sheets:
            sheets[0]["_et_diagnostics"] = diag
            return "et-engine", sheets
    xlrd_sheets = _try_read_xlrd_sheets(raw)
    if xlrd_sheets is not None:
        return "xlrd", xlrd_sheets
    cal_sheets = _try_read_calamine_sheets(raw)
    if cal_sheets is not None:
        return "calamine", cal_sheets
    biff_res = read_cfb_biff_auto(raw)
    if biff_res is not None and biff_res[0] == "biff-stdlib":
        return "biff-stdlib", biff_res[1]
    return None


def try_prepare_cfb_ooxml(src: Path) -> PreparedETWorkbook | None:
    """If a CFB .et/.ett embeds a zlib-compressed OOXML zip stream, extract it losslessly."""
    raw = src.read_bytes()
    try:
        res = read_cfb_biff_auto(raw)
    except BiffEncryptedError as exc:
        raise UnsupportedETError(str(exc)) from exc
    if res is not None and res[0] == "cfb-ooxml" and isinstance(res[1], bytes):
        return _prepare_cfb_ooxml_bytes(src, res[1])
    return None


def _text_et_to_grid_sheets(src: Path, kind: str, max_cell_len: int = 0) -> list[dict]:
    raw = src.read_bytes()
    classified = classify_text_table_bytes(raw)
    text = classified[1] if classified else ""
    if kind == "html":
        names, metas = build_html_grid_sheets(src, text, max_cell_len)
    elif kind == "xml2003":
        names, metas = build_xml2003_grid_sheets(text, max_cell_len)
    else:
        sname, rows, _ = extract_csv_sheet(src)
        return [{"name": sname, "rows": rows, "merges": []}]
    del names
    return [
        {
            "name": m["name"],
            "rows": [[m["cell_getter"](r, c) for c in range(1, m["max_col"] + 1)] for r in range(1, m["max_row"] + 1)],
            "merges": list(m.get("merge_bounds") or []),
        }
        for m in metas
    ]


def _sanitize_xml_cell_val(val: object) -> object:
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return None
    if isinstance(val, str):
        return _ILLEGAL_XML_RE.sub("", val)
    return val


def _clean_sheet_title(raw_name: object, idx: int, used_titles: set[str]) -> str:
    cleaned = _INVALID_TITLE_RE.sub("_", _ILLEGAL_XML_RE.sub("", str(raw_name or ""))).strip().strip("'")
    base = cleaned or f"Sheet{idx + 1}"
    candidate = base[:31]
    suffix_num = 2
    while not candidate or candidate.casefold() in used_titles:
        tail = f"_{suffix_num}"
        candidate = f"{base[: 31 - len(tail)]}{tail}"
        suffix_num += 1
    used_titles.add(candidate.casefold())
    return candidate


def _write_materialized_cells(ws, sheet: dict) -> tuple[int, int]:
    data_max_r = 0
    data_max_c = 0
    num_formats = sheet.get("num_formats") or {}
    if "grid" in sheet:
        items = sheet["grid"].items()
    else:
        items = (
            ((r_idx, c_idx), raw_val)
            for r_idx, row_vals in enumerate(sheet.get("rows") or (), start=1)
            for c_idx, raw_val in enumerate(row_vals, start=1)
        )
    for (r_idx, c_idx), raw_val in items:
        val = _sanitize_xml_cell_val(raw_val)
        if val is not None:
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            nf = num_formats.get((r_idx, c_idx))
            if nf and isinstance(nf, str):
                cell.number_format = _ILLEGAL_XML_RE.sub("", nf)
            data_max_r = max(data_max_r, r_idx)
            data_max_c = max(data_max_c, c_idx)
    return data_max_r, data_max_c


def _populate_materialized_sheet(
    ws, sheet: dict, idx: int, used_titles: set[str], *, allow_hidden: bool = False
) -> None:
    ws.title = _clean_sheet_title(sheet.get("name"), idx, used_titles)
    sstate = sheet.get("sheet_state")
    if allow_hidden and sstate in ("hidden", "veryHidden"):
        ws.sheet_state = sstate
    data_max_r, data_max_c = _write_materialized_cells(ws, sheet)
    r_cap = max(data_max_r + 200, 500)
    c_cap = max(data_max_c + 50, 200)
    for r1, r2, c1, c2 in sheet.get("merges") or ():
        if 1 <= r1 <= r2 <= r_cap and 1 <= c1 <= c2 <= c_cap:
            ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    # Prefer faithful BIFF8 original styles (fonts, alignments, wrap_text, borders, fills, row heights, col widths).
    styled_by_biff = apply_biff8_styles_to_worksheet(ws, sheet, data_max_r=data_max_r, data_max_c=data_max_c)
    if not styled_by_biff and 0 < data_max_r <= 500 and 0 < data_max_c <= 50 and (data_max_r * data_max_c) <= 5000:
        from openpyxl.styles import Alignment, Border, Font, Side  # pylint: disable=import-outside-toplevel
        from openpyxl.utils import get_column_letter  # pylint: disable=import-outside-toplevel

        thin = Side(style="thin", color="D9D9D9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        base_font = Font(name="Microsoft YaHei", size=10)
        base_align = Alignment(vertical="center", wrap_text=True)
        for r in range(1, data_max_r + 1):
            for c in range(1, data_max_c + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    cell.font = base_font
                    cell.border = border
                    cell.alignment = base_align
        for c in range(1, data_max_c + 1):
            best = 10.0
            for r in range(1, min(data_max_r, 200) + 1):
                val = ws.cell(row=r, column=c).value
                if val is not None:
                    s = str(val).split("\n")[0]
                    best = max(best, sum(2.0 if ord(ch) > 127 else 1.05 for ch in s) + 3.0)
            ws.column_dimensions[get_column_letter(c)].width = round(min(best, 42.0), 2)


def _build_materialized_warning(src: Path, sheets: list[dict], backend: str) -> str:
    base = f"通过 {backend} 读取 {src.name}（只读数值提取，不含公式与样式）。"
    diag = sheets[0].get("_et_diagnostics") if sheets else None
    if isinstance(diag, dict):
        notes: list[str] = []
        if diag.get("omissions_affect_cell_values"):
            notes.append("部分损坏单元格或记录已跳过，可能影响完整值覆盖")
        if diag.get("missing_formula_cache"):
            notes.append("部分公式缺少缓存值，未重算")
        if notes:
            return base + " 注意：" + "；".join(notes) + "。"
    return base


def _materialize_grid_sheets_to_xlsx(src: Path, sheets: list[dict], kind: str, backend: str) -> PreparedETWorkbook:
    openpyxl = require_package("openpyxl")
    tmp_dir = _make_staging_dir("et_mat_")
    try:
        wb = openpyxl.Workbook()
        used_titles: set[str] = set()
        has_visible = any((s.get("sheet_state") or "visible") == "visible" for s in sheets)
        for idx, sheet in enumerate(sheets):
            ws = wb.active if idx == 0 else wb.create_sheet()
            _populate_materialized_sheet(ws, sheet, idx, used_titles, allow_hidden=(len(sheets) > 1 and has_visible))
        out_path = tmp_dir / "materialized.xlsx"
        wb.save(out_path)
        wb.close()
        return PreparedETWorkbook(
            path=out_path,
            source_path=src,
            tmp_dir=tmp_dir,
            kind=kind,
            backend=backend,
            lossy=True,
            warning=_build_materialized_warning(src, sheets, backend),
        )
    except Exception:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise


def _describe_cfb_streams(raw: bytes) -> str:
    streams = extract_cfb_streams(raw)
    if streams:
        meta = {"SummaryInformation", "DocumentSummaryInformation", "CompObj"}
        detail = [
            f"{name}({len(data)}B, head={data[:8].hex()})" if name.lstrip("\x05") not in meta else name.lstrip("\x05")
            for name, data in sorted(streams.items())
        ]
        return "，包含流: " + ", ".join(detail[:6])
    dir_names = sorted(scan_cfb_stream_names(raw) - {"Root Entry"})
    return ("，检测到流名: " + ", ".join(dir_names[:6])) if dir_names else ""


def _cfb_failure_message(src: Path, *, for_edit: bool) -> str:
    raw = src.read_bytes()
    stream_hint = _describe_cfb_streams(raw)
    fmt_label = src.suffix.lower() or ".et"
    if for_edit:
        return (
            f"输入模板 {src.name!r} 为旧版二进制 CFB {fmt_label}{stream_hint}，"
            "当前环境缺少兼容的 LibreOffice(soffice) 无损转码能力，无法保留原模板样式与公式直接填报；"
            "请先在 WPS/Excel 中打开并“另存为 .xlsx”后重新上传。"
        )
    return (
        f"无法读取旧版二进制 {fmt_label} 文件 {src.name!r}{stream_hint}："
        "若包含 WPS 专属私有流（非标准 BIFF8/zlib-OOXML）且环境无 LibreOffice/WPS 转换器，"
        "请先在 WPS 中“另存为 .xlsx”后再上传。"
    )


def inspect_cfb_or_zip_et(src: Path, kind: str, *, for_edit: bool = False) -> tuple[str, object]:
    """Resolve CFB/non-OOXML-ZIP .et/.ett/.xls: pure-Python lossless/read decoders first, soffice last."""
    raw = src.read_bytes()
    biff_res = None
    if kind == "cfb":
        try:
            biff_res = read_cfb_biff_auto(raw)
        except BiffEncryptedError as exc:
            raise UnsupportedETError(str(exc)) from exc
        if biff_res is not None and biff_res[0] == "cfb-ooxml" and isinstance(biff_res[1], bytes):
            return "prepared", _prepare_cfb_ooxml_bytes(src, biff_res[1], for_edit=for_edit)

    if for_edit:
        lo_res = convert_et_via_soffice(src)
        if lo_res is not None:
            return "prepared", lo_res
        # No soffice in cloud sandbox: fall through to pure-Python et_engine/BIFF readers
        # and materialize into an .xlsx preserving sheet structure, headers, merges, and formats.

    # Fast pure-Python stdlib et_engine first (zero external deps, tolerant CFB/BIFF8/BIFF5/OOXML/text).
    try:
        eng_res = read_via_et_engine(raw, source=src.name)
    except ETEngineEncryptedError as exc:
        raise UnsupportedETError(str(exc)) from exc
    if eng_res is not None:
        eng_sheets, eng_diag = eng_res
        if eng_sheets:
            eng_sheets[0]["_et_diagnostics"] = eng_diag
            return "sheets", ("et-engine", eng_sheets)

    # Secondary in-process readers before attempting LibreOffice cold start.
    xlrd_sheets = _try_read_xlrd_sheets(raw)
    if xlrd_sheets is not None:
        return "sheets", ("xlrd", xlrd_sheets)
    cal_sheets = _try_read_calamine_sheets(raw)
    if cal_sheets is not None:
        return "sheets", ("calamine", cal_sheets)
    if biff_res is not None and biff_res[0] == "biff-stdlib":
        return "sheets", ("biff-stdlib", biff_res[1])

    lo_res = convert_et_via_soffice(src)
    if lo_res is not None:
        return "prepared", lo_res
    raise UnsupportedETError(_cfb_failure_message(src, for_edit=False))


def _prepare_cfb_or_zip_et(src: Path, kind: str, *, for_edit: bool) -> PreparedETWorkbook:
    mode, obj = inspect_cfb_or_zip_et(src, kind, for_edit=for_edit)
    if mode == "prepared":
        return obj
    backend, raw_sheets = obj
    return _materialize_grid_sheets_to_xlsx(src, raw_sheets, kind, backend)


def prepare_et_workbook(file_path: str | Path, *, for_edit: bool = False) -> PreparedETWorkbook:
    """Sniff and materialize an .et/.ett/.xls file into a temporary .xlsx/.xlsm for safe reading or editing."""
    src = Path(file_path)
    cached = _try_load_cached_et(src, for_edit=for_edit)
    if cached is not None:
        return cached

    kind = sniff_et_format(src)
    if kind == "ooxml_zip":
        prep = _prepare_ooxml_et_copy(src, force_workbook=True, for_edit=for_edit)
        return _store_cached_et(prep, for_edit=for_edit)
    if kind == "cfb_encrypted":
        raise UnsupportedETError(
            f"输入文件 {src.name!r} 已启用密码加密保护，沙箱无法直接解密；"
            "请先在 WPS/Excel 中取消密码并另存为未加密的 .xlsx 后重新上传。"
        )
    if kind in ("cfb", "other_zip"):
        prep = _prepare_cfb_or_zip_et(src, kind, for_edit=for_edit)
        return _store_cached_et(prep, for_edit=for_edit)
    if kind in ("html", "xml2003", "text"):
        prep = _materialize_grid_sheets_to_xlsx(src, _text_et_to_grid_sheets(src, kind), kind, kind)
        return _store_cached_et(prep, for_edit=for_edit)
    raise UnsupportedETError(
        f"无法识别 {src.name!r} 的 {src.suffix.lower() or '.et'} 文件格式（非 OOXML、CFB 或文本表格）；"
        "请在 WPS/Excel 中另存为 .xlsx 后重新上传。"
    )


def cfb_sheets_to_inspect_payload(src: Path, backend: str, raw_sheets: list[dict], query: InspectQuery) -> dict:
    """Convert extracted CFB/BIFF sheet descriptors directly into an inspect_xlsx payload."""
    suffix_label = src.suffix.lower().lstrip(".") or "et"
    sheet_names = [s["name"] for s in raw_sheets]
    sheets_meta = [build_sparse_grid_sheet_meta(s["name"], s, query.max_cell_len) for s in raw_sheets]
    warnings = ["et_read_values_ok_auto_export_xlsx_on_fill"]
    diag = raw_sheets[0].get("_et_diagnostics") if raw_sheets else None
    extra = {
        "warnings": warnings,
        "conversion_backend": backend,
        "et_capabilities": describe_et_capabilities(src, backend, lossy=True),
    }
    if isinstance(diag, dict):
        extra["et_diagnostics"] = diag
        if diag.get("omissions_affect_cell_values"):
            warnings.append("partial_cell_value_omissions_detected")
        if diag.get("missing_formula_cache"):
            warnings.append("formula_cache_missing_unrecalculated")
    return build_grid_summary_and_slice((src.name, f"{suffix_label}-{backend}", extra), sheet_names, sheets_meta, query)


def inspect_et_grid_fallback(src: Path, kind: str, query: InspectQuery) -> dict:
    """Fast-path inspection for text/HTML/XML or Python-decoded CFB .et/.ett/.xls spreadsheets."""
    suffix_label = src.suffix.lower().lstrip(".") or "et"
    if kind in ("html", "xml2003", "text"):
        text_pair = classify_text_table_bytes(src.read_bytes())
        text = text_pair[1] if text_pair else ""
        res = inspect_text_disguised_spreadsheet(src, kind, text, query, fmt_prefix=suffix_label)
        if query.mode == "summary":
            res["et_capabilities"] = describe_et_capabilities(src, kind, lossy=True)
        return res

    mode, obj = inspect_cfb_or_zip_et(src, kind, for_edit=False)
    if mode == "prepared":
        with obj as prep:
            from inspect_xlsx import _inspect_excel  # pylint: disable=import-outside-toplevel

            res = _inspect_excel(prep.path, query)
            res["file"] = src.name
            res["format"] = f"{suffix_label}-{'ooxml' if prep.backend == 'cfb-ooxml' else prep.backend}"
            res["conversion_backend"] = prep.backend
            if query.mode == "summary":
                res["et_capabilities"] = describe_et_capabilities(src, prep.backend, lossy=prep.lossy)
            if prep.warning:
                res["warnings"] = [prep.warning]
            return res
    backend, raw_sheets = obj
    return cfb_sheets_to_inspect_payload(src, backend, raw_sheets, query)
