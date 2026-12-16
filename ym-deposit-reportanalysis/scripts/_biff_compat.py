"""Pure-Python stdlib OLE2/CFB stream extractor and BIFF8/BIFF5 spreadsheet reader."""

from __future__ import annotations

from dataclasses import dataclass
import datetime
import io
import math
import struct
import zipfile
import zlib

CFB_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREE_SECT = 0xFFFFFFFF
_END_OF_CHAIN = 0xFFFFFFFE
_NO_STREAM = 0xFFFFFFFF
_MAX_CHAIN_STEPS = 65536
_ZLIB_HEADERS = (b"\x78\x9c", b"\x78\xda", b"\x78\x01", b"\x78\x5e")
_CFB_META_STREAMS = frozenset({"summaryinformation", "documentsummaryinformation", "compobj"})
_MAX_MERGE_SPAN = 100000
_MAX_PREFIX_SCAN = 256

_CODEPAGE_MAP = {
    936: "gb18030",
    54936: "gb18030",
    10008: "gb18030",
    950: "cp950",
    932: "cp932",
    949: "cp949",
    1200: "utf-16-le",
    1252: "cp1252",
    65001: "utf-8",
    20127: "ascii",
    10000: "mac_roman",
}
_BUILTIN_DATE_IDS = frozenset({*range(14, 23), *range(27, 37), *range(45, 48), *range(50, 59)})
_BUILTIN_NUM_FORMATS = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    14: "yyyy-mm-dd",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    22: "yyyy-mm-dd hh:mm",
    37: "#,##0;(#,##0)",
    38: "#,##0;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss",
    49: "@",
}
_BIFF_ERR_MAP = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0F: "#VALUE!",
    0x17: "#REF!",
    0x1D: "#NAME?",
    0x24: "#NUM!",
    0x2A: "#N/A",
}
_BOF_OPCODES = frozenset({0x0809, 0x0409, 0x0209, 0x0009})


class BiffEncryptedError(ValueError):
    """Raised when a BIFF workbook contains a FILEPASS encryption record."""


@dataclass(frozen=True)
class _CfbHeader:
    sec_size: int
    mini_sec_size: int
    num_fat: int
    first_dir: int
    mini_cutoff: int
    minifat: tuple[int, int]
    first_difat: int


@dataclass(frozen=True)
class _CfbDirEntry:
    idx: int
    name: str
    obj_type: int
    left_sib: int
    right_sib: int
    child_id: int
    start_sec: int
    stream_size: int


def _parse_cfb_header(raw: bytes) -> _CfbHeader | None:
    if len(raw) < 512 or raw[:8] != CFB_SIGNATURE:
        return None
    sec_shift, mini_shift = struct.unpack_from("<HH", raw, 30)
    if sec_shift not in (9, 12):
        return None
    if mini_shift == 0:
        mini_shift = 6
    elif mini_shift < 3 or mini_shift > sec_shift:
        return None
    sec_size = 1 << sec_shift
    if len(raw) < sec_size * 2:
        return None
    return _CfbHeader(
        sec_size=sec_size,
        mini_sec_size=1 << mini_shift,
        num_fat=struct.unpack_from("<I", raw, 44)[0],
        first_dir=struct.unpack_from("<I", raw, 48)[0],
        mini_cutoff=struct.unpack_from("<I", raw, 56)[0],
        minifat=(struct.unpack_from("<I", raw, 60)[0], struct.unpack_from("<I", raw, 64)[0]),
        first_difat=struct.unpack_from("<I", raw, 68)[0],
    )


def _append_unique_fat_sid(sid: int, total_secs: int, max_fat: int, fat_sids: list[int], seen_fat: set[int]) -> bool:
    if sid < total_secs and sid not in seen_fat:
        seen_fat.add(sid)
        fat_sids.append(sid)
    return len(fat_sids) >= max_fat


def _collect_difat_fat_sids(raw: bytes, hdr: _CfbHeader, fat_sids: list[int], seen_fat: set[int]) -> None:
    sec_size = hdr.sec_size
    total_secs = max(0, (len(raw) - sec_size) // sec_size)
    max_fat = min(hdr.num_fat, total_secs) if hdr.num_fat > 0 else min(109, total_secs)
    cur_difat = hdr.first_difat
    seen_difat: set[int] = set()
    entries_per_sec = sec_size // 4
    while (
        len(fat_sids) < max_fat
        and cur_difat < total_secs
        and cur_difat not in seen_difat
        and len(seen_difat) < 1024
    ):
        seen_difat.add(cur_difat)
        off = (cur_difat + 1) * sec_size
        if off + sec_size > len(raw):
            break
        vals = struct.unpack_from(f"<{entries_per_sec}I", raw, off)
        for sid in vals[:-1]:
            if _append_unique_fat_sid(sid, total_secs, max_fat, fat_sids, seen_fat):
                break
        cur_difat = vals[-1]


def _read_fat_indices(raw: bytes, hdr: _CfbHeader) -> list[int]:
    sec_size = hdr.sec_size
    total_secs = max(0, (len(raw) - sec_size) // sec_size)
    max_fat = min(hdr.num_fat, total_secs) if hdr.num_fat > 0 else min(109, total_secs)
    fat_sids: list[int] = []
    seen_fat: set[int] = set()
    for slot in range(109):
        if _append_unique_fat_sid(struct.unpack_from("<I", raw, 76 + slot * 4)[0], total_secs, max_fat, fat_sids, seen_fat):
            break
    if len(fat_sids) < max_fat:
        _collect_difat_fat_sids(raw, hdr, fat_sids, seen_fat)

    entries_per_sec = sec_size // 4
    fat: list[int] = []
    for fsid in fat_sids:
        off = (fsid + 1) * sec_size
        if off + sec_size <= len(raw):
            fat.extend(struct.unpack_from(f"<{entries_per_sec}I", raw, off))
    return fat


def _read_sector_chain(
    raw: bytes, sec_size: int, fat: list[int], start_sec: int, max_bytes: int | None = None
) -> bytes:
    total_secs = max(0, (len(raw) - sec_size) // sec_size)
    chunks: list[bytes] = []
    seen: set[int] = set()
    collected = 0
    cur = start_sec
    while cur < total_secs and cur not in seen and len(seen) < _MAX_CHAIN_STEPS:
        seen.add(cur)
        off = (cur + 1) * sec_size
        chunk = raw[off : off + sec_size]
        chunks.append(chunk)
        collected += len(chunk)
        if max_bytes is not None and collected >= max_bytes:
            break
        if cur >= len(fat):
            break
        nxt = fat[cur]
        if nxt >= _END_OF_CHAIN:
            break
        cur = nxt
    joined = b"".join(chunks)
    return joined[:max_bytes] if max_bytes is not None else joined


def _read_ministream_slice(
    mini_stream: bytes, mini_fat: list[int], start_sec: int, size: int, mini_sec_size: int
) -> bytes:
    total_mini = len(mini_stream) // mini_sec_size
    chunks: list[bytes] = []
    seen: set[int] = set()
    cur = start_sec
    collected = 0
    while cur < total_mini and cur not in seen and len(seen) < _MAX_CHAIN_STEPS and collected < size:
        seen.add(cur)
        off = cur * mini_sec_size
        chunks.append(mini_stream[off : off + mini_sec_size])
        collected += mini_sec_size
        if cur >= len(mini_fat):
            break
        nxt = mini_fat[cur]
        if nxt >= _END_OF_CHAIN:
            break
        cur = nxt
    return b"".join(chunks)[:size]


def _parse_cfb_dir_entries(dir_bytes: bytes) -> list[_CfbDirEntry]:
    entries: list[_CfbDirEntry] = []
    for idx, off in enumerate(range(0, len(dir_bytes) - 127, 128)):
        obj_type = dir_bytes[off + 66]
        nlen = struct.unpack_from("<H", dir_bytes, off + 64)[0]
        if obj_type not in (1, 2, 5) or nlen < 2 or nlen > 64:
            entries.append(_CfbDirEntry(idx, "", 0, _NO_STREAM, _NO_STREAM, _NO_STREAM, _FREE_SECT, 0))
            continue
        name = dir_bytes[off : off + nlen].decode("utf-16-le", "ignore").rstrip("\x00")
        left_sib, right_sib, child_id = struct.unpack_from("<III", dir_bytes, off + 68)
        start_sec = struct.unpack_from("<I", dir_bytes, off + 116)[0]
        stream_size = struct.unpack_from("<I", dir_bytes, off + 120)[0]
        entries.append(_CfbDirEntry(idx, name, obj_type, left_sib, right_sib, child_id, start_sec, stream_size))
    return entries


def _collect_root_child_indices(entries: list[_CfbDirEntry]) -> set[int]:
    """Walk the red-black sibling tree of Root Entry's direct children to identify top-level streams."""
    root_entry = next((e for e in entries if e.obj_type == 5), None)
    if root_entry is None or root_entry.child_id >= len(entries):
        return set()
    top_level: set[int] = set()
    stack = [root_entry.child_id]
    while stack and len(top_level) < len(entries):
        nid = stack.pop()
        if nid >= len(entries) or nid in top_level:
            continue
        node = entries[nid]
        if node.obj_type == 0:
            continue
        top_level.add(nid)
        if node.left_sib < len(entries):
            stack.append(node.left_sib)
        if node.right_sib < len(entries):
            stack.append(node.right_sib)
    return top_level


def _load_minifat_ctx(
    raw: bytes, hdr: _CfbHeader, fat: list[int], entries: list[_CfbDirEntry]
) -> tuple[bytes, list[int]]:
    root_entry = next((e for e in entries if e.obj_type == 5), None)
    if root_entry is None or root_entry.start_sec == _FREE_SECT or root_entry.stream_size <= 0:
        return b"", []
    mini_stream = _read_sector_chain(raw, hdr.sec_size, fat, root_entry.start_sec, min(root_entry.stream_size, len(raw)))
    mini_fat: list[int] = []
    first_minifat, num_minifat = hdr.minifat
    if num_minifat > 0 and first_minifat < _END_OF_CHAIN:
        mf_cap = min(num_minifat * hdr.sec_size, len(raw))
        mf_raw = _read_sector_chain(raw, hdr.sec_size, fat, first_minifat, mf_cap)
        mini_fat = list(struct.unpack_from(f"<{len(mf_raw) // 4}I", mf_raw))
    return mini_stream, mini_fat


def scan_cfb_stream_names(raw: bytes) -> set[str]:
    """Scan an OLE2 Compound File Binary buffer for storage and stream names with full DIFAT support."""
    hdr = _parse_cfb_header(raw)
    if hdr is None:
        return set()
    fat = _read_fat_indices(raw, hdr)
    entries = _parse_cfb_dir_entries(_read_sector_chain(raw, hdr.sec_size, fat, hdr.first_dir, len(raw)))
    return {e.name for e in entries if e.obj_type in (1, 2, 5) and e.name}


def extract_cfb_streams(raw: bytes) -> dict[str, bytes]:
    """Extract stream payloads from an OLE2 Compound File Binary buffer, preserving root-level priority."""
    hdr = _parse_cfb_header(raw)
    if hdr is None:
        return {}
    fat = _read_fat_indices(raw, hdr)
    entries = _parse_cfb_dir_entries(_read_sector_chain(raw, hdr.sec_size, fat, hdr.first_dir, len(raw)))
    mini_stream, mini_fat = _load_minifat_ctx(raw, hdr, fat, entries)
    top_level_ids = _collect_root_child_indices(entries)

    # Process root-level entries first so nested OLE objects/charts never overwrite root streams like Workbook.
    ordered = sorted(entries, key=lambda e: (0 if e.idx in top_level_ids else 1, e.idx))
    streams: dict[str, bytes] = {}
    for entry in ordered:
        if entry.obj_type != 2 or not entry.name or entry.stream_size == 0 or entry.start_sec >= _END_OF_CHAIN:
            continue
        if entry.name in streams:
            continue
        capped = min(entry.stream_size, len(raw))
        if capped < hdr.mini_cutoff and mini_stream:
            data = _read_ministream_slice(mini_stream, mini_fat, entry.start_sec, capped, hdr.mini_sec_size)
        else:
            data = _read_sector_chain(raw, hdr.sec_size, fat, entry.start_sec, capped)
        streams[entry.name] = data
    return streams


def _iter_biff_records(stream: bytes, start: int = 0):
    pos = start
    end = len(stream)
    while pos + 4 <= end:
        opcode, length = struct.unpack_from("<HH", stream, pos)
        pos += 4
        if pos + length > end:
            break
        yield opcode, stream[pos : pos + length], pos - 4
        pos += length


class _BiffChunkCursor:
    """Spanning byte/string cursor across SST/STRING + CONTINUE records."""

    def __init__(self, chunks: list[bytes]) -> None:
        self.chunks = chunks
        self.idx = 0
        self.pos = 0

    def _advance_chunk(self) -> bool:
        while self.idx < len(self.chunks) and self.pos >= len(self.chunks[self.idx]):
            self.idx += 1
            self.pos = 0
        return self.idx < len(self.chunks)

    def read_raw(self, count: int) -> bytes:
        """Read exact raw bytes across CONTINUE chunk boundaries."""
        out = bytearray()
        rem = count
        while rem > 0 and self._advance_chunk():
            chunk = self.chunks[self.idx]
            take = min(rem, len(chunk) - self.pos)
            out.extend(chunk[self.pos : self.pos + take])
            self.pos += take
            rem -= take
        return bytes(out)

    def read_u16(self) -> int:
        """Read unsigned 16-bit integer from spanning chunks."""
        raw = self.read_raw(2)
        return struct.unpack("<H", raw)[0] if len(raw) == 2 else 0

    def read_u32(self) -> int:
        """Read unsigned 32-bit integer from spanning chunks."""
        raw = self.read_raw(4)
        return struct.unpack("<I", raw)[0] if len(raw) == 4 else 0

    def read_sst_text(self, cch: int, initial_utf16: bool) -> str:
        """Decode BIFF8 character sequence across CONTINUE encoding transitions."""
        parts: list[str] = []
        rem = cch
        is_utf16 = initial_utf16
        while rem > 0:
            if self.idx >= len(self.chunks):
                break
            chunk = self.chunks[self.idx]
            if self.pos >= len(chunk):
                self.idx += 1
                self.pos = 0
                if self.idx >= len(self.chunks):
                    break
                chunk = self.chunks[self.idx]
                if not chunk:
                    continue
                is_utf16 = bool(chunk[0] & 0x01)
                self.pos = 1
            step = 2 if is_utf16 else 1
            avail_chars = (len(chunk) - self.pos) // step
            if avail_chars <= 0:
                self.idx += 1
                self.pos = 0
                continue
            take = min(rem, avail_chars)
            raw_slice = chunk[self.pos : self.pos + take * step]
            parts.append(raw_slice.decode("utf-16-le" if is_utf16 else "latin-1", "replace"))
            self.pos += take * step
            rem -= take
        return "".join(parts)


def _decode_biff8_sst(chunks: list[bytes]) -> list[str]:
    if not chunks or len(chunks[0]) < 8:
        return []
    cursor = _BiffChunkCursor(chunks)
    _total, unique_cnt = struct.unpack("<II", cursor.read_raw(8))
    strings: list[str] = []
    for _ in range(unique_cnt):
        hdr = cursor.read_raw(3)
        if len(hdr) < 3:
            break
        cch, flags = struct.unpack("<HB", hdr)
        rt_count = cursor.read_u16() if (flags & 0x08) else 0
        ext_size = cursor.read_u32() if (flags & 0x04) else 0
        text = cursor.read_sst_text(cch, bool(flags & 0x01))
        if rt_count:
            cursor.read_raw(rt_count * 4)
        if ext_size:
            cursor.read_raw(ext_size)
        strings.append(text)
    return strings


def _decode_biff_unicode(
    payload: bytes,
    offset: int,
    *,
    one_byte_len: bool = False,
    continue_chunks: list[bytes] | None = None,
) -> tuple[str, int]:
    """Decode BIFF8 XLUnicodeString/XLUnicodeRichExtendedString (handling 0x04 Asian phonetic & 0x08 rich-text)."""
    if offset >= len(payload):
        return "", offset
    if one_byte_len:
        cch = payload[offset]
        pos = offset + 1
    else:
        if offset + 2 > len(payload):
            return "", offset
        cch = struct.unpack_from("<H", payload, offset)[0]
        pos = offset + 2
    if pos >= len(payload):
        return "", pos
    flags = payload[pos]
    pos += 1
    is_utf16 = bool(flags & 0x01)
    rt_count = 0
    ext_size = 0
    if flags & 0x08:
        if pos + 2 <= len(payload):
            rt_count = struct.unpack_from("<H", payload, pos)[0]
            pos += 2
    if flags & 0x04:
        if pos + 4 <= len(payload):
            ext_size = struct.unpack_from("<I", payload, pos)[0]
            pos += 4

    if continue_chunks:
        cursor = _BiffChunkCursor([payload[pos:], *continue_chunks])
        text = cursor.read_sst_text(cch, is_utf16)
        return text, len(payload)

    byte_len = cch * (2 if is_utf16 else 1)
    raw_txt = payload[pos : pos + byte_len]
    end_pos = pos + len(raw_txt) + rt_count * 4 + ext_size
    return raw_txt.decode("utf-16-le" if is_utf16 else "latin-1", "replace"), min(end_pos, len(payload))


def _decode_rk(rk_val: int) -> int | float:
    div_100 = bool(rk_val & 0x01)
    is_int = bool(rk_val & 0x02)
    if is_int:
        num = struct.unpack("<i", struct.pack("<I", rk_val & 0xFFFFFFFC))[0] >> 2
        return num / 100.0 if div_100 else num
    dbl = struct.unpack("<d", struct.pack("<II", 0, rk_val & 0xFFFFFFFC))[0]
    return dbl / 100.0 if div_100 else dbl


def _is_date_format(fmt_id: int, fmt_map: dict[int, str]) -> bool:
    if fmt_id in _BUILTIN_DATE_IDS:
        return True
    fmt = fmt_map.get(fmt_id, "")
    if not fmt:
        return False
    cleaned = []
    in_quote = False
    in_bracket = False
    for ch in fmt:
        if ch == '"':
            in_quote = not in_quote
        elif not in_quote:
            if ch == "[":
                in_bracket = True
            elif ch == "]":
                in_bracket = False
            elif not in_bracket:
                cleaned.append(ch)
    body = "".join(cleaned).lower()
    if "0" in body or "#" in body:
        return False
    return any(tok in body for tok in ("yy", "mm", "dd", "hh", "年", "月", "日"))


def _resolve_xf_num_format(xf_idx: int, ctx: dict) -> str | None:
    xf_list = ctx["xf_formats"]
    fmt_id = xf_list[xf_idx] if xf_idx < len(xf_list) else 0
    if fmt_id == 0:
        return None
    if fmt_id in ctx["formats"]:
        return ctx["formats"][fmt_id]
    return _BUILTIN_NUM_FORMATS.get(fmt_id)


def _excel_serial_to_date(serial: float, datemode: int) -> object:
    if not 0 <= serial <= 2958465:
        return serial
    base = datetime.datetime(1904, 1, 1) if datemode == 1 else datetime.datetime(1899, 12, 30)
    try:
        dt = base + datetime.timedelta(days=float(serial))
    except OverflowError:
        return serial
    if dt.hour == 0 and dt.minute == 0 and dt.second == 0 and dt.microsecond == 0:
        return dt.date()
    return dt


def _format_num_cell(val: float, xf_idx: int, ctx: dict) -> object:
    xf_list = ctx["xf_formats"]
    fmt_id = xf_list[xf_idx] if xf_idx < len(xf_list) else 0
    if _is_date_format(fmt_id, ctx["formats"]):
        return _excel_serial_to_date(val, ctx["datemode"])
    return val


def _consume_biff_global_meta(opcode: int, payload: bytes, ctx: dict) -> None:
    if opcode == 0x002F:
        raise BiffEncryptedError("文件已启用 BIFF 密码加密保护（FILEPASS），请取消密码后另存为 .xlsx 再上传")
    if opcode == 0x0042 and len(payload) >= 2:
        ctx["encoding"] = _CODEPAGE_MAP.get(struct.unpack_from("<H", payload, 0)[0], "gb18030")
    elif opcode == 0x0022 and len(payload) >= 2:
        ctx["datemode"] = struct.unpack_from("<H", payload, 0)[0]
    elif opcode == 0x041E and len(payload) >= 4:
        fmt_id = struct.unpack_from("<H", payload, 0)[0]
        if ctx["biff_ver"] >= 0x0600 and len(payload) >= 5:
            ctx["formats"][fmt_id] = _decode_biff_unicode(payload, 2)[0]
        else:
            slen = payload[2]
            ctx["formats"][fmt_id] = payload[3 : 3 + slen].decode(ctx["encoding"], "replace")
    elif opcode == 0x00E0 and len(payload) >= 4:
        ctx["xf_formats"].append(struct.unpack_from("<H", payload, 2)[0])
    elif opcode == 0x0085 and len(payload) >= 8:
        offset = struct.unpack_from("<I", payload, 0)[0]
        if ctx["biff_ver"] >= 0x0600:
            sname = _decode_biff_unicode(payload, 6, one_byte_len=True)[0]
        else:
            nlen = payload[6]
            sname = payload[7 : 7 + nlen].decode(ctx["encoding"], "replace")
        state_name = {0: "visible", 1: "hidden", 2: "veryHidden"}.get(payload[4] & 0x03, "visible")
        ctx["sheets"].append({"name": sname, "offset": offset, "type": payload[5], "state": state_name})


def _parse_biff_globals(stream: bytes) -> dict:
    ctx: dict = {
        "encoding": "gb18030",
        "datemode": 0,
        "biff_ver": 0x0600,
        "formats": {},
        "xf_formats": [],
        "sst": [],
        "sheets": [],
    }
    sst_chunks: list[bytes] = []
    in_sst = False
    depth = 0
    for opcode, payload, _rec_off in _iter_biff_records(stream):
        if opcode in _BOF_OPCODES and len(payload) >= 4:
            depth += 1
            if depth == 1:
                ctx["biff_ver"] = struct.unpack_from("<H", payload, 0)[0]
        elif opcode == 0x000A:
            depth -= 1
            if depth <= 0:
                break
        elif depth != 1:
            continue
        elif opcode == 0x00FC:
            sst_chunks = [payload]
            in_sst = True
            continue
        elif opcode == 0x003C and in_sst:
            sst_chunks.append(payload)
            continue
        else:
            _consume_biff_global_meta(opcode, payload, ctx)
        in_sst = False
    if sst_chunks:
        ctx["sst"] = _decode_biff8_sst(sst_chunks)
    return ctx


def _set_cell(grid: dict, row: int, col: int, val: object, *, num_formats: dict | None = None, fmt: str | None = None) -> None:
    if val is None:
        return
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return
    coord = (row + 1, col + 1)
    grid[coord] = val
    if num_formats is not None and fmt:
        num_formats[coord] = fmt


def _handle_formula_record(payload: bytes, ctx: dict, state: dict) -> None:
    if len(payload) < 20:
        return
    row, col, xf = struct.unpack_from("<HHH", payload, 0)
    state["formula_count"] += 1
    state["pending_formula"] = None
    fmt = _resolve_xf_num_format(xf, ctx)
    if struct.unpack_from("<H", payload, 12)[0] != 0xFFFF:
        raw_val = struct.unpack_from("<d", payload, 6)[0]
        _set_cell(state["grid"], row, col, _format_num_cell(raw_val, xf, ctx), num_formats=state["num_formats"], fmt=fmt)
        return
    kind = payload[6]
    if kind == 0:
        state["pending_formula"] = (row, col, fmt)
    elif kind == 1:
        _set_cell(state["grid"], row, col, bool(payload[8]), num_formats=state["num_formats"], fmt=fmt)
    elif kind == 2:
        _set_cell(state["grid"], row, col, _BIFF_ERR_MAP.get(payload[8], "#VALUE!"), num_formats=state["num_formats"], fmt=fmt)
    elif kind == 3:
        _set_cell(state["grid"], row, col, "", num_formats=state["num_formats"], fmt=fmt)


def _consume_mulrk_record(payload: bytes, ctx: dict, state: dict) -> None:
    row, first_c = struct.unpack_from("<HH", payload, 0)
    grid = state["grid"]
    num_formats = state["num_formats"]
    for idx in range((len(payload) - 6) // 6):
        xf, rk = struct.unpack_from("<HI", payload, 4 + idx * 6)
        _set_cell(
            grid,
            row,
            first_c + idx,
            _format_num_cell(_decode_rk(rk), xf, ctx),
            num_formats=num_formats,
            fmt=_resolve_xf_num_format(xf, ctx),
        )


def _consume_label_record(payload: bytes, ctx: dict, state: dict) -> None:
    row, col, xf = struct.unpack_from("<HHH", payload, 0)
    if ctx["biff_ver"] >= 0x0600:
        txt = _decode_biff_unicode(payload, 6)[0]
    else:
        slen = struct.unpack_from("<H", payload, 6)[0]
        txt = payload[8 : 8 + slen].decode(ctx["encoding"], "replace")
    _set_cell(state["grid"], row, col, txt, num_formats=state["num_formats"], fmt=_resolve_xf_num_format(xf, ctx))


def _consume_sheet_cell_record(opcode: int, payload: bytes, ctx: dict, state: dict) -> None:
    grid = state["grid"]
    num_formats = state["num_formats"]
    if opcode == 0x0203 and len(payload) >= 14:
        r, c, xf, num = struct.unpack_from("<HHHd", payload, 0)
        _set_cell(grid, r, c, _format_num_cell(num, xf, ctx), num_formats=num_formats, fmt=_resolve_xf_num_format(xf, ctx))
    elif opcode == 0x027E and len(payload) >= 10:
        r, c, xf, rk = struct.unpack_from("<HHHI", payload, 0)
        _set_cell(
            grid,
            r,
            c,
            _format_num_cell(_decode_rk(rk), xf, ctx),
            num_formats=num_formats,
            fmt=_resolve_xf_num_format(xf, ctx),
        )
    elif opcode == 0x00BD and len(payload) >= 6:
        _consume_mulrk_record(payload, ctx, state)
    elif opcode == 0x00FD and len(payload) >= 10:
        r, c, xf, sst_idx = struct.unpack_from("<HHHI", payload, 0)
        if sst_idx < len(ctx["sst"]):
            _set_cell(grid, r, c, ctx["sst"][sst_idx], num_formats=num_formats, fmt=_resolve_xf_num_format(xf, ctx))
    elif opcode in (0x0204, 0x00D6) and len(payload) >= 8:
        _consume_label_record(payload, ctx, state)
    elif opcode == 0x0205 and len(payload) >= 8:
        r, c, xf, val, is_err = struct.unpack_from("<HHHBB", payload, 0)
        _set_cell(
            grid,
            r,
            c,
            _BIFF_ERR_MAP.get(val, "#VALUE!") if is_err else bool(val),
            num_formats=num_formats,
            fmt=_resolve_xf_num_format(xf, ctx),
        )


def _consume_merged_cells_payload(payload: bytes, merges: list[tuple[int, int, int, int]]) -> None:
    if len(payload) < 2:
        return
    cnt = min(struct.unpack_from("<H", payload, 0)[0], (len(payload) - 2) // 8)
    for idx in range(cnt):
        off = 2 + idx * 8
        r1, r2, c1, c2 = struct.unpack_from("<HHHH", payload, off)
        if r1 <= r2 < _MAX_MERGE_SPAN and c1 <= c2 < _MAX_MERGE_SPAN:
            merges.append((r1 + 1, r2 + 1, c1 + 1, c2 + 1))


def _flush_pending_string(ctx: dict, state: dict) -> None:
    pending = state.get("pending_string")
    if not pending:
        return
    r, c, fmt, chunks = pending
    state["pending_string"] = None
    if not chunks:
        return
    first = chunks[0]
    rest = chunks[1:]
    if ctx["biff_ver"] >= 0x0600:
        txt = _decode_biff_unicode(first, 0, continue_chunks=rest or None)[0]
    elif len(first) >= 2:
        slen = struct.unpack_from("<H", first, 0)[0]
        joined = b"".join(chunks)
        txt = joined[2 : 2 + slen].decode(ctx["encoding"], "replace")
    else:
        txt = ""
    _set_cell(state["grid"], r, c, txt, num_formats=state["num_formats"], fmt=fmt)


def _consume_sheet_extra_record(opcode: int, payload: bytes, ctx: dict, state: dict) -> None:
    if opcode == 0x003C:
        if state.get("pending_string") is not None:
            state["pending_string"][3].append(payload)
        elif state.get("last_extra_opcode") == 0x00E5:
            _consume_merged_cells_payload(payload, state["merges"])
        return

    _flush_pending_string(ctx, state)
    state["last_extra_opcode"] = opcode

    if opcode == 0x0207 and state["pending_formula"] is not None:
        r, c, fmt = state["pending_formula"]
        state["pending_formula"] = None
        state["pending_string"] = (r, c, fmt, [payload])
    elif opcode == 0x00E5:
        _consume_merged_cells_payload(payload, state["merges"])


def _parse_single_biff_sheet(stream: bytes, sheet_info: dict, ctx: dict) -> dict:
    state: dict = {
        "grid": {},
        "num_formats": {},
        "merges": [],
        "formula_count": 0,
        "pending_formula": None,
        "pending_string": None,
        "last_extra_opcode": None,
    }
    depth = 0
    for opcode, payload, rec_off in _iter_biff_records(stream, sheet_info["offset"]):
        if opcode in _BOF_OPCODES:
            depth += 1
            if depth == 1 and rec_off != sheet_info["offset"]:
                break
            continue
        if opcode == 0x000A:
            depth -= 1
            if depth <= 0:
                break
            continue
        if depth != 1:
            continue
        if opcode == 0x0006:
            _flush_pending_string(ctx, state)
            state["last_extra_opcode"] = None
            _handle_formula_record(payload, ctx, state)
        elif opcode in (0x0203, 0x027E, 0x00BD, 0x00FD, 0x0204, 0x00D6, 0x0205):
            _flush_pending_string(ctx, state)
            state["pending_formula"] = None
            state["last_extra_opcode"] = None
            _consume_sheet_cell_record(opcode, payload, ctx, state)
        else:
            _consume_sheet_extra_record(opcode, payload, ctx, state)

    _flush_pending_string(ctx, state)

    data_max_r = max((r for (r, _c) in state["grid"]), default=0)
    data_max_c = max((c for (_r, c) in state["grid"]), default=0)
    max_r = max(data_max_r, max((r2 for (_r1, r2, _c1, _c2) in state["merges"]), default=0))
    max_c = max(data_max_c, max((c2 for (_r1, _r2, _c1, c2) in state["merges"]), default=0))
    return {
        "name": sheet_info["name"],
        "sheet_state": sheet_info.get("state", "visible"),
        "grid": state["grid"],
        "num_formats": state["num_formats"],
        "max_row": max_r,
        "max_col": max_c,
        "data_max_row": data_max_r,
        "data_max_col": data_max_c,
        "merges": state["merges"],
        "formula_count": state["formula_count"],
    }


def _is_biff_stream(data: bytes) -> bool:
    if len(data) < 8:
        return False
    opcode, length = struct.unpack_from("<HH", data, 0)
    return opcode in _BOF_OPCODES and 4 <= length <= len(data) - 4


def _is_valid_ooxml_zip_bytes(payload: bytes) -> bool:
    if not payload.startswith((b"PK\x03\x04", b"PK\x05\x06")):
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(payload), "r") as zf:
            norm_names = {n.replace("\\", "/").lstrip("./").lower() for n in zf.namelist()}
        return "[content_types].xml" in norm_names and ("xl/workbook.xml" in norm_names or "workbook.xml" in norm_names)
    except (OSError, zipfile.BadZipFile, ValueError):
        return False


def _try_decode_at_offset(payload: bytes, offset: int) -> tuple[str, list[dict] | bytes] | None:
    sliced = payload[offset:] if offset else payload
    if sliced[:2] in _ZLIB_HEADERS:
        try:
            sliced = zlib.decompress(sliced)
        except zlib.error:
            return None
    if _is_valid_ooxml_zip_bytes(sliced):
        return "cfb-ooxml", sliced
    parsed = parse_biff_workbook(sliced)
    if parsed is not None:
        return "biff-stdlib", parsed
    return None


def _decode_cfb_stream_payload(payload: bytes) -> tuple[str, list[dict] | bytes] | None:
    direct = _try_decode_at_offset(payload, 0)
    if direct is not None:
        return direct
    # Scan up to _MAX_PREFIX_SCAN bytes for WPS proprietary stream headers preceding a ZIP or zlib payload.
    scan_window = payload[: min(len(payload), _MAX_PREFIX_SCAN)]
    pk_off = scan_window.find(b"PK\x03\x04", 1)
    if pk_off > 0:
        res = _try_decode_at_offset(payload, pk_off)
        if res is not None:
            return res
    for zhdr in _ZLIB_HEADERS:
        z_off = scan_window.find(zhdr, 1)
        while 0 < z_off < _MAX_PREFIX_SCAN:
            res = _try_decode_at_offset(payload, z_off)
            if res is not None:
                return res
            z_off = scan_window.find(zhdr, z_off + 1)
    return None


def parse_biff_workbook(stream: bytes) -> list[dict] | None:
    """Parse a BIFF8/BIFF5 workbook stream into sparse sheet dictionaries."""
    if not _is_biff_stream(stream):
        return None
    ctx = _parse_biff_globals(stream)
    if not ctx["sheets"]:
        return None
    sheets: list[dict] = []
    for sheet_info in ctx["sheets"]:
        if sheet_info["type"] != 0:
            continue
        sheets.append(_parse_single_biff_sheet(stream, sheet_info, ctx))
    return sheets or None


def read_cfb_biff_auto(raw: bytes) -> tuple[str, list[dict] | bytes] | None:
    """Extract CFB streams and decode embedded BIFF8/BIFF5 or validated zlib-OOXML payloads."""
    streams = extract_cfb_streams(raw)
    if not streams:
        return None
    lower_map = {k.lower(): k for k in streams}
    priority_keys = ("workbook", "workbooks", "book", "etworkbook", "etstream")
    seen_keys: set[str] = set()
    for key in priority_keys:
        orig_name = lower_map.get(key)
        if orig_name is None:
            continue
        seen_keys.add(key)
        decoded = _decode_cfb_stream_payload(streams[orig_name])
        if decoded is not None:
            return decoded
    for key, orig_name in lower_map.items():
        if key in seen_keys or key.lstrip("\x01\x05") in _CFB_META_STREAMS:
            continue
        decoded = _decode_cfb_stream_payload(streams[orig_name])
        if decoded is not None:
            return decoded
    return None
