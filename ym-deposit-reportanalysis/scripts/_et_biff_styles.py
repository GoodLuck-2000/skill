"""Decode BIFF8 Font, Palette, XF (with parent inheritance), XFExt RGB, Row/ColInfo, and merges into openpyxl."""

from __future__ import annotations

import struct

# Standard MS-XLS BIFF8 default color palette (indices 8..63; 0..7 mirror 8..15).
_BIFF8_DEFAULT_COLORS: dict[int, str] = {
    0: "000000", 1: "FFFFFF", 2: "FF0000", 3: "00FF00",
    4: "0000FF", 5: "FFFF00", 6: "FF00FF", 7: "00FFFF",
    8: "000000", 9: "FFFFFF", 10: "FF0000", 11: "00FF00",
    12: "0000FF", 13: "FFFF00", 14: "FF00FF", 15: "00FFFF",
    16: "800000", 17: "008000", 18: "000080", 19: "808000",
    20: "800080", 21: "008080", 22: "C0C0C0", 23: "808080",
    24: "9999FF", 25: "993366", 26: "FFFFCC", 27: "CCFFFF",
    28: "660066", 29: "FF8080", 30: "0066CC", 31: "CCCCFF",
    32: "000080", 33: "FF00FF", 34: "FFFF00", 35: "00FFFF",
    36: "800080", 37: "800000", 38: "008080", 39: "0000FF",
    40: "00CCFF", 41: "CCFFFF", 42: "CCFFCC", 43: "FFFF99",
    44: "99CCFF", 45: "FF99CC", 46: "CC99FF", 47: "FFCC99",
    48: "3366FF", 49: "33CCCC", 50: "99CC00", 51: "FFCC00",
    52: "FF9900", 53: "FF6600", 54: "666699", 55: "969696",
    56: "003366", 57: "339966", 58: "003300", 59: "333300",
    60: "993300", 61: "993366", 62: "333399", 63: "333333",
}

_HORIZ_ALIGN: dict[int, str | None] = {
    0: None,
    1: "left",
    2: "center",
    3: "right",
    4: "fill",
    5: "justify",
    6: "centerContinuous",
    7: "distributed",
}

_VERT_ALIGN: dict[int, str] = {
    0: "top",
    1: "center",
    2: "bottom",
    3: "justify",
    4: "distributed",
}

_BORDER_STYLES: dict[int, str | None] = {
    0: None,
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "mediumDashDot",
    11: "dashDotDot",
    12: "mediumDashDotDot",
    13: "slantDashDot",
}

_FILL_PATTERNS: dict[int, str | None] = {
    0: None,
    1: "solid",
    2: "mediumGray",
    3: "darkGray",
    4: "lightGray",
    5: "darkHorizontal",
    6: "darkVertical",
    7: "darkDown",
    8: "darkUp",
    9: "darkGrid",
    10: "darkTrellis",
    11: "lightHorizontal",
    12: "lightVertical",
    13: "lightDown",
    14: "lightUp",
    15: "lightGrid",
    16: "lightTrellis",
    17: "gray125",
    18: "gray0625",
}

_UNDERLINE_MAP: dict[int, str | None] = {
    0: None,
    1: "single",
    2: "double",
    0x21: "singleAccounting",
    0x22: "doubleAccounting",
}

_BUILTIN_NUM_FORMATS: dict[int, str] = {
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
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "yyyy-mm-dd h:mm",
    37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    49: "@",
}

# Standard Office 2007+ theme colors fallback (lt1, dk1, lt2, dk2, accent1..6) for XFExt xclrType==3.
_DEFAULT_OFFICE_THEME: dict[int, tuple[int, int, int]] = {
    0: (255, 255, 255),  # lt1 / bg1
    1: (0, 0, 0),        # dk1 / tx1
    2: (238, 236, 225),  # lt2 / bg2
    3: (31, 73, 125),    # dk2 / tx2
    4: (79, 129, 189),   # accent1
    5: (192, 80, 77),    # accent2
    6: (155, 187, 89),   # accent3
    7: (128, 100, 162),  # accent4
    8: (75, 172, 198),   # accent5
    9: (247, 150, 70),   # accent6
}


def _apply_tint(rgb: tuple[int, int, int], tint: float) -> str:
    r, g, b = rgb
    if tint < 0:
        factor = 1.0 + tint
        r, g, b = int(round(r * factor)), int(round(g * factor)), int(round(b * factor))
    elif tint > 0:
        r = int(round(r + (255 - r) * tint))
        g = int(round(g + (255 - g) * tint))
        b = int(round(b + (255 - b) * tint))
    r = max(0, min(255, r))
    g = max(0, min(255, g))
    b = max(0, min(255, b))
    return f"{r:02X}{g:02X}{b:02X}"


def _resolve_color(icv: int, palette: dict[int, str], *, is_bg: bool = False) -> str | None:
    if icv in (0x40, 0x41, 0x7FFF) or icv >= 64:
        return None
    if is_bg and icv == 65:
        return None
    return palette.get(icv)


def _decode_palette(metadata: list[dict]) -> dict[int, str]:
    palette = dict(_BIFF8_DEFAULT_COLORS)
    for item in metadata:
        if not isinstance(item, dict) or item.get("name") != "Palette":
            continue
        raw_hex = item.get("payload_hex")
        if not isinstance(raw_hex, str) or len(raw_hex) < 4:
            continue
        try:
            raw = bytes.fromhex(raw_hex)
        except ValueError:
            continue
        if len(raw) < 2:
            continue
        count = struct.unpack_from("<H", raw, 0)[0]
        for idx in range(min(count, (len(raw) - 2) // 4)):
            r, g, b = raw[2 + idx * 4 : 2 + idx * 4 + 3]
            palette[8 + idx] = f"{r:02X}{g:02X}{b:02X}"
    return palette


def _decode_fonts(metadata: list[dict], palette: dict[int, str]) -> list[dict]:
    fonts: list[dict] = []
    for item in metadata:
        if not isinstance(item, dict) or item.get("name") != "Font":
            continue
        raw_hex = item.get("payload_hex")
        if not isinstance(raw_hex, str) or len(raw_hex) < 32:
            continue
        try:
            raw = bytes.fromhex(raw_hex)
        except ValueError:
            continue
        if len(raw) < 16:
            continue
        dy_height, grbit, icv, bls, _sss, uls = struct.unpack_from("<HHHHHB", raw, 0)
        cch = raw[14]
        flags = raw[15]
        name = "宋体"
        if cch > 0:
            if flags & 1:
                end = min(len(raw), 16 + cch * 2)
                name = raw[16:end].decode("utf-16-le", errors="ignore").strip() or "宋体"
            else:
                end = min(len(raw), 16 + cch)
                name = raw[16:end].decode("latin1", errors="ignore").strip() or "宋体"
        size_pt = round(dy_height / 20.0, 1) if 20 <= dy_height <= 8192 else 10.0
        fonts.append({
            "name": name,
            "size": size_pt,
            "bold": bls >= 600,
            "italic": bool(grbit & 0x0002),
            "strike": bool(grbit & 0x0008),
            "underline": _UNDERLINE_MAP.get(uls),
            "color": _resolve_color(icv, palette),
        })
    return fonts


def _lookup_font(font_idx: int, fonts: list[dict]) -> dict | None:
    if not fonts:
        return None
    # MS-XLS BIFF8 quirk: font index 4 does not exist; indices >= 5 shift down by 1.
    real_idx = font_idx - 1 if font_idx >= 5 else font_idx
    if 0 <= real_idx < len(fonts):
        return dict(fonts[real_idx])
    return dict(fonts[0])


def _decode_full_color_ext(payload: bytes, palette: dict[int, str]) -> str | None:
    """Decode MS-XLS FullColorExt (16 bytes) used inside XFExt (0x087D)."""
    if len(payload) < 12:
        return None
    xclr_type = struct.unpack_from("<H", payload, 0)[0]
    tint_raw = struct.unpack_from("<h", payload, 2)[0]
    tint = max(-1.0, min(1.0, tint_raw / 32767.0)) if tint_raw else 0.0
    if xclr_type == 1:  # indexed palette color
        icv = struct.unpack_from("<I", payload, 4)[0]
        return _resolve_color(icv, palette)
    if xclr_type == 2:  # 24-bit RGB (R, G, B, A)
        r, g, b = payload[4], payload[5], payload[6]
        return _apply_tint((r, g, b), tint) if tint else f"{r:02X}{g:02X}{b:02X}"
    if xclr_type == 3:  # theme color index
        theme_idx = struct.unpack_from("<I", payload, 4)[0]
        base = _DEFAULT_OFFICE_THEME.get(theme_idx)
        return _apply_tint(base, tint) if base else None
    return None


def _apply_xfext_records(decoded: dict[int, dict], metadata: list[dict], palette: dict[int, str]) -> None:
    """Overlay modern WPS/Excel 2007+ XFExt (0x087D) RGB/theme colors onto decoded XF entries."""
    for item in metadata:
        if not isinstance(item, dict) or item.get("name") != "XFExt":
            continue
        raw_hex = item.get("payload_hex")
        if not isinstance(raw_hex, str) or len(raw_hex) < 40:
            continue
        try:
            raw = bytes.fromhex(raw_hex)
        except ValueError:
            continue
        if len(raw) < 20:
            continue
        ixfe = struct.unpack_from("<H", raw, 14)[0]
        cexts = struct.unpack_from("<H", raw, 18)[0]
        target = decoded.get(ixfe)
        if target is None:
            continue
        pos = 20
        for _ in range(cexts):
            if pos + 4 > len(raw):
                break
            ext_type, cb = struct.unpack_from("<HH", raw, pos)
            if cb < 4 or pos + cb > len(raw):
                break
            prop = raw[pos + 4 : pos + cb]
            pos += cb
            if ext_type == 4:  # foreground fill color
                col = _decode_full_color_ext(prop, palette)
                if col:
                    pat, _fg, bg = target["fill"]
                    target["fill"] = (pat or "solid", col, bg)
            elif ext_type == 5:  # background fill color
                col = _decode_full_color_ext(prop, palette)
                if col:
                    pat, fg, _bg = target["fill"]
                    target["fill"] = (pat, fg, col)
            elif ext_type in (7, 8, 9, 10):  # top, bottom, left, right border color
                col = _decode_full_color_ext(prop, palette)
                side_name = {7: "top", 8: "bottom", 9: "left", 10: "right"}[ext_type]
                if col:
                    st, _old_c = target["border"][side_name]
                    if st:
                        target["border"][side_name] = (st, col)
            elif ext_type == 13:  # font text color
                col = _decode_full_color_ext(prop, palette)
                if col and target.get("font") is not None:
                    target["font"] = dict(target["font"], color=col)
            elif ext_type == 15 and len(prop) >= 2:  # indent
                indent = struct.unpack_from("<H", prop, 0)[0]
                if indent <= 250:
                    target["alignment"] = dict(target["alignment"], indent=indent)


def _resolve_xf_inheritance(raw_entries: dict[int, dict]) -> dict[int, dict]:
    """Resolve BIFF8 Cell XF parent-style inheritance (ixfParent + fAtr* flags in byte 9)."""
    resolved: dict[int, dict] = {}

    def _get(xf_idx: int, visiting: set[int]) -> dict | None:
        if xf_idx in resolved:
            return resolved[xf_idx]
        cur = raw_entries.get(xf_idx)
        if cur is None:
            return None
        if cur["is_style"] or cur["parent_xf"] == xf_idx or cur["parent_xf"] in visiting:
            out = {
                "font": dict(cur["font"]) if cur["font"] else None,
                "num_format": cur["num_format"],
                "alignment": dict(cur["alignment"]),
                "border": dict(cur["border"]),
                "fill": cur["fill"],
            }
            resolved[xf_idx] = out
            return out

        visiting.add(xf_idx)
        parent = _get(cur["parent_xf"], visiting)
        visiting.discard(xf_idx)

        used = cur["used_attr"]
        al = cur["alignment"]
        has_child_fmt = cur.get("ifmt", 0) != 0
        has_child_font = cur.get("ifnt", 0) != 0
        has_child_align = bool(
            al.get("horizontal")
            or al.get("wrap_text")
            or al.get("indent")
            or al.get("shrink_to_fit")
            or al.get("text_rotation")
        )
        has_child_border = any(side[0] is not None for side in cur["border"].values())
        has_child_fill = cur["fill"][0] is not None

        out = {
            "num_format": cur["num_format"] if (not parent or (used & 0x04) or has_child_fmt) else parent["num_format"],
            "font": (dict(cur["font"]) if cur["font"] else None) if (not parent or (used & 0x08) or has_child_font) else (dict(parent["font"]) if parent["font"] else None),
            "alignment": dict(cur["alignment"]) if (not parent or (used & 0x10) or has_child_align) else dict(parent["alignment"]),
            "border": dict(cur["border"]) if (not parent or (used & 0x20) or has_child_border) else dict(parent["border"]),
            "fill": cur["fill"] if (not parent or (used & 0x40) or has_child_fill) else parent["fill"],
        }
        resolved[xf_idx] = out
        return out

    for idx in raw_entries:
        _get(idx, set())
    return resolved


def decode_biff8_style_table(result: dict) -> dict[int, dict]:
    """Decode BIFF8 XF (with parent inheritance), XFExt RGB, Font, and Palette records from et_engine."""
    raw_styles = result.get("styles")
    if not isinstance(raw_styles, list) or not raw_styles:
        return {}
    raw_meta = result.get("uninterpreted_metadata") or result.get("metadata")
    metadata = raw_meta if isinstance(raw_meta, list) else []
    custom_fmts = result.get("custom_number_formats") if isinstance(result.get("custom_number_formats"), dict) else {}
    palette = _decode_palette(metadata)
    fonts = _decode_fonts(metadata, palette)
    raw_entries: dict[int, dict] = {}

    for entry in raw_styles:
        if not isinstance(entry, dict):
            continue
        xf_idx = entry.get("xf_index")
        raw_hex = entry.get("raw_hex")
        if not isinstance(xf_idx, int) or not isinstance(raw_hex, str) or len(raw_hex) < 40:
            continue
        try:
            raw = bytes.fromhex(raw_hex)
        except ValueError:
            continue
        if len(raw) < 20:
            continue

        ifnt, ifmt, prot = struct.unpack_from("<HHH", raw, 0)
        is_style = bool(prot & 0x0004)
        parent_xf = (prot >> 4) & 0x0FFF
        align1 = raw[6]
        trot = raw[7]
        align2 = raw[8]
        used_attr = raw[9]
        border1, border2 = struct.unpack_from("<HH", raw, 10)
        border3_fill = struct.unpack_from("<I", raw, 14)[0]
        fill_colors = struct.unpack_from("<H", raw, 18)[0]

        horiz = _HORIZ_ALIGN.get(align1 & 0x07)
        wrap_text = bool(align1 & 0x08)
        vert = _VERT_ALIGN.get((align1 >> 4) & 0x07, "center")
        indent = align2 & 0x0F
        shrink_to_fit = bool(align2 & 0x10)
        rotation = trot if (0 <= trot <= 180 or trot == 255) else 0

        b_left_st = _BORDER_STYLES.get(border1 & 0x0F)
        b_right_st = _BORDER_STYLES.get((border1 >> 4) & 0x0F)
        b_top_st = _BORDER_STYLES.get((border1 >> 8) & 0x0F)
        b_bottom_st = _BORDER_STYLES.get((border1 >> 12) & 0x0F)

        b_left_col = _resolve_color(border2 & 0x7F, palette) if b_left_st else None
        b_right_col = _resolve_color((border2 >> 7) & 0x7F, palette) if b_right_st else None
        b_top_col = _resolve_color(border3_fill & 0x7F, palette) if b_top_st else None
        b_bottom_col = _resolve_color((border3_fill >> 7) & 0x7F, palette) if b_bottom_st else None

        fls = (border3_fill >> 26) & 0x3F
        fill_pat = _FILL_PATTERNS.get(fls)
        fg_col = _resolve_color(fill_colors & 0x7F, palette, is_bg=True) if fill_pat else None
        bg_col = _resolve_color((fill_colors >> 7) & 0x7F, palette, is_bg=True) if fill_pat else None

        num_fmt = entry.get("custom_format_raw") or custom_fmts.get(str(ifmt))
        if not (isinstance(num_fmt, str) and num_fmt.strip()):
            num_fmt = _BUILTIN_NUM_FORMATS.get(ifmt)

        raw_entries[xf_idx] = {
            "is_style": is_style,
            "parent_xf": parent_xf,
            "used_attr": used_attr,
            "ifnt": ifnt,
            "ifmt": ifmt,
            "font": _lookup_font(ifnt, fonts),
            "num_format": num_fmt,
            "alignment": {
                "horizontal": horiz,
                "vertical": vert,
                "wrap_text": wrap_text,
                "indent": indent,
                "shrink_to_fit": shrink_to_fit,
                "text_rotation": rotation,
            },
            "border": {
                "left": (b_left_st, b_left_col),
                "right": (b_right_st, b_right_col),
                "top": (b_top_st, b_top_col),
                "bottom": (b_bottom_st, b_bottom_col),
            },
            "fill": (fill_pat, fg_col, bg_col),
        }

    decoded = _resolve_xf_inheritance(raw_entries)
    _apply_xfext_records(decoded, metadata, palette)
    return decoded


def extract_sheet_default_dims(result: dict, sheet_name: str) -> tuple[float | None, float | None]:
    """Extract DefaultRowHeight (0x0225) and DefColWidth (0x0055) for a worksheet."""
    raw_meta = result.get("uninterpreted_metadata") or result.get("metadata")
    if not isinstance(raw_meta, list):
        return None, None
    def_row_h: float | None = None
    def_col_w: float | None = None
    for item in raw_meta:
        if not isinstance(item, dict) or item.get("scope") != sheet_name:
            continue
        name = item.get("name")
        raw_hex = item.get("payload_hex")
        if not isinstance(raw_hex, str) or len(raw_hex) < 4:
            continue
        try:
            raw = bytes.fromhex(raw_hex)
        except ValueError:
            continue
        if name == "DefaultRowHeight" and len(raw) >= 4:
            twips = struct.unpack_from("<H", raw, 2)[0]
            if 20 <= twips <= 8192:
                def_row_h = round(twips / 20.0, 2)
        elif name == "DefColWidth" and len(raw) >= 2:
            chars = struct.unpack_from("<H", raw, 0)[0]
            if 1 <= chars <= 255:
                def_col_w = float(chars)
    return def_row_h, def_col_w


def extract_sheet_dimensions(
    sheet_obj: dict,
) -> tuple[
    dict[int, tuple[float | None, bool]],
    dict[int, tuple[float | None, bool]],
    dict[int, int],
    dict[int, int],
]:
    """Extract 1-based row heights/hidden, col widths/hidden, and row/col default XF indices."""
    vis = sheet_obj.get("visibility")
    if not isinstance(vis, dict):
        return {}, {}, {}, {}

    row_dims: dict[int, tuple[float | None, bool]] = {}
    row_xfs: dict[int, int] = {}
    for item in vis.get("rows") or ():
        if not isinstance(item, dict):
            continue
        r0 = item.get("row_zero_based")
        if not isinstance(r0, int) or r0 < 0:
            continue
        h_pt = None
        raw_h = item.get("height_pt")
        if raw_h is not None:
            try:
                val = float(raw_h)
                if 2.0 <= val <= 409.5:
                    h_pt = round(val, 2)
            except (ValueError, TypeError):
                pass
        hidden = bool(item.get("hidden_saved"))
        if h_pt is not None or hidden:
            row_dims[r0 + 1] = (h_pt, hidden)
        r_xf = item.get("default_xf")
        if isinstance(r_xf, int) and r_xf > 0:
            row_xfs[r0 + 1] = r_xf

    col_dims: dict[int, tuple[float | None, bool]] = {}
    col_xfs: dict[int, int] = {}
    for item in vis.get("columns") or ():
        if not isinstance(item, dict):
            continue
        c1 = item.get("first_zero_based")
        c2 = item.get("actual_last_zero_based")
        if c2 is None:
            c2 = item.get("last_zero_based")
        if not isinstance(c1, int) or not isinstance(c2, int) or c1 < 0 or c2 < c1:
            continue
        w_chars = None
        raw_w = item.get("width_chars")
        if raw_w is not None:
            try:
                val = float(raw_w)
                if 0.0 < val <= 255.0:
                    w_chars = round(val + 0.72, 2)
            except (ValueError, TypeError):
                pass
        hidden = bool(item.get("hidden_saved"))
        c_xf = item.get("default_xf")
        for c_idx in range(c1 + 1, min(c2 + 1, 256) + 1):
            if w_chars is not None or hidden:
                col_dims[c_idx] = (w_chars, hidden)
            if isinstance(c_xf, int) and c_xf > 0:
                col_xfs[c_idx] = c_xf

    return row_dims, col_dims, row_xfs, col_xfs


def _propagate_merged_borders(ws, merges: list[tuple[int, int, int, int]]) -> None:
    """Ensure merged regions preserve complete outer perimeter borders in openpyxl."""
    from openpyxl.styles import Border  # pylint: disable=import-outside-toplevel

    for r1, r2, c1, c2 in merges:
        if r1 == r2 and c1 == c2:
            continue
        anchor = ws.cell(row=r1, column=c1)
        ab = anchor.border
        if not ab:
            continue
        # Check if outer edges already have borders; if missing, inherit from anchor's corresponding side.
        top_side = ab.top if ab.top and ab.top.style else None
        bottom_side = ab.bottom if ab.bottom and ab.bottom.style else None
        left_side = ab.left if ab.left and ab.left.style else None
        right_side = ab.right if ab.right and ab.right.style else None
        if not any((top_side, bottom_side, left_side, right_side)):
            continue
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if r == r1 and c == c1:
                    continue
                if r not in (r1, r2) and c not in (c1, c2):
                    continue
                cell = ws.cell(row=r, column=c)
                cb = cell.border
                new_t = (cb.top if cb and cb.top and cb.top.style else top_side) if r == r1 else (cb.top if cb else None)
                new_b = (cb.bottom if cb and cb.bottom and cb.bottom.style else bottom_side) if r == r2 else (cb.bottom if cb else None)
                new_l = (cb.left if cb and cb.left and cb.left.style else left_side) if c == c1 else (cb.left if cb else None)
                new_r = (cb.right if cb and cb.right and cb.right.style else right_side) if c == c2 else (cb.right if cb else None)
                cell.border = Border(left=new_l, right=new_r, top=new_t, bottom=new_b)


def apply_biff8_styles_to_worksheet(ws, sheet: dict, *, data_max_r: int, data_max_c: int) -> bool:
    """Apply decoded BIFF8 cell/row/col styles, dimensions, and merged borders to an openpyxl worksheet."""
    style_table: dict[int, dict] = sheet.get("biff_style_table") or {}
    cell_xfs: dict[tuple[int, int], int] = sheet.get("cell_xfs") or {}
    row_dims: dict[int, tuple[float | None, bool]] = sheet.get("row_dims") or {}
    col_dims: dict[int, tuple[float | None, bool]] = sheet.get("col_dims") or {}
    row_xfs: dict[int, int] = sheet.get("row_xfs") or {}
    col_xfs: dict[int, int] = sheet.get("col_xfs") or {}
    def_row_h: float | None = sheet.get("default_row_height")
    def_col_w: float | None = sheet.get("default_col_width")

    if not style_table and not row_dims and not col_dims:
        return False

    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # pylint: disable=import-outside-toplevel
    from openpyxl.utils import get_column_letter  # pylint: disable=import-outside-toplevel

    cached_xf: dict[int, tuple | None] = {}

    def _get_openpyxl_style(xf_idx: int):
        if xf_idx in cached_xf:
            return cached_xf[xf_idx]
        spec = style_table.get(xf_idx)
        if not spec:
            cached_xf[xf_idx] = None
            return None

        fspec = spec.get("font")
        font_obj = None
        if fspec:
            font_kw = {
                "name": fspec["name"],
                "size": fspec["size"],
                "bold": fspec["bold"],
                "italic": fspec["italic"],
                "strike": fspec["strike"],
            }
            if fspec.get("underline"):
                font_kw["underline"] = fspec["underline"]
            if fspec.get("color"):
                font_kw["color"] = fspec["color"]
            font_obj = Font(**font_kw)

        aspec = spec["alignment"]
        align_obj = Alignment(
            horizontal=aspec["horizontal"],
            vertical=aspec["vertical"],
            wrap_text=aspec["wrap_text"],
            indent=aspec["indent"],
            shrink_to_fit=aspec["shrink_to_fit"],
            text_rotation=aspec["text_rotation"],
        )

        bspec = spec["border"]
        side_map = {}
        for side_name in ("left", "right", "top", "bottom"):
            st, col = bspec[side_name]
            if st:
                side_map[side_name] = Side(style=st, color=col) if col else Side(style=st)
        border_obj = Border(**side_map) if side_map else None

        fill_pat, fg_col, bg_col = spec["fill"]
        fill_obj = None
        if fill_pat and fg_col:
            fill_obj = PatternFill(fill_type=fill_pat, start_color=fg_col, end_color=bg_col or fg_col)

        num_fmt = spec.get("num_format")
        bundle = (font_obj, align_obj, border_obj, fill_obj, num_fmt)
        cached_xf[xf_idx] = bundle
        return bundle

    def _apply_bundle(cell, bundle) -> None:
        font_obj, align_obj, border_obj, fill_obj, num_fmt = bundle
        if font_obj is not None:
            cell.font = font_obj
        if align_obj is not None:
            cell.alignment = align_obj
        if border_obj is not None:
            cell.border = border_obj
        if fill_obj is not None:
            cell.fill = fill_obj
        if num_fmt and (not cell.number_format or cell.number_format == "General"):
            cell.number_format = num_fmt

    max_styled_cells = 40000
    styled_count = 0

    # 1. Apply explicit per-cell XF styles (populated cells + BLANK/MULBLANK template cells)
    if style_table and cell_xfs:
        for (r_idx, c_idx), xf_idx in cell_xfs.items():
            if styled_count >= max_styled_cells:
                break
            bundle = _get_openpyxl_style(xf_idx)
            if bundle is not None:
                _apply_bundle(ws.cell(row=r_idx, column=c_idx), bundle)
                styled_count += 1

    # 2. Apply row-level & column-level default XF to unstyled cells inside the active table bounds
    eff_max_r = max(data_max_r, max((r for r, _ in cell_xfs), default=0))
    eff_max_c = max(data_max_c, max((c for _, c in cell_xfs), default=0))
    if style_table and (row_xfs or col_xfs) and 0 < eff_max_r <= 1000 and 0 < eff_max_c <= 80:
        for r_idx in range(1, eff_max_r + 1):
            r_xf = row_xfs.get(r_idx)
            for c_idx in range(1, eff_max_c + 1):
                if styled_count >= max_styled_cells:
                    break
                if (r_idx, c_idx) in cell_xfs:
                    continue
                xf_idx = r_xf if r_xf is not None else col_xfs.get(c_idx)
                if xf_idx is None:
                    continue
                bundle = _get_openpyxl_style(xf_idx)
                if bundle is not None:
                    _apply_bundle(ws.cell(row=r_idx, column=c_idx), bundle)
                    styled_count += 1

    # 3. Propagate outer borders cleanly around merged ranges
    merges = sheet.get("merges") or []
    if merges:
        r_cap = max(eff_max_r + 200, 500)
        c_cap = max(eff_max_c + 50, 200)
        valid_merges = [
            (r1, r2, c1, c2)
            for r1, r2, c1, c2 in merges
            if 1 <= r1 <= r2 <= r_cap and 1 <= c1 <= c2 <= c_cap
        ]
        _propagate_merged_borders(ws, valid_merges)

    # 4. Apply worksheet defaults + exact BIFF8 row heights & column widths
    if def_row_h is not None:
        ws.sheet_format.defaultRowHeight = def_row_h
    if def_col_w is not None:
        ws.sheet_format.defaultColWidth = def_col_w

    for r_idx, (h_pt, hidden) in row_dims.items():
        rdim = ws.row_dimensions[r_idx]
        if h_pt is not None:
            rdim.height = h_pt
        if hidden:
            rdim.hidden = True

    for c_idx, (w_chars, hidden) in col_dims.items():
        col_letter = get_column_letter(c_idx)
        cdim = ws.column_dimensions[col_letter]
        if w_chars is not None:
            cdim.width = w_chars
        if hidden:
            cdim.hidden = True

    # Auto-fit only columns that had NO explicit ColInfo width so text never collapses
    if eff_max_r > 0 and eff_max_c > 0:
        sample_rows = min(eff_max_r, 200)
        for c_idx in range(1, min(eff_max_c, 60) + 1):
            if c_idx in col_dims and col_dims[c_idx][0] is not None:
                continue
            best = def_col_w or 10.0
            for r_idx in range(1, sample_rows + 1):
                val = ws.cell(row=r_idx, column=c_idx).value
                if val is None:
                    continue
                s = str(val).split("\n")[0]
                disp_len = sum(2.0 if ord(ch) > 127 else 1.05 for ch in s)
                best = max(best, disp_len + 3.0)
            ws.column_dimensions[get_column_letter(c_idx)].width = round(min(best, 42.0), 2)

    return True
