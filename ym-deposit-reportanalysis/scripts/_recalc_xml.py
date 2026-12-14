"""Low-level OOXML spreadsheet scanning and calculated-value splicing helpers."""

import contextlib
import copy
from dataclasses import dataclass
import html
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import tempfile
from xml.etree.ElementTree import fromstring as _stdlib_fromstring
from xml.parsers import expat
import zipfile

try:
    from defusedxml.ElementTree import fromstring as _defused_fromstring
except ImportError:
    _defused_fromstring = None

EXCEL_ERRORS = ["#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NULL!", "#NUM!", "#N/A"]

MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_CELL_REF_RE = re.compile(r"([A-Z]{1,3})([0-9]+)")
MAX_MERGE_CHECKS = 1_000_000
MAX_ARRAY_CELLS = 1_000_000
_MERGE_RE = re.compile(rb'<(?:\w+:)?mergeCell\b[^>]*\bref="([^"]*)"')

_ATTRS = rb"""((?:[^>"']|"[^"]*"|'[^']*')*?)"""
_ROW_OR_CELL_RE = re.compile(
    rb"<((?:\w+:)?)(?:row(?=[\s/>])" + _ATTRS + rb"/?>"
    rb"|c(?=[\s/>])" + _ATTRS + rb"(?:/>|>(.*?)</\1c\s*>))",
    re.S,
)
_F_RE = re.compile(rb"<(?:\w+:)?f(?=[\s/>])" + _ATTRS + rb"(?:/>|>(.*?)</(?:\w+:)?f\s*>)", re.S)
_V_RE = re.compile(rb"<(?:\w+:)?v(?=[\s/>])[^>]*?(?:/>|>(.*?)</(?:\w+:)?v\s*>)", re.S)
_T_OR_VM_RE = re.compile(rb"""\s(?:t|vm)\s*=\s*(?:"[^"]*"|'[^']*')""")
_EXT_LST_RE = re.compile(rb"<(?:\w+:)?extLst\b.*</(?:\w+:)?extLst\s*>", re.S)
_NAME_ERROR = (b"e", b"#NAME?")
_STRING_RE = re.compile(r'"[^"]*"')
_QUOTED_RE = re.compile(r""""[^"]*"|'[^']*'|\[[^\[\]]*\]""")
_CALL_RE = re.compile(r"(?<![\w.])([A-Za-z_][\w.]*)\(")
_DELIMS = r"\s+\-*/^&=<>(),;:!%{}#@~|"
_WORD_RE = re.compile(rf"(?<![^{_DELIMS}])[^{_DELIMS}]+(?![^{_DELIMS}]|[(!])")
_EXTERNAL_REF_RE = re.compile(r"""(?<![\w"\[])'?\[[1-9]\d*\][^!"\[\]]*'?!""")
_PREFIX_RE = re.compile(r"^(?:_xlfn\.|_xlws\.)+", re.I)
UNBALANCED = "unbalanced brackets"
TOO_LONG = "sheet name over 31 characters"
_STORED_BARE = frozenset(
    "CUBEVALUE CUBEMEMBER CUBESET CUBESETCOUNT CUBERANKEDMEMBER CUBEKPIMEMBER CUBEMEMBERPROPERTY "
    "RTD CALL DBCS PHONETIC REGISTER.ID SQL.REQUEST USDOLLAR BAHTTEXT ECMA.CEILING".split()
)
LIBREOFFICE_LACKS = _STORED_BARE | frozenset(
    "XLOOKUP XMATCH SORT SORTBY FILTER UNIQUE SEQUENCE RANDARRAY LET LAMBDA MAP REDUCE SCAN "
    "MAKEARRAY BYROW BYCOL ISOMITTED TEXTBEFORE TEXTAFTER TEXTSPLIT VSTACK HSTACK TOROW TOCOL "
    "WRAPROWS WRAPCOLS TAKE DROP CHOOSEROWS CHOOSECOLS EXPAND VALUETOTEXT ARRAYTOTEXT REGEXTEST "
    "REGEXEXTRACT REGEXREPLACE PERCENTOF GROUPBY PIVOTBY TRIMRANGE IMAGE STOCKHISTORY FIELDVALUE "
    "PY COPILOT TRANSLATE DETECTLANGUAGE ANCHORARRAY SINGLE BINOM.DIST.RANGE IMCOSH IMCOT IMCSC "
    "IMCSCH IMSEC IMSECH IMSINH IMTAN QUERYSTRING".split()
)


def error_in(text):
    """Return the first Excel error token contained in text, if any."""
    if "#" in text:
        for err in EXCEL_ERRORS:
            if err in text:
                return err
    return None


def rich_text(node):
    """Extract concatenated plain text from an XML string item or inline string node."""
    runs = node.findall(f"{MAIN_NS}t") + node.findall(f"{MAIN_NS}r/{MAIN_NS}t")
    return "".join(t.text or "" for t in runs)


def row_major(coordinate):
    """Convert an A1-style cell coordinate into 1-based (row, column)."""
    address = _CELL_REF_RE.fullmatch(coordinate)
    if address is None:
        raise ValueError(f"{coordinate[:20]!r} is not the address of a cell")
    column, row = address.groups()
    number = 0
    for letter in column:
        number = number * 26 + ord(letter) - ord("A") + 1
    return int(row), number


def merged_ranges(sheet_xml):
    """Return parsed (top, left, bottom, right) bounds for merged cells in worksheet XML."""
    ranges = []
    for ref in _MERGE_RE.findall(sheet_xml):
        first, _, last = ref.decode().partition(":")
        ranges.append((*row_major(first), *row_major(last)))
    return ranges


def hidden_by_a_merge(merged, row, column):
    """Return True if (row, column) lies inside a merge range other than its anchor cell."""
    return any(
        top <= row <= bottom and left <= column <= right and (row, column) != (top, left)
        for top, left, bottom, right in merged
    )


def _utf8_or_refuse(data, what):
    declared = re.search(rb"""<\?xml[^>]*\sencoding\s*=\s*["']([^"']+)""", data[:200])
    utf8 = declared is None or declared[1].lower().replace(b"-", b"") == b"utf8"
    if data[:2] in (b"\xff\xfe", b"\xfe\xff") or b"\x00" in data[:64] or not utf8:
        raise ValueError(f"{what} is not in UTF-8, which is all this script can read")


def _xml(data, what="an XML part"):
    if _defused_fromstring is not None:
        return _defused_fromstring(data)
    _utf8_or_refuse(data, what)
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise ValueError("XML with a DTD, and defusedxml is not installed") from None
    return _stdlib_fromstring(data)


def workbook_part(archive):
    """Return the main officeDocument path inside an OOXML zip archive, or None."""
    if "_rels/.rels" not in archive.namelist():
        return None
    for rel in _xml(archive.read("_rels/.rels"), "_rels/.rels"):
        if rel.get("Type", "").endswith("/officeDocument"):
            name = posixpath.normpath(rel.get("Target", "")).lstrip("/")
            return name if name in archive.namelist() else None
    return None


def _workbook_xml(archive):
    name = workbook_part(archive)
    if name is None:
        raise ValueError("the package names no workbook part")
    if archive.getinfo(name).file_size > 50_000_000:
        raise ValueError(f"{name} is too large to be a workbook's")
    return _xml(archive.read(name), name)


def worksheets(archive, any_namespace=False):
    """Return (sheet_name, part_path) pairs for worksheet parts in an OOXML archive."""
    workbook = _workbook_xml(archive)
    if not any_namespace and workbook.tag != f"{MAIN_NS}workbook":
        namespace = workbook.tag.partition("}")[0].lstrip("{")
        if "/ooxml/" in namespace:
            raise ValueError("it is in Strict Open XML format, which this script cannot edit")
        raise ValueError(f"its XML is in a namespace this script does not read ({namespace})")
    folder, file_name = posixpath.split(workbook_part(archive))
    rels_name = posixpath.join(folder, "_rels", f"{file_name}.rels")
    rels = {rel.get("Id"): rel for rel in _xml(archive.read(rels_name), rels_name)}
    found = []
    for sheet in workbook.iter():
        if not sheet.tag.endswith("}sheet"):
            continue
        rel_id = next((value for key, value in sheet.attrib.items() if key.endswith("}id")), None)
        rel = rels.get(rel_id)
        if rel is None or not rel.get("Type", "").endswith("/worksheet"):
            continue
        target = rel.get("Target")
        if target.startswith("/"):
            part_name = target.lstrip("/")
        else:
            part_name = posixpath.normpath(posixpath.join(folder, target))
        found.append((sheet.get("name"), part_name))
    return found


def sheet_names(archive):
    """Return sheet names declared in workbook.xml."""
    return [s.get("name") for s in _workbook_xml(archive).iter() if s.tag.endswith("}sheet")]


def _attr_re(name):
    return re.compile(rb"\s" + name + rb"""\s*=\s*(?:"([^"]*)"|'([^']*)')""")


_R_RE, _T_RE, _REF_RE, _SI_RE = _attr_re(b"r"), _attr_re(b"t"), _attr_re(b"ref"), _attr_re(b"si")


def _attr(pattern, attrs):
    m = pattern.search(attrs)
    if m is None:
        return None
    return m[1] if m[1] is not None else m[2]


def _sheet_data_span(xml):
    if b"<!" in xml:
        return None
    parser = expat.ParserCreate(namespace_separator="}")
    depth, found = [0], []

    def start(name, _attributes):
        depth[0] += 1
        if depth[0] == 2 and name == MAIN_NS[1:] + "sheetData" and not found:
            found.append(parser.CurrentByteIndex)

    def end(name):
        if depth[0] == 2 and name == MAIN_NS[1:] + "sheetData" and len(found) == 1:
            found.append(parser.CurrentByteIndex)
        depth[0] -= 1

    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.Parse(xml, True)
    return tuple(found) if len(found) == 2 else None


def _cells(xml):
    span = _sheet_data_span(xml)
    row = column = 0
    for m in _ROW_OR_CELL_RE.finditer(xml, *span) if span else ():
        if m[3] is None:
            number = _attr(_R_RE, m[2])
            row, column = int(number) if number else row + 1, 0
            continue
        ref = _attr(_R_RE, m[3])
        if ref:
            row, column = row_major(ref.decode())
        else:
            column += 1
        yield row, column, m


def _sheet_xml(archive, part_name):
    xml = archive.read(part_name)
    _utf8_or_refuse(xml, part_name)
    body = xml[3:] if xml.startswith(b"\xef\xbb\xbf") else xml
    if b"<!" in xml or body.count(b"<?") > bool(re.match(rb"<\?xml\s", body)):
        raise ValueError(
            f"{part_name} holds a comment, CDATA, a DTD or a processing instruction, which this "
            "script cannot edit. Load and save the workbook with openpyxl first, or leave it as is"
        )
    try:
        expat.ParserCreate().Parse(xml, True)
    except expat.ExpatError as e:
        raise ValueError(f"{part_name} is not well-formed XML: {e}") from None
    return xml


def _array_cells(xml, budget):
    cells = {}
    for f in _F_RE.finditer(xml):
        if _attr(_T_RE, f[1]) not in (b"array", b"dataTable"):
            continue
        first, _, last = (_attr(_REF_RE, f[1]) or b"").decode().partition(":")
        if not last:
            continue
        (top, left), (bottom, right) = row_major(first), row_major(last)
        if bottom < top or right < left:
            continue
        if len(cells) + (bottom - top + 1) * (right - left + 1) > budget:
            continue
        cells.update(
            ((r, c), (top, left)) for r in range(top, bottom + 1) for c in range(left, right + 1)
        )
    return cells


def _resolve_computed_sheet_map(its_names: list[str], names: list[str]) -> dict[str, str]:
    by_name = {ours.casefold(): ours for ours in names}
    ours = {its: by_name[its.casefold()] for its in its_names if its.casefold() in by_name}
    if len(its_names) == len(names):
        for its, in_that_place in zip(its_names, names):
            if its not in ours and in_that_place not in ours.values():
                ours[its] = in_that_place
    return ours


def _extract_computed_cell(
    archive: zipfile.ZipFile, m, wanted: dict, strings_cache: list
) -> tuple[tuple[bytes, bytes] | None, bool]:
    content = m[4] or b""
    v = _V_RE.search(content)
    kind, text = _attr(_T_RE, m[3]) or b"n", v and v[1]
    if text is not None and kind == b"s":
        if strings_cache[0] is None:
            shared = _xml(archive.read("xl/sharedStrings.xml"))
            strings_cache[0] = [rich_text(si) for si in shared.iter(f"{MAIN_NS}si")]
        kind, text = b"str", html.escape(strings_cache[0][int(text)], quote=False).encode()
    f = _F_RE.search(content)
    its_formula = (f and f[2]) or b""
    is_lacking = False
    if re.search(rb"[a-z]", its_formula):
        called = [_PREFIX_RE.sub("", n) for n in _called(_text(its_formula))]
        is_lacking = any(n != n.upper() and n.upper() in LIBREOFFICE_LACKS for n in called)
        if _calls_its_own(_text(its_formula)):
            kind, text = _NAME_ERROR
    del wanted
    val = (kind, text) if (text is not None and (kind == b"str" or (text and kind in (b"n", b"b", b"e")))) else None
    return val, is_lacking


def _collect_computed_sheet(
    archive: zipfile.ZipFile, part_name: str, wanted: dict, strings_cache: list
) -> tuple[dict, set]:
    cells, lacks = {}, set()
    for row, column, m in _cells(archive.read(part_name)):
        content = m[4] or b""
        if (row, column) not in wanted and not _F_RE.search(content):
            continue
        val, is_lacking = _extract_computed_cell(archive, m, wanted, strings_cache)
        if is_lacking:
            lacks.add((row, column))
        if val is not None:
            cells[row, column] = val
    return cells, lacks


def _computed(copy_path, array_cells, names):
    computed, lacked = {}, {}
    strings_cache: list = [None]
    with zipfile.ZipFile(copy_path) as archive:
        ours = _resolve_computed_sheet_map(sheet_names(archive), names)
        for name, part_name in worksheets(archive):
            mapped = ours.get(name, name)
            computed[mapped], lacked[mapped] = _collect_computed_sheet(
                archive, part_name, array_cells.get(mapped, ()), strings_cache
            )
    return computed, lacked


def _same_value(old_kind, old, kind, text):
    if old is None:
        return False
    if (old_kind, old) == (kind, text):
        return True
    if {old_kind, kind} <= {b"n", b"b"}:
        try:
            return math.isclose(float(old), float(text), rel_tol=1e-14, abs_tol=1e-12)
        except ValueError:
            return False
    return old_kind == kind and html.unescape(old.decode()) == html.unescape(text.decode())


def _cell_with_value(m, f, kind, text):
    p = m[1] or b""
    attrs = _T_OR_VM_RE.sub(b"", m[3])
    if kind != b"n":
        attrs += b' t="' + kind + b'"'
    kept = b"" if f is None else m[4][: f.end()]
    ext_lst = _EXT_LST_RE.search(m[4] or b"")
    rest = ext_lst[0] if ext_lst else b""
    return b"<%sc%s>%s<%sv>%s</%sv>%s</%sc>" % (p, attrs, kept, p, text, p, rest, p)


def _coordinate(row, column):
    letters = ""
    while column:
        column, index = divmod(column - 1, 26)
        letters = chr(ord("A") + index) + letters
    return f"{letters}{row}"


def _text(formula):
    text = formula.decode()
    for entity, character in (("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'), ("&apos;", "'")):
        text = text.replace(entity, character)
    return text.replace("&amp;", "&")


def _called(formula):
    names = _CALL_RE.findall(_QUOTED_RE.sub("", formula))
    return [name for name in names if not name.lower().startswith("_xlpm.")]


def _lacking(name):
    bare = _PREFIX_RE.sub("", name)
    if bare.upper() not in LIBREOFFICE_LACKS:
        return None
    return bare != name or bare.upper() in _STORED_BARE


def _calls_its_own(formula):
    names = [_PREFIX_RE.sub("", name) for name in _called(formula)]
    return any(name != name.upper() and name != name.lower() for name in names)


def _unbalanced(formula):
    bare = _QUOTED_RE.sub("", formula)
    return bare.count("(") != bare.count(")")


def _reads_another_workbook(formula, reaching):
    plain = _STRING_RE.sub("", formula)
    if _EXTERNAL_REF_RE.search(plain):
        return True
    words = _WORD_RE.findall(_QUOTED_RE.sub("", plain)) if reaching else ()
    return any(word.lower() in reaching for word in words)


def _names_reaching_another_workbook(archive):
    reaching, used_by = set(), {}
    for name in _workbook_xml(archive).iter(f"{MAIN_NS}definedName"):
        key, plain = name.get("name", "").lower(), _STRING_RE.sub("", name.text or "")
        if _EXTERNAL_REF_RE.search(plain):
            reaching.add(key)
        for word in _WORD_RE.findall(_QUOTED_RE.sub("", plain)):
            used_by.setdefault(word.lower(), set()).add(key)
    todo = list(reaching)
    while todo:
        for user in used_by.get(todo.pop(), ()):
            if user not in reaching:
                reaching.add(user)
                todo.append(user)
    return reaching


def _verdict(formula, reaching=frozenset()):
    lacking = [_lacking(name) for name in _called(formula)]
    if False in lacking:
        return "mistake"
    if _reads_another_workbook(formula, reaching):
        return "link"
    return "lacks" if True in lacking else None


@dataclass
class _SpliceContext:
    """Per-sheet state used while splicing calculated values back into worksheet XML."""

    computed: dict
    lacked: set
    array_cells: dict
    sheet_name: str
    reaching: set
    found: dict
    state: dict


def _evaluate_splice_formula(row: int, column: int, f, ctx: _SpliceContext) -> tuple[str, object]:
    where = f"{ctx.sheet_name}!{_coordinate(row, column)}"
    text, si = _text(f[2] or b""), _attr(_SI_RE, f[1])
    verdict = _verdict(text, ctx.reaching) if text else ctx.state["shared"].get(si)
    if text and si:
        ctx.state["shared"][si] = verdict
    if verdict == "lacks" and (row, column) not in ctx.lacked:
        verdict = None
    if _unbalanced(text):
        ctx.found[UNBALANCED].append(where)
    return where, verdict


def _handle_uncomputed_cell(
    f, status: tuple[str, object, object], old_kind: tuple[bytes, bytes | None], ctx: _SpliceContext
) -> bool:
    where, verdict, new = status
    kind, old = old_kind
    if verdict or new is None or new == _NAME_ERROR:
        if f is not None:
            has_value = old or (old is not None and kind == b"str")
            held = has_value and (kind, old) != _NAME_ERROR
            no_value_held = not verdict and new == _NAME_ERROR and not held
            mistake = verdict == "mistake" or no_value_held
            ctx.found["#NAME?" if mistake else "not_computed"].append(where)
        return True
    return False


def _splice_cell_match(row: int, column: int, m, ctx: _SpliceContext) -> bytes | None:
    content = m[4] or b""
    f = _F_RE.search(content)
    if f is None and ctx.array_cells.get((row, column)) not in ctx.state["filling"]:
        return None
    v = _V_RE.search(content, f.end() if f else 0)
    old = v and (v[1] or b"")
    kind = _attr(_T_RE, m[3]) or b"n"
    new = ctx.computed.get((row, column))
    if f is None:
        ctx.state["filled"].add((row, column))
        where, verdict = "", None
    else:
        where, verdict = _evaluate_splice_formula(row, column, f, ctx)
    if _handle_uncomputed_cell(f, (where, verdict, new), (kind, old), ctx):
        return None
    if f is not None:
        ctx.state["filling"].add((row, column))
    return None if _same_value(kind, old, *new) else _cell_with_value(m, f, *new)


def _splice(xml, ctx: _SpliceContext):
    out, done = [], 0
    for row, column, m in _cells(xml):
        replacement = _splice_cell_match(row, column, m, ctx)
        if replacement is not None:
            out += [xml[done : m.start()], replacement]
            done = m.end()
    filling, filled = ctx.state["filling"], ctx.state["filled"]
    for cell, first in ctx.array_cells.items():
        new = ctx.computed.get(cell)
        if first in filling and cell != first and cell not in filled and new and new[0] == b"e":
            error = new[1].decode()
            if error != "#NAME?" and error in EXCEL_ERRORS:
                ctx.found.setdefault(error, []).append(f"{ctx.sheet_name}!{_coordinate(*cell)}")
    return xml if not out else b"".join((*out, xml[done:]))


def _replace_parts(path, parts):
    handle, new_path = tempfile.mkstemp(
        dir=os.path.dirname(path), prefix=".recalc-", suffix=Path(path).suffix
    )
    try:
        with os.fdopen(handle, "wb") as out, \
                zipfile.ZipFile(path) as old, \
                zipfile.ZipFile(out, "w") as new:
            new.comment = old.comment
            for item in old.infolist():
                if item.filename in parts:
                    new.writestr(item, parts[item.filename])
                    continue
                with old.open(item) as source, new.open(copy.copy(item), "w") as target:
                    shutil.copyfileobj(source, target)
        status = os.stat(path)
        with contextlib.suppress(OSError, AttributeError):
            os.chown(new_path, status.st_uid, status.st_gid)
        shutil.copystat(path, new_path)
        os.utime(new_path)
        os.replace(new_path, path)
    except BaseException:
        with contextlib.suppress(OSError):
            os.unlink(new_path)
        raise


def _collect_array_cells(archive: zipfile.ZipFile, sheets: list) -> dict:
    array_cells = {}
    for name, part_name in sheets:
        budget = MAX_ARRAY_CELLS - sum(map(len, array_cells.values()))
        array_cells[name] = _array_cells(_sheet_xml(archive, part_name), budget)
    return array_cells


def _build_patched_parts(archive: zipfile.ZipFile, copy_path: str) -> tuple[dict, dict]:
    sheets = worksheets(archive)
    reaching = _names_reaching_another_workbook(archive)
    array_cells = _collect_array_cells(archive, sheets)
    computed, lacked = _computed(copy_path, array_cells, sheet_names(archive))
    parts, found = {}, {"#NAME?": [], UNBALANCED: [], "not_computed": []}
    for name, part_name in sheets:
        xml = archive.read(part_name)
        if name not in computed and _F_RE.search(xml):
            raise ValueError(
                f"LibreOffice's copy has no sheet called {name!r}: it renames or drops some "
                "sheets, such as one whose name is over 31 characters, so formulas cannot be recalculated"
            )
        ctx = _SpliceContext(
            computed=computed.get(name, {}),
            lacked=lacked.get(name, ()),
            array_cells=array_cells[name],
            sheet_name=name,
            reaching=reaching,
            found=found,
            state={"filling": set(), "filled": set(), "shared": {}},
        )
        new = _splice(xml, ctx)
        if new is not xml:
            try:
                expat.ParserCreate().Parse(new, True)
            except expat.ExpatError as e:
                raise ValueError(f"editing {part_name} as text broke its XML ({e})") from None
            parts[part_name] = new
    return parts, found


def write_values(path, copy_path):
    """Patch computed LibreOffice cell values from copy_path back into target workbook path."""
    with zipfile.ZipFile(path) as archive:
        parts, found = _build_patched_parts(archive, copy_path)
    if parts:
        _replace_parts(path, parts)
    return found
