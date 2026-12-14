"""
Validator for Word document XML files against XSD schemas.
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path
import random
import re
import tempfile
from xml.parsers.expat import ExpatError
import zipfile

from defusedxml.common import DefusedXmlException
import defusedxml.minidom

from helpers import one_line, safe_extract

from .base import BaseSchemaValidator, LxmlError, XmlSyntaxError, require_lxml


class DOCXSchemaValidator(BaseSchemaValidator):
    """Validator for WordprocessingML (.docx) XML structure, IDs, comments, and tracked changes."""

    WORD_2006_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml"
    W16CID_NAMESPACE = "http://schemas.microsoft.com/office/word/2016/wordml/cid"

    ELEMENT_RELATIONSHIP_TYPES = {}

    def validate(self):
        """Run all DOCX validation checks and print paragraph count summary."""
        if not self.validate_xml():
            return False

        checks = (
            self.validate_namespaces,
            self.validate_unique_ids,
            self.validate_file_references,
            self.validate_content_types,
            self.validate_against_xsd,
            self.validate_whitespace_preservation,
            self.validate_deletions,
            self.validate_insertions,
            self.validate_all_relationship_ids,
            self.validate_id_constraints,
            self.validate_comment_markers,
            self.validate_style_ids,
        )
        all_valid = all(check() for check in checks)
        self.compare_paragraph_counts()
        return all_valid

    def _check_file_whitespace(self, xml_file: Path) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        root = etree.parse(str(xml_file)).getroot()
        xml_space_attr = f"{{{self.XML_NAMESPACE}}}space"
        for elem in root.iter(f"{{{self.WORD_2006_NAMESPACE}}}t"):
            text = elem.text
            if not text or not (re.search(r"^[ \t\n\r]", text) or re.search(r"[ \t\n\r]$", text)):
                continue
            if elem.attrib.get(xml_space_attr) != "preserve":
                preview = repr(text)[:50] + "..." if len(repr(text)) > 50 else repr(text)
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: "
                    f"Line {elem.sourceline}: w:t element with whitespace missing xml:space='preserve': {preview}"
                )
        return errors

    def validate_whitespace_preservation(self):
        """Verify document.xml w:t runs with leading/trailing whitespace declare xml:space='preserve'."""
        errors = []
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                errors.extend(self._check_file_whitespace(xml_file))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} whitespace preservation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All whitespace is properly preserved")
        return True

    def _check_file_deletions(self, xml_file: Path) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        root = etree.parse(str(xml_file)).getroot()
        namespaces = {"w": self.WORD_2006_NAMESPACE}
        rel = xml_file.relative_to(self.unpacked_dir)

        for t_elem in root.xpath(".//w:del//w:t", namespaces=namespaces):
            if t_elem.text:
                preview = repr(t_elem.text)[:50] + "..." if len(repr(t_elem.text)) > 50 else repr(t_elem.text)
                errors.append(f"  {rel}: Line {t_elem.sourceline}: <w:t> found within <w:del>: {preview}")

        for instr_elem in root.xpath(".//w:del//w:instrText", namespaces=namespaces):
            raw = instr_elem.text or ""
            preview = repr(raw)[:50] + "..." if len(repr(raw)) > 50 else repr(raw)
            errors.append(
                f"  {rel}: Line {instr_elem.sourceline}: <w:instrText> found within <w:del> (use <w:delInstrText>): {preview}"
            )
        return errors

    def validate_deletions(self):
        """Ensure w:del tracked deletions contain no w:t or w:instrText elements."""
        errors = []
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                errors.extend(self._check_file_deletions(xml_file))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} deletion validation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - No w:t elements found within w:del elements")
        return True

    def count_paragraphs_in_unpacked(self):
        """Return total w:p paragraph count in the unpacked document.xml."""
        etree = require_lxml()
        count = 0
        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = etree.parse(str(xml_file)).getroot()
                count = len(root.findall(f".//{{{self.WORD_2006_NAMESPACE}}}p"))
            except (LxmlError, OSError, ValueError) as e:
                print(f"Error counting paragraphs in unpacked document: {e}")
        return count

    def count_paragraphs_in_original(self):
        """Return total w:p paragraph count in the original reference package."""
        etree = require_lxml()
        original = self.original_file
        if original is None:
            return 0
        count = 0
        try:
            with tempfile.TemporaryDirectory() as temp_dir:
                with zipfile.ZipFile(original, "r") as zip_ref:
                    safe_extract(zip_ref, Path(temp_dir))
                root = etree.parse(f"{temp_dir}/word/document.xml").getroot()
                count = len(root.findall(f".//{{{self.WORD_2006_NAMESPACE}}}p"))
        except (LxmlError, OSError, zipfile.BadZipFile, ValueError) as e:
            print(f"Error counting paragraphs in original document: {e}")
        return count

    def validate_insertions(self):
        """Ensure w:ins tracked insertions do not contain un-nested w:delText elements."""
        etree = require_lxml()
        errors = []
        namespaces = {"w": self.WORD_2006_NAMESPACE}

        for xml_file in self.xml_files:
            if xml_file.name != "document.xml":
                continue
            try:
                root = etree.parse(str(xml_file)).getroot()
                for elem in root.xpath(".//w:ins//w:delText[not(ancestor::w:del)]", namespaces=namespaces):
                    raw = elem.text or ""
                    preview = repr(raw)[:50] + "..." if len(repr(raw)) > 50 else repr(raw)
                    errors.append(
                        f"  {xml_file.relative_to(self.unpacked_dir)}: "
                        f"Line {elem.sourceline}: <w:delText> within <w:ins>: {preview}"
                    )
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} insertion validation violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - No w:delText elements within w:ins elements")
        return True

    def compare_paragraph_counts(self):
        """Print current paragraph count and delta relative to original_file."""
        new_count = self.count_paragraphs_in_unpacked()
        if self.original_file is None:
            print(f"\nParagraphs: {new_count}")
            return

        original_count = self.count_paragraphs_in_original()
        diff = new_count - original_count
        diff_str = f"+{diff}" if diff > 0 else str(diff)
        print(f"\nParagraphs: {original_count} → {new_count} ({diff_str})")

    def _parse_id_value(self, val: str, base: int = 16) -> int:
        return int(val, base)

    def _check_single_id_value(
        self, context: tuple[str, int | None, str], val: str, base: int, limit: int, bad_msg: str
    ) -> str | None:
        xml_name, line_no, label = context
        try:
            if self._parse_id_value(val, base=base) >= limit:
                return f"  {xml_name}:{line_no}: {label}={val} >= 0x{limit:X}"
        except ValueError:
            return f"  {xml_name}:{line_no}: {label}={val} {bad_msg}"
        return None

    def _check_file_id_constraints(self, xml_file: Path, para_id_attr: str, durable_id_attr: str) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        tree = etree.parse(str(xml_file))
        is_numbering = etree.QName(tree.getroot()).localname == "numbering"
        durable_base = 10 if is_numbering else 16
        durable_msg = "must be decimal in a numbering part" if is_numbering else "is not valid hex"

        for elem in tree.iter():
            para_val = elem.get(para_id_attr)
            if para_val:
                err = self._check_single_id_value(
                    (xml_file.name, elem.sourceline, "paraId"), para_val, 16, 0x80000000, "is not valid hex"
                )
                if err:
                    errors.append(err)
            durable_val = elem.get(durable_id_attr)
            if durable_val:
                err = self._check_single_id_value(
                    (xml_file.name, elem.sourceline, "durableId"), durable_val, durable_base, 0x7FFFFFFF, durable_msg
                )
                if err:
                    errors.append(err)
        return errors

    def validate_id_constraints(self):
        """Verify w14:paraId (< 0x80000000) and w16cid:durableId (< 0x7FFFFFFF) bounds."""
        errors = []
        para_id_attr = f"{{{self.W14_NAMESPACE}}}paraId"
        durable_id_attr = f"{{{self.W16CID_NAMESPACE}}}durableId"

        for xml_file in self.xml_files:
            try:
                errors.extend(self._check_file_id_constraints(xml_file, para_id_attr, durable_id_attr))
            except (XmlSyntaxError, OSError):
                continue

        if errors:
            print(f"FAILED - {len(errors)} ID constraint violations:")
            for e in errors:
                print(one_line(e, 300))
        elif self.verbose:
            print("PASSED - All paraId/durableId values within constraints")
        return not errors

    def _repeated_style_ids(self, styles_root) -> set[str]:
        attr = f"{{{self.WORD_2006_NAMESPACE}}}styleId"
        ids = Counter(s.get(attr) for s in styles_root.iter(f"{{{self.WORD_2006_NAMESPACE}}}style"))
        return {i for i, n in ids.items() if i is not None and n > 1}

    def _original_part(self, xml_file) -> bytes | None:
        if self.original_file is None:
            return None
        name = xml_file.relative_to(self.unpacked_dir).as_posix()
        try:
            with zipfile.ZipFile(self.original_file) as zf:
                return zf.read(name)
        except (KeyError, OSError, zipfile.BadZipFile):
            return None

    def validate_style_ids(self):
        """Ensure edits did not introduce duplicate w:styleId values in styles parts."""
        if self.original_file is None:
            return True

        etree = require_lxml()
        errors = []
        styles_tag = f"{{{self.WORD_2006_NAMESPACE}}}styles"

        for xml_file in self.xml_files:
            try:
                root = etree.parse(str(xml_file)).getroot()
                if root.tag != styles_tag:
                    continue
                repeated = self._repeated_style_ids(root)
                original = self._original_part(xml_file) if repeated else None
                if original is not None:
                    repeated -= self._repeated_style_ids(etree.fromstring(original))
            except (XmlSyntaxError, OSError):
                continue
            errors.extend(
                f"  {xml_file.relative_to(self.unpacked_dir)}: style id {style_id!r:.40} is now "
                "defined more than once, and Word uses only the last definition, without "
                "warning. Delete the earlier ones"
                for style_id in sorted(repeated)
            )

        if errors:
            print(f"FAILED - Found {len(errors)} style id(s) defined more than once:")
            for error in errors:
                print(one_line(error, 300))
        elif self.verbose:
            print("PASSED - The edit defined no style id a second time")
        return not errors

    @staticmethod
    def _sort_comment_ids(ids: set[str]) -> list[str]:
        return sorted(ids, key=lambda x: int(x) if x and x.isdigit() else 0)

    def _extract_comment_id_sets(self, document_xml: Path) -> tuple[set[str], set[str], set[str]]:
        etree = require_lxml()
        doc_root = etree.parse(str(document_xml)).getroot()
        ns = {"w": self.WORD_2006_NAMESPACE}
        w_id = f"{{{self.WORD_2006_NAMESPACE}}}id"
        return (
            {e.get(w_id) for e in doc_root.xpath(".//w:commentRangeStart", namespaces=ns)},
            {e.get(w_id) for e in doc_root.xpath(".//w:commentRangeEnd", namespaces=ns)},
            {e.get(w_id) for e in doc_root.xpath(".//w:commentReference", namespaces=ns)},
        )

    def _collect_comment_marker_errors(self, document_xml: Path, comments_xml: Path | None) -> list[str]:
        etree = require_lxml()
        range_starts, range_ends, references = self._extract_comment_id_sets(document_xml)
        errors: list[str] = [
            f'  document.xml: commentRangeEnd id="{cid}" has no matching commentRangeStart'
            for cid in self._sort_comment_ids(range_ends - range_starts)
        ]
        errors.extend(
            f'  document.xml: commentRangeStart id="{cid}" has no matching commentRangeEnd'
            for cid in self._sort_comment_ids(range_starts - range_ends)
        )

        if comments_xml and comments_xml.exists():
            w_id = f"{{{self.WORD_2006_NAMESPACE}}}id"
            comments_root = etree.parse(str(comments_xml)).getroot()
            comment_ids = {
                e.get(w_id)
                for e in comments_root.xpath(".//w:comment", namespaces={"w": self.WORD_2006_NAMESPACE})
            }
            for comment_id in self._sort_comment_ids((range_starts | range_ends | references) - comment_ids):
                if comment_id:
                    errors.append(f'  document.xml: marker id="{comment_id}" references non-existent comment')
        return errors

    def validate_comment_markers(self):
        """Verify commentRangeStart/End pairing and commentReference targets exist in comments.xml."""
        document_xml = next(
            (f for f in self.xml_files if f.name == "document.xml" and "word" in str(f)), None
        )
        comments_xml = next((f for f in self.xml_files if f.name == "comments.xml"), None)
        if not document_xml:
            if self.verbose:
                print("PASSED - No document.xml found (skipping comment validation)")
            return True

        try:
            errors = self._collect_comment_marker_errors(document_xml, comments_xml)
        except (LxmlError, OSError, ValueError) as e:
            errors = [f"  Error parsing XML: {e}"]

        if errors:
            print(f"FAILED - {len(errors)} comment marker violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All comment markers properly paired")
        return True

    def repair(self) -> int:
        """Repair whitespace preservation and invalid durableId attributes."""
        repairs = super().repair()
        repairs += self.repair_durable_id()
        return repairs

    def _next_durable_id(self, key, seen_in_file: set, renames: dict) -> int:
        if key in seen_in_file:
            return random.randint(1, 0x7FFFFFFE)
        seen_in_file.add(key)
        if key not in renames:
            renames[key] = random.randint(1, 0x7FFFFFFE)
        return renames[key]

    def _repair_attr_durable_id(
        self, elem, attr_name: str, is_numbering: bool, state: tuple[set, dict, str]
    ) -> str | None:
        if not elem.hasAttribute(attr_name):
            return None
        seen_in_file, renames, xml_name = state
        base = 10 if is_numbering else 16
        durable_id = elem.getAttribute(attr_name)
        try:
            key: object = self._parse_id_value(durable_id, base=base)
            needs_repair = int(key) >= 0x7FFFFFFF
        except ValueError:
            key = durable_id
            needs_repair = True
        if not needs_repair:
            return None
        value = self._next_durable_id(key, seen_in_file, renames)
        new_id = str(value) if is_numbering else f"{value:08X}"
        elem.setAttribute(attr_name, new_id)
        return f"  Repaired: {xml_name}: durableId {durable_id} → {new_id}"

    def _repair_file_durable_ids(self, xml_file: Path, renames: dict) -> int:
        try:
            dom = defusedxml.minidom.parseString(xml_file.read_text(encoding="utf-8"))
        except (OSError, ValueError, ExpatError, DefusedXmlException):
            return 0

        is_numbering = dom.documentElement.localName == "numbering"
        pending: list[str] = []
        state = (set(), renames, xml_file.name)

        for elem in dom.getElementsByTagName("*"):
            for attr_name in ("w16cid:durableId", "w16cex:durableId"):
                msg = self._repair_attr_durable_id(elem, attr_name, is_numbering, state)
                if msg:
                    pending.append(msg)

        if not pending:
            return 0
        try:
            xml_file.write_bytes(dom.toxml(encoding="UTF-8"))
        except OSError:
            return 0
        for message in pending:
            print(message)
        return len(pending)

    def repair_durable_id(self) -> int:
        """Replace out-of-range durableId attributes with valid random IDs."""
        renames: dict = {}
        return sum(self._repair_file_durable_ids(xml_file, renames) for xml_file in self.xml_files)


if __name__ == "__main__":
    raise RuntimeError("This module should not be run directly.")
