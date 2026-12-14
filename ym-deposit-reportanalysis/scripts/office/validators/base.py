"""
Base validator with common validation logic for document files.
"""
from __future__ import annotations

from functools import lru_cache
import os
from pathlib import Path
import re
import tempfile
import zipfile
from xml.parsers.expat import ExpatError

from defusedxml.common import DefusedXmlException
import defusedxml.minidom

try:
    import lxml.etree as _lxml_etree  # pylint: disable=import-error
except ImportError:  # pragma: no cover
    _lxml_etree = None

from helpers import names_another_root, safe_extract

if _lxml_etree is not None:
    XmlSyntaxError = _lxml_etree.XMLSyntaxError
    LxmlError = _lxml_etree.LxmlError
else:
    class _MissingLxmlError(Exception):
        """Fallback base exception type when lxml is not installed."""

    class _MissingXMLSyntaxError(_MissingLxmlError):
        """Fallback XML syntax exception type when lxml is not installed."""

    XmlSyntaxError = _MissingXMLSyntaxError
    LxmlError = _MissingLxmlError


def require_lxml():
    """Return the imported lxml.etree module or raise an informative ImportError."""
    if _lxml_etree is None:
        raise ImportError("lxml is required for Office schema validation")
    return _lxml_etree


@lru_cache(maxsize=None)
def _load_schema(schema_path: str):
    etree = require_lxml()
    with open(schema_path, "rb") as xsd_file:
        xsd_doc = etree.parse(
            xsd_file, parser=etree.XMLParser(), base_url=schema_path
        )
    return etree.XMLSchema(xsd_doc)


class BaseSchemaValidator:
    """Base XML and OOXML package validator shared across document formats."""

    IGNORED_VALIDATION_ERRORS = [
        "hyphenationZone",
        "purl.org/dc/terms",
    ]

    UNIQUE_ID_REQUIREMENTS = {
        "comment": ("id", "file"),
        "commentrangestart": ("id", "file"),
        "commentrangeend": ("id", "file"),
        "bookmarkstart": ("id", "file"),
        "bookmarkend": ("id", "file"),
        "sldid": ("id", "file"),
        "sldmasterid": ("id", "global"),
        "sldlayoutid": ("id", "global"),
        "cm": ("authorid", "file"),
        "sheet": ("sheetid", "file"),
        "definedname": ("id", "file"),
        "cxnsp": ("id", "file"),
        "sp": ("id", "file"),
        "pic": ("id", "file"),
        "grpsp": ("id", "file"),
    }

    EXCLUDED_ID_CONTAINERS = {
        "sectionlst",
    }

    ELEMENT_RELATIONSHIP_TYPES = {}

    SCHEMA_MAPPINGS = {
        "word": "ISO-IEC29500-4_2016/wml.xsd",
        "ppt": "ISO-IEC29500-4_2016/pml.xsd",
        "xl": "ISO-IEC29500-4_2016/sml.xsd",
        "[Content_Types].xml": "ecma/fouth-edition/opc-contentTypes.xsd",
        "app.xml": "ISO-IEC29500-4_2016/shared-documentPropertiesExtended.xsd",
        "core.xml": "ecma/fouth-edition/opc-coreProperties.xsd",
        "custom.xml": "ISO-IEC29500-4_2016/shared-documentPropertiesCustom.xsd",
        ".rels": "ecma/fouth-edition/opc-relationships.xsd",
        "people.xml": "microsoft/wml-2012.xsd",
        "commentsIds.xml": "microsoft/wml-cid-2016.xsd",
        "commentsExtensible.xml": "microsoft/wml-cex-2018.xsd",
        "commentsExtended.xml": "microsoft/wml-2012.xsd",
        "chart": "ISO-IEC29500-4_2016/dml-chart.xsd",
        "theme": "ISO-IEC29500-4_2016/dml-main.xsd",
        "drawing": "ISO-IEC29500-4_2016/dml-main.xsd",
    }

    MC_NAMESPACE = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    XML_NAMESPACE = "http://www.w3.org/XML/1998/namespace"

    PACKAGE_RELATIONSHIPS_NAMESPACE = (
        "http://schemas.openxmlformats.org/package/2006/relationships"
    )
    OFFICE_RELATIONSHIPS_NAMESPACE = (
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )
    CONTENT_TYPES_NAMESPACE = (
        "http://schemas.openxmlformats.org/package/2006/content-types"
    )

    MAIN_CONTENT_FOLDERS = {"word", "ppt", "xl"}

    OOXML_NAMESPACES = {
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "http://schemas.openxmlformats.org/schemaLibrary/2006/main",
        "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://schemas.openxmlformats.org/drawingml/2006/chart",
        "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing",
        "http://schemas.openxmlformats.org/drawingml/2006/diagram",
        "http://schemas.openxmlformats.org/drawingml/2006/picture",
        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://schemas.openxmlformats.org/presentationml/2006/main",
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes",
        "http://www.w3.org/XML/1998/namespace",
    }

    def __init__(self, unpacked_dir, original_file=None, verbose=False):
        """Initialize validator against unpacked_dir and optional original package."""
        self.unpacked_dir = Path(unpacked_dir).resolve()
        self.original_file = Path(original_file) if original_file else None
        self.verbose = verbose

        self.schemas_dir = Path(__file__).resolve().parent.parent / "schemas"

        patterns = ["*.xml", "*.rels"]
        self.xml_files = [
            f for pattern in patterns for f in self.unpacked_dir.rglob(pattern)
        ]

        if not self.xml_files:
            print(f"Warning: No XML files found in {self.unpacked_dir}")

    def validate(self):
        """Run full validation checks for the unpacked document."""
        raise NotImplementedError("Subclasses must implement the validate method")

    def repair(self) -> int:
        """Apply automatic XML repairs and return count of repaired items."""
        return self.repair_whitespace_preservation()

    @staticmethod
    def _repair_file_whitespace(xml_file: Path) -> int:
        try:
            content = xml_file.read_text(encoding="utf-8")
            dom = defusedxml.minidom.parseString(content)
        except (OSError, ValueError, ExpatError, DefusedXmlException):
            return 0

        pending = []
        ws = (" ", "\t", "\n", "\r")
        for elem in dom.getElementsByTagName("*"):
            local_name = elem.tagName.rsplit(":", 1)[-1]
            if local_name not in ("t", "delText", "instrText", "delInstrText"):
                continue
            text = "".join(
                child.data
                for child in elem.childNodes
                if child.nodeType in (child.TEXT_NODE, child.CDATA_SECTION_NODE)
            )
            if text and (text.startswith(ws) or text.endswith(ws)) and elem.getAttribute("xml:space") != "preserve":
                elem.setAttribute("xml:space", "preserve")
                text_preview = repr(text[:30]) + "..." if len(text) > 30 else repr(text)
                pending.append(
                    f"  Repaired: {xml_file.name}: Added xml:space='preserve' to {elem.tagName}: {text_preview}"
                )

        if not pending:
            return 0
        try:
            xml_file.write_bytes(dom.toxml(encoding="UTF-8"))
        except OSError:
            return 0
        for message in pending:
            print(message)
        return len(pending)

    def repair_whitespace_preservation(self) -> int:
        """Ensure whitespace-padded text elements declare xml:space='preserve'."""
        return sum(self._repair_file_whitespace(xml_file) for xml_file in self.xml_files)

    def validate_xml(self):
        """Verify all discovered XML and relationship files are well-formed XML."""
        etree = require_lxml()
        errors = []

        for xml_file in self.xml_files:
            try:
                etree.parse(str(xml_file))
            except XmlSyntaxError as e:
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: "
                    f"Line {e.lineno}: {e.msg}"
                )
            except (LxmlError, OSError, ValueError) as e:
                errors.append(
                    f"  {xml_file.relative_to(self.unpacked_dir)}: "
                    f"Unexpected error: {e}"
                )

        if errors:
            print(f"FAILED - Found {len(errors)} XML violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All XML files are well-formed")
        return True

    def validate_namespaces(self):
        """Verify every mc:Ignorable namespace prefix is declared on the root element."""
        etree = require_lxml()
        errors = []

        for xml_file in self.xml_files:
            try:
                root = etree.parse(str(xml_file)).getroot()
                declared = set(root.nsmap.keys()) - {None}

                for attr_val in [
                    v for k, v in root.attrib.items() if k.endswith("Ignorable")
                ]:
                    undeclared = set(attr_val.split()) - declared
                    errors.extend(
                        f"  {xml_file.relative_to(self.unpacked_dir)}: "
                        f"Namespace '{ns}' in Ignorable but not declared"
                        for ns in undeclared
                    )
            except (XmlSyntaxError, OSError):
                continue

        if errors:
            print(f"FAILED - {len(errors)} namespace issues:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All namespace prefixes properly declared")
        return True

    @staticmethod
    def _extract_elem_id(elem, attr_name: str) -> str | None:
        for attr, value in elem.attrib.items():
            attr_local = attr.rsplit("}", maxsplit=1)[-1].lower()
            if attr_local == attr_name:
                return value
        return None

    def _record_unique_id(
        self, xml_file: Path, elem, tag: str, stores: tuple[dict, dict]
    ) -> str | None:
        attr_name, scope = self.UNIQUE_ID_REQUIREMENTS[tag]
        id_value = self._extract_elem_id(elem, attr_name)
        if id_value is None:
            return None

        rel_file = xml_file.relative_to(self.unpacked_dir)
        if scope == "global":
            global_ids = stores[0]
            if id_value in global_ids:
                prev_file, prev_line, prev_tag = global_ids[id_value]
                return (
                    f"  {rel_file}: Line {elem.sourceline}: Global ID '{id_value}' "
                    f"in <{tag}> already used in {prev_file} at line {prev_line} in <{prev_tag}>"
                )
            global_ids[id_value] = (rel_file, elem.sourceline, tag)
            return None

        seen = stores[1].setdefault((tag, attr_name), {})
        if id_value in seen:
            return (
                f"  {rel_file}: Line {elem.sourceline}: Duplicate {attr_name}='{id_value}' "
                f"in <{tag}> (first occurrence at line {seen[id_value]})"
            )
        seen[id_value] = elem.sourceline
        return None

    def _check_file_unique_ids(self, xml_file: Path, global_ids: dict) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        root = etree.parse(str(xml_file)).getroot()
        file_ids: dict = {}

        for elem in root.xpath(".//mc:AlternateContent", namespaces={"mc": self.MC_NAMESPACE}):
            elem.getparent().remove(elem)

        for elem in root.iter():
            if not hasattr(elem, "tag") or callable(elem.tag):
                continue
            tag = elem.tag.rsplit("}", maxsplit=1)[-1].lower()
            if tag not in self.UNIQUE_ID_REQUIREMENTS:
                continue
            if any(
                ancestor.tag.rsplit("}", maxsplit=1)[-1].lower() in self.EXCLUDED_ID_CONTAINERS
                for ancestor in elem.iterancestors()
            ):
                continue
            err = self._record_unique_id(xml_file, elem, tag, (global_ids, file_ids))
            if err:
                errors.append(err)
        return errors

    def validate_unique_ids(self):
        """Verify element identifiers required to be unique per-file or globally."""
        errors = []
        global_ids: dict = {}

        for xml_file in self.xml_files:
            try:
                errors.extend(self._check_file_unique_ids(xml_file, global_ids))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} ID uniqueness violations:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All required IDs are unique")
        return True

    def _resolve_internal_target(self, rels_file: Path, target: str) -> Path | None:
        if names_another_root(target.lstrip("/")):
            return None
        if target.startswith("/"):
            raw_path = self.unpacked_dir / target.lstrip("/")
        elif rels_file.name == ".rels":
            raw_path = self.unpacked_dir / target
        else:
            raw_path = rels_file.parent.parent / target

        normalized = Path(os.path.normpath(raw_path))
        try:
            normalized.relative_to(self.unpacked_dir)
            resolved = normalized.resolve()
            resolved.relative_to(self.unpacked_dir)
        except (OSError, ValueError):
            return None
        return resolved if resolved.exists() and resolved.is_file() else None

    def _check_rels_targets(self, rels_file: Path) -> tuple[set[Path], list[str]]:
        etree = require_lxml()
        referenced: set[Path] = set()
        broken_refs: list[tuple[str, int | None]] = []
        rels_root = etree.parse(str(rels_file)).getroot()

        for rel in rels_root.findall(
            ".//ns:Relationship",
            namespaces={"ns": self.PACKAGE_RELATIONSHIPS_NAMESPACE},
        ):
            target = rel.get("Target")
            if rel.get("TargetMode") == "External" or not target or target.startswith(("http", "mailto:")):
                continue
            resolved = self._resolve_internal_target(rels_file, target)
            if resolved is not None:
                referenced.add(resolved)
            else:
                broken_refs.append((target, rel.sourceline))

        rel_path = rels_file.relative_to(self.unpacked_dir)
        errors = [
            f"  {rel_path}: Line {line_num}: Broken reference to {broken_ref}"
            for broken_ref, line_num in broken_refs
        ]
        return referenced, errors

    def validate_file_references(self):
        """Check internal .rels references resolve to package files and no part is orphaned."""
        rels_files = list(self.unpacked_dir.rglob("*.rels"))
        if not rels_files:
            if self.verbose:
                print("PASSED - No .rels files found")
            return True

        all_files = [
            f.resolve()
            for f in self.unpacked_dir.rglob("*")
            if f.is_file() and f.name != "[Content_Types].xml" and not f.name.endswith(".rels")
        ]
        if self.verbose:
            print(f"Found {len(rels_files)} .rels files and {len(all_files)} target files")

        all_referenced_files: set[Path] = set()
        errors: list[str] = []
        for rels_file in rels_files:
            try:
                referenced, rel_errors = self._check_rels_targets(rels_file)
                all_referenced_files.update(referenced)
                errors.extend(rel_errors)
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  Error parsing {rels_file.relative_to(self.unpacked_dir)}: {e}")

        for unref_file in sorted(set(all_files) - all_referenced_files):
            errors.append(f"  Unreferenced file: {unref_file.relative_to(self.unpacked_dir)}")

        if errors:
            print(f"FAILED - Found {len(errors)} relationship validation errors:")
            for error in errors:
                print(error)
            print(
                "CRITICAL: These errors will cause the document to appear corrupt. "
                "Broken references MUST be fixed, and unreferenced files MUST be referenced or removed."
            )
            return False
        if self.verbose:
            print("PASSED - All references are valid and all files are properly referenced")
        return True

    def _read_rels_type_map(self, rels_file: Path, errors: list[str]) -> dict[str, str]:
        etree = require_lxml()
        rels_root = etree.parse(str(rels_file)).getroot()
        rid_to_type: dict[str, str] = {}
        for rel in rels_root.findall(
            f".//{{{self.PACKAGE_RELATIONSHIPS_NAMESPACE}}}Relationship"
        ):
            rid = rel.get("Id")
            rel_type = rel.get("Type", "")
            if not rid:
                continue
            if rid in rid_to_type:
                rels_rel_path = rels_file.relative_to(self.unpacked_dir)
                errors.append(
                    f"  {rels_rel_path}: Line {rel.sourceline}: "
                    f"Duplicate relationship ID '{rid}' (IDs must be unique)"
                )
            rid_to_type[rid] = rel_type.rsplit("/", maxsplit=1)[-1]
        return rid_to_type

    def _validate_rid_reference(
        self, elem_ctx: tuple[Path, object, str, str], rid_attr: str, rid_to_type: dict[str, str], valid_hint: str
    ) -> str | None:
        xml_rel_path, elem, elem_name, attr_name = elem_ctx
        if rid_attr not in rid_to_type:
            return (
                f"  {xml_rel_path}: Line {elem.sourceline}: "
                f"<{elem_name}> r:{attr_name} references non-existent relationship '{rid_attr}' "
                f"(valid IDs: {valid_hint})"
            )
        if attr_name == "id" and self.ELEMENT_RELATIONSHIP_TYPES:
            expected_type = self._get_expected_relationship_type(elem_name)
            actual_type = rid_to_type[rid_attr]
            if expected_type and expected_type not in actual_type.lower():
                return (
                    f"  {xml_rel_path}: Line {elem.sourceline}: "
                    f"<{elem_name}> references '{rid_attr}' which points to '{actual_type}' "
                    f"but should point to a '{expected_type}' relationship"
                )
        return None

    def _check_xml_rids(self, xml_file: Path, rid_to_type: dict[str, str]) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        xml_root = etree.parse(str(xml_file)).getroot()
        r_ns = self.OFFICE_RELATIONSHIPS_NAMESPACE
        xml_rel_path = xml_file.relative_to(self.unpacked_dir)
        valid_hint = ", ".join(sorted(rid_to_type.keys())[:5]) + ("..." if len(rid_to_type) > 5 else "")

        for elem in xml_root.iter():
            if not hasattr(elem, "tag") or callable(elem.tag):
                continue
            elem_name = elem.tag.rsplit("}", maxsplit=1)[-1]
            for attr_name in ("id", "embed", "link"):
                rid_attr = elem.get(f"{{{r_ns}}}{attr_name}")
                if not rid_attr:
                    continue
                err = self._validate_rid_reference(
                    (xml_rel_path, elem, elem_name, attr_name), rid_attr, rid_to_type, valid_hint
                )
                if err:
                    errors.append(err)
        return errors

    def validate_all_relationship_ids(self):
        """Verify XML r:id/r:embed/r:link attributes match partner .rels IDs and types."""
        errors = []
        for xml_file in self.xml_files:
            if xml_file.suffix == ".rels":
                continue
            rels_file = xml_file.parent / "_rels" / f"{xml_file.name}.rels"
            if not rels_file.exists():
                continue
            try:
                rid_to_type = self._read_rels_type_map(rels_file, errors)
                errors.extend(self._check_xml_rids(xml_file, rid_to_type))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  Error processing {xml_file.relative_to(self.unpacked_dir)}: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} relationship ID reference errors:")
            for error in errors:
                print(error)
            print("\nThese ID mismatches will cause the document to appear corrupt!")
            return False
        if self.verbose:
            print("PASSED - All relationship ID references are valid")
        return True

    def _get_expected_relationship_type(self, element_name):
        elem_lower = element_name.lower()
        if elem_lower in self.ELEMENT_RELATIONSHIP_TYPES:
            return self.ELEMENT_RELATIONSHIP_TYPES[elem_lower]
        if elem_lower.endswith("id") and len(elem_lower) > 2:
            prefix = elem_lower[:-2]
            return "slide" if prefix == "sld" else prefix.lower()
        if elem_lower.endswith("reference") and len(elem_lower) > 9:
            return elem_lower[:-9].lower()
        return None

    def _read_content_types_manifest(self, content_types_file: Path) -> tuple[set[str], set[str]]:
        etree = require_lxml()
        root = etree.parse(str(content_types_file)).getroot()
        declared_parts = {
            part.lstrip("/")
            for override in root.findall(f".//{{{self.CONTENT_TYPES_NAMESPACE}}}Override")
            if (part := override.get("PartName")) is not None
        }
        declared_extensions = {
            ext.lower()
            for default in root.findall(f".//{{{self.CONTENT_TYPES_NAMESPACE}}}Default")
            if (ext := default.get("Extension")) is not None
        }
        return declared_parts, declared_extensions

    def _check_undeclared_content_parts(
        self, declared_parts: set[str], declared_extensions: set[str]
    ) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        declarable_roots = {
            "sld", "sldLayout", "sldMaster", "presentation", "document", "workbook", "worksheet", "theme",
        }
        media_extensions = {
            "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
            "gif": "image/gif", "bmp": "image/bmp", "tiff": "image/tiff",
            "wmf": "image/x-wmf", "emf": "image/x-emf",
        }

        for xml_file in self.xml_files:
            path_str = str(xml_file.relative_to(self.unpacked_dir)).replace("\\", "/")
            if any(skip in path_str for skip in [".rels", "[Content_Types]", "docProps/", "_rels/"]):
                continue
            try:
                root_tag = etree.parse(str(xml_file)).getroot().tag
            except (LxmlError, OSError):
                continue
            root_name = root_tag.rsplit("}", maxsplit=1)[-1]
            if root_name in declarable_roots and path_str not in declared_parts:
                errors.append(
                    f"  {path_str}: File with <{root_name}> root not declared in [Content_Types].xml"
                )

        for file_path in (f for f in self.unpacked_dir.rglob("*") if f.is_file()):
            if file_path.suffix.lower() in {".xml", ".rels"} or file_path.name == "[Content_Types].xml":
                continue
            if "_rels" in file_path.parts or "docProps" in file_path.parts:
                continue
            extension = file_path.suffix.lstrip(".").lower()
            if extension and extension not in declared_extensions and extension in media_extensions:
                relative_path = file_path.relative_to(self.unpacked_dir)
                errors.append(
                    f'  {relative_path}: File with extension \'{extension}\' not declared in [Content_Types].xml - should add: <Default Extension="{extension}" ContentType="{media_extensions[extension]}"/>'
                )
        return errors

    def validate_content_types(self):
        """Check that XML parts and media extensions are declared in [Content_Types].xml."""
        content_types_file = self.unpacked_dir / "[Content_Types].xml"
        if not content_types_file.exists():
            print("FAILED - [Content_Types].xml file not found")
            return False

        errors: list[str] = []
        try:
            declared_parts, declared_extensions = self._read_content_types_manifest(content_types_file)
            errors.extend(self._check_undeclared_content_parts(declared_parts, declared_extensions))
        except (LxmlError, OSError, ValueError) as e:
            errors.append(f"  Error parsing [Content_Types].xml: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} content type declaration errors:")
            for error in errors:
                print(error)
            return False
        if self.verbose:
            print("PASSED - All content files are properly declared in [Content_Types].xml")
        return True

    def validate_file_against_xsd(self, xml_file, verbose=False):
        """Validate a single XML file against its schema, filtering errors present in original."""
        xml_file = Path(xml_file).resolve()
        unpacked_dir = self.unpacked_dir.resolve()
        is_valid, current_errors = self._validate_single_file_xsd(xml_file, unpacked_dir)

        if is_valid is None:
            return None, set()
        if is_valid:
            return True, set()

        original_errors = self._get_original_file_errors(xml_file)
        assert current_errors is not None
        new_errors = {
            e
            for e in (current_errors - original_errors)
            if not any(pattern in e for pattern in self.IGNORED_VALIDATION_ERRORS)
        }

        if new_errors:
            if verbose:
                relative_path = xml_file.relative_to(unpacked_dir)
                print(f"FAILED - {relative_path}: {len(new_errors)} new error(s)")
                for error in list(new_errors)[:3]:
                    truncated = error[:250] + "..." if len(error) > 250 else error
                    print(f"  - {truncated}")
            return False, new_errors
        if verbose:
            print(f"PASSED - No new errors (original had {len(current_errors)} errors)")
        return True, set()

    def validate_against_xsd(self):
        """Validate all package XML parts against XSD schemas and report newly introduced errors."""
        new_errors = []
        original_error_count = 0
        valid_count = 0
        skipped_count = 0

        for xml_file in self.xml_files:
            relative_path = str(xml_file.relative_to(self.unpacked_dir))
            is_valid, new_file_errors = self.validate_file_against_xsd(xml_file, verbose=False)

            if is_valid is None:
                skipped_count += 1
            elif is_valid:
                if new_file_errors:
                    original_error_count += 1
                valid_count += 1
            else:
                new_errors.append(f"  {relative_path}: {len(new_file_errors)} new error(s)")
                for error in list(new_file_errors)[:3]:
                    new_errors.append(
                        f"    - {error[:250]}..." if len(error) > 250 else f"    - {error}"
                    )

        if self.verbose:
            print(f"Validated {len(self.xml_files)} files:")
            print(f"  - Valid: {valid_count}")
            print(f"  - Skipped (no schema): {skipped_count}")
            if original_error_count:
                print(f"  - With original errors (ignored): {original_error_count}")
            print(
                f"  - With NEW errors: {len([e for e in new_errors if not e.startswith('    ')]) if new_errors else 0}"
            )

        if new_errors:
            print("\nFAILED - Found NEW validation errors:")
            for error in new_errors:
                print(error)
            return False
        if self.verbose:
            print("\nPASSED - No new XSD validation errors introduced")
        return True

    def _get_schema_path(self, xml_file):
        if xml_file.name in self.SCHEMA_MAPPINGS:
            return self.schemas_dir / self.SCHEMA_MAPPINGS[xml_file.name]
        if xml_file.suffix == ".rels":
            return self.schemas_dir / self.SCHEMA_MAPPINGS[".rels"]
        if "charts/" in str(xml_file) and xml_file.name.startswith("chart"):
            return self.schemas_dir / self.SCHEMA_MAPPINGS["chart"]
        if "theme/" in str(xml_file) and xml_file.name.startswith("theme"):
            return self.schemas_dir / self.SCHEMA_MAPPINGS["theme"]
        if xml_file.parent.name in self.MAIN_CONTENT_FOLDERS:
            return self.schemas_dir / self.SCHEMA_MAPPINGS[xml_file.parent.name]
        return None

    def _clean_ignorable_namespaces(self, xml_doc):
        etree = require_lxml()
        xml_copy = etree.fromstring(etree.tostring(xml_doc, encoding="unicode"))

        for elem in xml_copy.iter():
            attrs_to_remove = [
                attr
                for attr in elem.attrib
                if "{" in attr and attr.split("}", maxsplit=1)[0][1:] not in self.OOXML_NAMESPACES
            ]
            for attr in attrs_to_remove:
                del elem.attrib[attr]

        self._remove_ignorable_elements(xml_copy)
        return etree.ElementTree(xml_copy)

    def _remove_ignorable_elements(self, root):
        elements_to_remove = []
        for elem in list(root):
            if not hasattr(elem, "tag") or callable(elem.tag):
                continue
            tag_str = str(elem.tag)
            if tag_str.startswith("{"):
                ns = tag_str.split("}", maxsplit=1)[0][1:]
                if ns not in self.OOXML_NAMESPACES:
                    elements_to_remove.append(elem)
                    continue
            self._remove_ignorable_elements(elem)

        for elem in elements_to_remove:
            root.remove(elem)

    def _preprocess_for_mc_ignorable(self, xml_doc):
        root = xml_doc.getroot()
        attr = f"{{{self.MC_NAMESPACE}}}Ignorable"
        if attr in root.attrib:
            del root.attrib[attr]
        return xml_doc

    def _preprocess_for_schema(self, xml_doc, relative_path):
        del relative_path
        return xml_doc

    def _validate_single_file_xsd(self, xml_file, base_path, schema_path=None):
        etree = require_lxml()
        schema_path = schema_path or self._get_schema_path(xml_file)
        if not schema_path:
            return None, None

        try:
            schema = _load_schema(str(schema_path))
            xml_doc = etree.parse(str(xml_file))
            xml_doc, _ = self._remove_template_tags_from_text_nodes(xml_doc)
            xml_doc = self._preprocess_for_mc_ignorable(xml_doc)

            relative_path = xml_file.relative_to(base_path)
            if relative_path.parts and relative_path.parts[0] in self.MAIN_CONTENT_FOLDERS:
                xml_doc = self._clean_ignorable_namespaces(xml_doc)

            xml_doc = self._preprocess_for_schema(xml_doc, relative_path)
            if schema.validate(xml_doc):
                return True, set()
            return False, {error.message for error in schema.error_log}
        except (LxmlError, OSError, ValueError) as e:
            return False, {str(e)}

    def _get_original_file_errors(self, xml_file, schema_path=None):
        if self.original_file is None:
            return set()

        xml_file = Path(xml_file).resolve()
        relative_path = xml_file.relative_to(self.unpacked_dir.resolve())

        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            try:
                with zipfile.ZipFile(self.original_file, "r") as zip_ref:
                    safe_extract(zip_ref, temp_path)
            except (zipfile.BadZipFile, ValueError, OSError):
                return set()

            original_xml_file = temp_path / relative_path
            if not original_xml_file.exists():
                return set()

            _, errors = self._validate_single_file_xsd(
                original_xml_file, temp_path, schema_path=schema_path
            )
            return errors if errors else set()

    def _remove_template_tags_from_text_nodes(self, xml_doc):
        etree = require_lxml()
        warnings = []
        template_pattern = re.compile(r"\{\{[^}]*\}\}")
        xml_copy = etree.fromstring(etree.tostring(xml_doc, encoding="unicode"))

        def process_text_content(text, content_type):
            if not text:
                return text
            matches = list(template_pattern.finditer(text))
            if matches:
                for match in matches:
                    warnings.append(f"Found template tag in {content_type}: {match.group()}")
                return template_pattern.sub("", text)
            return text

        for elem in xml_copy.iter():
            if not hasattr(elem, "tag") or callable(elem.tag):
                continue
            tag_str = str(elem.tag)
            if tag_str.endswith("}t") or tag_str == "t":
                continue
            elem.text = process_text_content(elem.text, "text content")
            elem.tail = process_text_content(elem.tail, "tail content")

        return etree.ElementTree(xml_copy), warnings


if __name__ == "__main__":
    raise RuntimeError("This module should not be run directly.")
