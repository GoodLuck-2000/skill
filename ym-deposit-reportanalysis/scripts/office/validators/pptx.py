"""
Validator for PowerPoint presentation XML files against XSD schemas.
"""
from __future__ import annotations

from collections import Counter
from pathlib import Path
import re
import tempfile
import zipfile

from helpers import SLIDE_REL_TYPE, one_line, opc_target, rels_source_part, safe_extract
from helpers.pptx_chart import find_chart_problems
from helpers.pptx_slide import (
    SLIDE_PART_RE,
    fatal_slide_errors,
    is_schema_verdict,
    stranded_animation_targets,
)
from helpers.pptx_theme import NOTES_MASTERS_PREFIX, live_shared_master_themes

from .base import LxmlError, XmlSyntaxError, BaseSchemaValidator, require_lxml


class PPTXSchemaValidator(BaseSchemaValidator):
    """Validator for PresentationML (.pptx) schema, slide layout, theme, chart, and tag integrity."""

    PRESENTATIONML_NAMESPACE = (
        "http://schemas.openxmlformats.org/presentationml/2006/main"
    )

    ELEMENT_RELATIONSHIP_TYPES = {
        "sldid": "slide",
        "sldmasterid": "slidemaster",
        "notesmasterid": "notesmaster",
        "sldlayoutid": "slidelayout",
        "themeid": "theme",
        "tablestyleid": "tablestyles",
    }

    def validate(self):
        """Run all PPTX schema and structural integrity validations."""
        if not self.validate_xml():
            return False

        checks = (
            self.validate_namespaces,
            self.validate_unique_ids,
            self.validate_uuid_ids,
            self.validate_file_references,
            self.validate_slide_layout_ids,
            self.validate_content_types,
            self.validate_against_xsd,
            self.validate_notes_slide_references,
            self.validate_all_relationship_ids,
            self.validate_no_duplicate_slide_layouts,
            self.validate_master_theme_uniqueness,
            self.validate_tags,
            self.validate_charts,
            self.validate_slides,
        )
        return all(check() for check in checks)

    def _package_map(self) -> dict:
        wanted = []
        wanted += list(self.unpacked_dir.glob("[[]Content_Types[]].xml"))
        wanted += list(self.unpacked_dir.glob("ppt/presentation.xml"))
        wanted += list(self.unpacked_dir.glob("ppt/theme/*.xml"))
        wanted += list(self.unpacked_dir.glob("ppt/theme/_rels/*.rels"))
        wanted += list(self.unpacked_dir.glob("ppt/charts/chart*.xml"))
        for group in ("slideMasters", "notesMasters", "handoutMasters"):
            wanted += list(self.unpacked_dir.glob(f"ppt/{group}/*.xml"))
            wanted += list(self.unpacked_dir.glob(f"ppt/{group}/_rels/*.rels"))
        return {
            p.relative_to(self.unpacked_dir).as_posix(): p.read_bytes()
            for p in wanted
            if p.is_file()
        }

    @staticmethod
    def _print_line(text: str, limit: int) -> None:
        print(one_line(text, limit))

    def _listed_slides(self) -> set[str] | None:
        etree = require_lxml()
        r_id = f"{{{self.OFFICE_RELATIONSHIPS_NAMESPACE}}}id"
        try:
            pres = etree.parse(str(self.unpacked_dir / "ppt" / "presentation.xml"))
            rels = etree.parse(str(self.unpacked_dir / "ppt" / "_rels" / "presentation.xml.rels"))
            listed = {e.get(r_id) for e in pres.iter(f"{{{self.PRESENTATIONML_NAMESPACE}}}sldId")}
            return {
                opc_target(rel.get("Target", ""), "ppt/presentation.xml", rel.get("TargetMode", ""))
                for rel in rels.getroot()
                if rel.get("Id") in listed and rel.get("Type") == SLIDE_REL_TYPE
            }
        except (OSError, ValueError, XmlSyntaxError):
            return None

    def validate_master_theme_uniqueness(self):
        """Ensure slide and notes masters do not unexpectedly share a single theme part."""
        shared = live_shared_master_themes(self._package_map())
        if shared:
            print(f"FAILED - Found {len(shared)} master(s) sharing a theme part:")
            for message in shared:
                self._print_line(f"  {message}", 300)
            if any(m.startswith(NOTES_MASTERS_PREFIX) for m in shared):
                print(
                    "  Fix: in ppt/presentation.xml, move <p:notesMasterIdLst> back to "
                    "directly after <p:sldIdLst>. PowerPoint reads that happily."
                )
            else:
                print("  Fix: give each master its own theme part.")
            return False

        if self.verbose:
            print("PASSED - No master shares a theme part in a way PowerPoint refuses")
        return True

    def _scan_slide_tag_owners(
        self, slide: Path, listed: set[str] | None, owners: dict[str, list[str]]
    ) -> list[str]:
        etree = require_lxml()
        ns = {"p": self.PRESENTATIONML_NAMESPACE, "mc": self.MC_NAMESPACE}
        r_id = f"{{{self.OFFICE_RELATIONSHIPS_NAMESPACE}}}id"
        relative = slide.relative_to(self.unpacked_dir).as_posix()
        if listed is not None and relative not in listed:
            return []

        try:
            root = etree.parse(str(slide)).getroot()
            named = [
                t.get(r_id)
                for t in root.xpath(
                    ".//p:tags[not(ancestor::mc:Fallback) and not(ancestor::mc:Choice[preceding-sibling::mc:Choice])]",
                    namespaces=ns,
                )
            ]
            rels_file = slide.parent / "_rels" / f"{slide.name}.rels"
            targets = (
                {
                    rel.get("Id"): opc_target(rel.get("Target", ""), relative, rel.get("TargetMode", ""))
                    for rel in etree.parse(str(rels_file)).getroot()
                    if rel.get("Type", "").endswith("/relationships/tags")
                }
                if rels_file.is_file()
                else {}
            )
        except (XmlSyntaxError, OSError, ValueError):
            return []

        errors: list[str] = []
        for rid, count in sorted(Counter(r for r in named if r).items()):
            if count > 1:
                errors.append(
                    f"  {relative[:80]}: {count} <p:tags> elements name the tags relationship "
                    f"{rid!r:.20}. Fix: a copied shape kept its <p:custDataLst>; delete that "
                    "from the copy, or give it a tags part and relationship of its own"
                )
            if targets.get(rid):
                owners.setdefault(targets[rid], []).append(relative)
        return errors

    def validate_tags(self):
        """Ensure each PPTX tags part is owned by at most one slide relationship."""
        errors: list[str] = []
        owners: dict[str, list[str]] = {}
        listed = self._listed_slides()

        for slide in sorted(self.unpacked_dir.glob("ppt/slides/*.xml")):
            errors.extend(self._scan_slide_tag_owners(slide, listed, owners))

        for part, slides in sorted(owners.items()):
            if len(slides) > 1:
                named_from = sorted(set(slides))
                more = f" and {len(named_from) - 3} more" if len(named_from) > 3 else ""
                errors.append(
                    f"  {part[:80]}: {len(slides)} tags relationships name it, from "
                    f"{', '.join(s[:60] for s in named_from[:3])}{more}. Fix: copy the part under a new name, add "
                    "its Override to [Content_Types].xml and point every relationship but one at a copy of its own "
                    "(add_slide.py does this when it duplicates a slide)"
                )

        if errors:
            print(f"FAILED - Found {len(errors)} tags part(s) with more than one owner; PowerPoint offers to repair the deck:")
            for error in errors:
                self._print_line(error, 700)
            return False
        if self.verbose:
            print("PASSED - Every tags part has one owner")
        return True

    def validate_charts(self):
        """Validate chart XML parts against PowerPoint structural rules."""
        problems = find_chart_problems(self._package_map())
        if problems:
            print(f"FAILED - Found {len(problems)} chart problem(s) PowerPoint rejects:")
            for message in problems:
                self._print_line(f"  {message}", 600)
            return False

        if self.verbose:
            print("PASSED - Charts satisfy the constraints PowerPoint enforces")
        return True

    def _original_slide_defects(self, schema) -> set[str]:
        if self.original_file is None:
            return set()

        found: set[str] = set()
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            try:
                with zipfile.ZipFile(self.original_file, "r") as zf:
                    safe_extract(zf, temp_path)
            except (zipfile.BadZipFile, ValueError, OSError):
                return set()

            for part in sorted(temp_path.rglob("*.xml")):
                relative = part.relative_to(temp_path).as_posix()
                if not SLIDE_PART_RE.fullmatch(relative):
                    continue
                ok, errors = self._validate_single_file_xsd(
                    part.resolve(), temp_path.resolve(), schema_path=schema
                )
                if ok is None or ok or not errors:
                    continue
                found |= set(fatal_slide_errors(set(errors)))
        return found

    def _validate_single_slide(
        self, xml_file: Path, context: tuple[Path, set[str] | None, set[str]]
    ) -> tuple[list[str], list[str]]:
        etree = require_lxml()
        schema, listed, inherited = context
        relative = xml_file.relative_to(self.unpacked_dir).as_posix()
        if not SLIDE_PART_RE.fullmatch(relative):
            return [], []

        unlisted = relative.startswith("ppt/slides/") and listed is not None and relative not in listed
        try:
            root = etree.parse(str(xml_file)).getroot()
            stranded = [] if unlisted else stranded_animation_targets(root)
        except (XmlSyntaxError, OSError):
            stranded = []

        problems = [f"{relative}: {m}" for m in stranded]
        ok, errors = self._validate_single_file_xsd(
            xml_file.resolve(), self.unpacked_dir.resolve(), schema_path=schema
        )
        if ok is None or not errors:
            return problems, []

        unreadable = [f"{relative}: {e}" for e in errors if not is_schema_verdict(e)]
        if unreadable:
            return problems, unreadable
        if not ok:
            problems.extend(
                f"{relative}: {message}"
                for message in fatal_slide_errors(set(errors))
                if message not in inherited
            )
        return problems, []

    def validate_slides(self):
        """Validate slide XML parts for animation target issues and fatal XSD defects."""
        schema = self.schemas_dir / self.SCHEMA_MAPPINGS["ppt"]
        inherited = self._original_slide_defects(schema)
        listed = self._listed_slides()
        problems: list[str] = []
        broken: list[str] = []

        for xml_file in self.xml_files:
            slide_problems, slide_broken = self._validate_single_slide(
                xml_file, (schema, listed, inherited)
            )
            problems.extend(slide_problems)
            broken.extend(slide_broken)

        if broken:
            print(f"FAILED - Could not check {len(broken)} slide part(s):")
            for message in sorted(broken):
                self._print_line(f"  {message}", 240)
        if problems:
            print(f"FAILED - Found {len(problems)} slide problem(s) PowerPoint rejects:")
            for message in sorted(problems):
                self._print_line(f"  {message}", 240)
        if broken or problems:
            return False

        if self.verbose:
            print("PASSED - Slide XML has none of the defects PowerPoint refuses")
        return True

    def _get_schema_path(self, xml_file):
        if xml_file.parent.name == "charts" and xml_file.name.startswith("chart"):
            return None
        if xml_file.parent.name == "ppt" and xml_file.suffix == ".xml":
            etree = require_lxml()
            try:
                root = etree.parse(str(xml_file)).getroot()
            except (XmlSyntaxError, OSError):
                root = None
            if root is not None and (etree.QName(root).namespace or "").startswith(
                "http://schemas.microsoft.com/office/"
            ):
                return None
        return super()._get_schema_path(xml_file)

    def _preprocess_for_schema(self, xml_doc, relative_path):
        if relative_path.as_posix() != "ppt/presentation.xml":
            return xml_doc

        root = xml_doc.getroot()
        ns = f"{{{self.PRESENTATIONML_NAMESPACE}}}"
        notes = root.find(f"{ns}notesMasterIdLst")
        slides = root.find(f"{ns}sldIdLst")
        if notes is None or slides is None:
            return xml_doc

        children = list(root)
        if children.index(notes) < children.index(slides):
            return xml_doc

        root.remove(notes)
        root.insert(list(root).index(slides), notes)
        return xml_doc

    def _check_file_uuid_ids(self, xml_file: Path, uuid_pattern) -> list[str]:
        etree = require_lxml()
        errors: list[str] = []
        root = etree.parse(str(xml_file)).getroot()
        rel = xml_file.relative_to(self.unpacked_dir)

        for elem in root.iter():
            for attr, value in elem.attrib.items():
                attr_name = attr.rsplit("}", maxsplit=1)[-1].lower()
                if (attr_name == "id" or attr_name.endswith("id")) and self._looks_like_uuid(value):
                    if not uuid_pattern.match(value):
                        errors.append(
                            f"  {rel}: Line {elem.sourceline}: ID '{value}' appears to be a UUID but contains invalid hex characters"
                        )
        return errors

    def validate_uuid_ids(self):
        """Verify UUID-shaped identifier attributes contain valid hexadecimal digits."""
        errors = []
        uuid_pattern = re.compile(
            r"^[\{\(]?[0-9A-Fa-f]{8}-?[0-9A-Fa-f]{4}-?[0-9A-Fa-f]{4}-?[0-9A-Fa-f]{4}-?[0-9A-Fa-f]{12}[\}\)]?$"
        )

        for xml_file in self.xml_files:
            try:
                errors.extend(self._check_file_uuid_ids(xml_file, uuid_pattern))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {xml_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} UUID ID validation errors:")
            for error in errors:
                self._print_line(error, 300)
            return False
        if self.verbose:
            print("PASSED - All UUID-like IDs contain valid hex values")
        return True

    def _looks_like_uuid(self, value):
        clean_value = value.strip("{}()").replace("-", "")
        return len(clean_value) == 32 and all(c.isalnum() for c in clean_value)

    def _check_slide_master_layouts(self, slide_master: Path) -> list[str]:
        etree = require_lxml()
        rel = slide_master.relative_to(self.unpacked_dir)
        rels_file = slide_master.parent / "_rels" / f"{slide_master.name}.rels"
        if not rels_file.exists():
            return [f"  {rel}: Missing relationships file: {rels_file.relative_to(self.unpacked_dir)}"]

        root = etree.parse(str(slide_master)).getroot()
        rels_root = etree.parse(str(rels_file)).getroot()
        valid_layout_rids = {
            r.get("Id")
            for r in rels_root.findall(f".//{{{self.PACKAGE_RELATIONSHIPS_NAMESPACE}}}Relationship")
            if "slideLayout" in r.get("Type", "")
        }

        errors: list[str] = []
        r_id_attr = f"{{{self.OFFICE_RELATIONSHIPS_NAMESPACE}}}id"
        for sld_layout_id in root.findall(f".//{{{self.PRESENTATIONML_NAMESPACE}}}sldLayoutId"):
            r_id = sld_layout_id.get(r_id_attr)
            if r_id and r_id not in valid_layout_rids:
                errors.append(
                    f"  {rel}: Line {sld_layout_id.sourceline}: sldLayoutId with id='{sld_layout_id.get('id')}' "
                    f"references r:id='{r_id}' which is not found in slide layout relationships"
                )
        return errors

    def validate_slide_layout_ids(self):
        """Ensure every slideMaster sldLayoutId r:id resolves to a slideLayout relationship."""
        slide_masters = list(self.unpacked_dir.glob("ppt/slideMasters/*.xml"))
        if not slide_masters:
            if self.verbose:
                print("PASSED - No slide masters found")
            return True

        errors: list[str] = []
        for slide_master in slide_masters:
            try:
                errors.extend(self._check_slide_master_layouts(slide_master))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {slide_master.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print(f"FAILED - Found {len(errors)} slide layout ID validation errors:")
            for error in errors:
                self._print_line(error, 300)
            print("Remove invalid references or add missing slide layouts to the relationships file.")
            return False
        if self.verbose:
            print("PASSED - All slide layout IDs reference valid slide layouts")
        return True

    def validate_no_duplicate_slide_layouts(self):
        """Ensure each slide relationship file references at most one slideLayout."""
        etree = require_lxml()
        errors = []

        for rels_file in self.unpacked_dir.glob("ppt/slides/_rels/*.xml.rels"):
            try:
                root = etree.parse(str(rels_file)).getroot()
                layout_rels = [
                    rel
                    for rel in root.findall(f".//{{{self.PACKAGE_RELATIONSHIPS_NAMESPACE}}}Relationship")
                    if "slideLayout" in rel.get("Type", "")
                ]
                if len(layout_rels) > 1:
                    errors.append(
                        f"  {rels_file.relative_to(self.unpacked_dir)}: has {len(layout_rels)} slideLayout references"
                    )
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {rels_file.relative_to(self.unpacked_dir)}: Error: {e}")

        if errors:
            print("FAILED - Found slides with duplicate slideLayout references:")
            for error in errors:
                self._print_line(error, 300)
            return False
        if self.verbose:
            print("PASSED - All slides have exactly one slideLayout reference")
        return True

    def _collect_notes_slide_references(
        self, slide_rels_files: list[Path]
    ) -> tuple[dict[str, list[tuple[str, Path]]], list[str]]:
        etree = require_lxml()
        refs: dict[str, list[tuple[str, Path]]] = {}
        errors: list[str] = []
        for rels_file in slide_rels_files:
            try:
                root = etree.parse(str(rels_file)).getroot()
                for rel in root.findall(f".//{{{self.PACKAGE_RELATIONSHIPS_NAMESPACE}}}Relationship"):
                    if "notesSlide" not in rel.get("Type", ""):
                        continue
                    part = opc_target(
                        rel.get("Target", ""),
                        rels_source_part(rels_file, self.unpacked_dir),
                        rel.get("TargetMode", ""),
                    )
                    if part:
                        refs.setdefault(part, []).append((rels_file.stem.replace(".xml", ""), rels_file))
            except (LxmlError, OSError, ValueError) as e:
                errors.append(f"  {rels_file.relative_to(self.unpacked_dir)}: Error: {e}")
        return refs, errors

    def validate_notes_slide_references(self):
        """Ensure each notesSlide part is referenced by at most one presentation slide."""
        slide_rels_files = list(self.unpacked_dir.glob("ppt/slides/_rels/*.xml.rels"))
        if not slide_rels_files:
            if self.verbose:
                print("PASSED - No slide relationship files found")
            return True

        notes_slide_references, errors = self._collect_notes_slide_references(slide_rels_files)
        for target, references in notes_slide_references.items():
            if len(references) <= 1:
                continue
            slide_names = [ref[0] for ref in references]
            errors.append(f"  Notes slide '{target}' is referenced by multiple slides: {', '.join(slide_names)}")
            for _, rels_file in references:
                errors.append(f"    - {rels_file.relative_to(self.unpacked_dir)}")

        if errors:
            print(
                f"FAILED - Found {len([e for e in errors if not e.startswith('    ')])} notes slide reference validation errors:"
            )
            for error in errors:
                self._print_line(error, 300)
            print("Each slide may optionally have its own slide file.")
            return False
        if self.verbose:
            print("PASSED - All notes slide references are unique")
        return True


if __name__ == "__main__":
    raise RuntimeError("This module should not be run directly.")
