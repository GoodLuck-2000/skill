"""Execute a task-directory Python script with skill modules on sys.path and sandbox bootstrap applied."""

from __future__ import annotations

from pathlib import Path
import runpy
import sys

_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import bootstrap

bootstrap()

from xlsx_delivery import reject_windows_or_parent_path


def _patch_openpyxl_chartsheet() -> None:
    """Work around openpyxl 3.1.x read_chartsheet bug when chartsheet has no .rels file."""
    try:
        from openpyxl.reader import excel as xl_reader
        from openpyxl.packaging.relationship import RelationshipList, get_rels_path, get_dependents
        from openpyxl.chartsheet import Chartsheet
        from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
        from openpyxl.xml.functions import fromstring
        from openpyxl.reader.drawings import find_images
    except Exception:
        return

    orig_read_chartsheet = getattr(xl_reader.ExcelReader, "read_chartsheet", None)
    if orig_read_chartsheet is None or getattr(orig_read_chartsheet, "_patched_chartsheet", False):
        return

    def _safe_read_chartsheet(self, sheet, rel):
        try:
            return orig_read_chartsheet(self, sheet, rel)
        except AttributeError as exc:
            if "'list' object has no attribute 'find'" not in str(exc):
                raise
            sheet_path = rel.target
            rels_path = get_rels_path(sheet_path)
            rels = RelationshipList()
            if rels_path in self.valid_files:
                rels = get_dependents(self.archive, rels_path)
            with self.archive.open(sheet_path, "r") as src:
                node = fromstring(src.read())
            cs = Chartsheet.from_tree(node)
            cs._parent = self.wb
            cs.title = sheet.name
            self.wb._add_sheet(cs)
            for drel in rels.find(SpreadsheetDrawing._rel_type):
                charts, _ = find_images(self.archive, drel.target)
                for c in charts:
                    cs.add_chart(c)

    _safe_read_chartsheet._patched_chartsheet = True
    xl_reader.ExcelReader.read_chartsheet = _safe_read_chartsheet


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help"):
        sys.stdout.write(
            "usage: run_py.py <script.py> [script_args...]\n"
            "Runs a task-local Python script after configuring sys.path and os.uname() sandbox bootstrap.\n"
        )
        return 0 if args else 2

    script_arg, *rest = args
    try:
        rel = reject_windows_or_parent_path(script_arg, "script")
        cwd = Path.cwd().resolve()
        target = (cwd / rel).resolve()
        if not target.is_relative_to(cwd):
            raise ValueError(f"Script path must stay inside task directory: {script_arg!r}")
        if not target.is_file():
            raise ValueError(f"Script file not found: {script_arg!r}")
        if target.suffix.lower() != ".py":
            raise ValueError(f"Target must be a .py file: {script_arg!r}")
    except ValueError as exc:
        sys.stderr.write(f"run_py error: {exc}\n")
        return 2

    target_dir = str(target.parent)
    if target_dir not in sys.path:
        sys.path.insert(1, target_dir)

    _patch_openpyxl_chartsheet()
    sys.argv = [str(target), *rest]
    runpy.run_path(str(target), run_name="__main__")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
