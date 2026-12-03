"""Execute a task-directory or temporary Python script (or -c inline code) with sandbox bootstrap applied."""

from __future__ import annotations

import os
from pathlib import Path
import runpy
import sys
import tempfile

_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.insert(0, _SCRIPTS_DIR)

from _bootstrap import bootstrap

bootstrap()

from xlsx_delivery import reject_windows_or_parent_path

_TEMP_SUBDIR_NAMES = ("tmp", ".tmp", "temp", "_tmp", "scratch")
_CONTAINER_PREFIXES = ("workspace", "agent-workspace", "sandbox", "app")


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


def _ensure_sys_path(entry: Path) -> None:
    resolved = str(entry)
    if resolved not in sys.path:
        sys.path.insert(1, resolved)


def _collect_temp_roots() -> list[Path]:
    """Collect deduplicated existing OS/environment temp directories."""
    roots: list[Path] = []
    candidates = [
        os.environ.get("TMPDIR"),
        os.environ.get("TEMP"),
        os.environ.get("TMP"),
        tempfile.gettempdir(),
        "/tmp",
    ]
    for raw_dir in candidates:
        if not raw_dir:
            continue
        try:
            resolved = Path(raw_dir).resolve()
        except OSError:
            continue
        if resolved.is_dir() and resolved not in roots:
            roots.append(resolved)
    return roots


def _candidate_subpaths_for_cwd(raw: str) -> list[Path]:
    """Build relative subpaths inside cwd from a virtual-root path such as /tmp/a.py."""
    stripped = raw.lstrip("/")
    if not stripped:
        return []
    base = Path(stripped)
    out: list[Path] = [base]
    parts = base.parts
    if parts and parts[0] in _CONTAINER_PREFIXES and len(parts) > 1:
        out.append(Path(*parts[1:]))
    for idx, part in enumerate(parts):
        if part in _TEMP_SUBDIR_NAMES and idx < len(parts) - 1:
            out.append(Path(*parts[idx:]))
    # Preserve order while deduplicating
    seen: set[Path] = set()
    unique: list[Path] = []
    for item in out:
        if item not in seen:
            seen.add(item)
            unique.append(item)
    return unique


def _iter_cwd_temp_dirs(cwd: Path) -> list[Path]:
    """Return task root plus existing temp subdirectories (depth <= 1 inside temp folders)."""
    dirs: list[Path] = [cwd]
    for name in _TEMP_SUBDIR_NAMES:
        sub = (cwd / name).resolve()
        if sub.is_dir() and sub.is_relative_to(cwd):
            dirs.append(sub)
            try:
                children = sorted(sub.iterdir(), key=lambda p: p.name)
            except OSError:
                children = []
            for child in children:
                try:
                    c_res = child.resolve()
                except OSError:
                    continue
                if c_res.is_dir() and c_res.is_relative_to(cwd):
                    dirs.append(c_res)
    return dirs


def _discover_script_path(script_arg: str, cwd: Path) -> Path:
    """Resolve script_arg across cwd, mapped virtual-root ./tmp, cwd temp dirs, and OS temp dirs."""
    rel = reject_windows_or_parent_path(script_arg, "script")
    raw = script_arg.strip()

    # Tier 1: explicit relative path under cwd
    if not rel.is_absolute():
        direct = (cwd / rel).resolve()
        if direct.is_relative_to(cwd) and direct.is_file():
            return direct

    temp_roots = _collect_temp_roots()
    abs_cand: Path | None = None

    # Tier 2: virtual leading '/' mapped into cwd (e.g. /tmp/foo.py -> ./tmp/foo.py)
    if raw.startswith("/"):
        for sub in _candidate_subpaths_for_cwd(raw):
            if ".." in sub.parts:
                continue
            cand = (cwd / sub).resolve()
            if cand.is_relative_to(cwd) and cand.is_file():
                return cand
        # Exact path in OS/env temp roots (before basename scanning in cwd)
        try:
            abs_cand = Path(raw).resolve()
        except OSError:
            abs_cand = None
        if abs_cand is not None and any(abs_cand.is_relative_to(tr) for tr in temp_roots) and abs_cand.is_file():
            return abs_cand

    # Tier 3: probe cwd root and local temp subdirectories by target filename
    target_name = rel.name
    if target_name and target_name not in (".", ".."):
        cwd_matches: list[Path] = []
        seen_cwd: set[Path] = set()
        for folder in _iter_cwd_temp_dirs(cwd):
            cand = (folder / target_name).resolve()
            if cand.is_relative_to(cwd) and cand.is_file() and cand not in seen_cwd:
                seen_cwd.add(cand)
                cwd_matches.append(cand)
        if len(cwd_matches) == 1:
            return cwd_matches[0]
        if len(cwd_matches) > 1:
            rels = [m.relative_to(cwd).as_posix() for m in cwd_matches]
            raise ValueError(
                f"Ambiguous script path {script_arg!r}; found multiple matches in task directory: {rels}"
            )

    # Tier 4: probe OS / environment temp directories by subpath or filename
    allow_temp_name_probe = (
        (not raw.startswith("/"))
        or raw.startswith(("/tmp/", "/var/tmp/"))
        or (abs_cand is not None and any(abs_cand.is_relative_to(tr) for tr in temp_roots))
    )
    if allow_temp_name_probe and target_name and target_name not in (".", ".."):
        temp_sub = None
        parts = Path(raw.lstrip("/")).parts if raw.startswith("/") else rel.parts
        for idx, part in enumerate(parts):
            if part in ("tmp", ".tmp", "temp") and idx < len(parts) - 1:
                temp_sub = Path(*parts[idx + 1 :])
                break
        temp_matches: list[Path] = []
        seen_temp: set[Path] = set()
        for tr in temp_roots:
            probes = ([tr / temp_sub] if temp_sub is not None else []) + [tr / target_name]
            for probe in probes:
                cand = probe.resolve()
                if cand.is_relative_to(tr) and cand.is_file() and cand not in seen_temp:
                    seen_temp.add(cand)
                    temp_matches.append(cand)
        if len(temp_matches) == 1:
            return temp_matches[0]
        if len(temp_matches) > 1:
            raise ValueError(
                f"Ambiguous temp script {script_arg!r}; found multiple matches: {[str(m) for m in temp_matches]}"
            )

    if raw.startswith("/"):
        raise ValueError(
            f"Script path must stay inside task directory or temp directory: {script_arg!r}; "
            'place scripts under ./ or ./tmp/, or use run_py.py -c "..."'
        )
    raise ValueError(
        f"Script file not found: {script_arg!r}; "
        'place scripts under ./ or ./tmp/, or use run_py.py -c "..."'
    )


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help"):
        sys.stdout.write(
            "usage: run_py.py <script.py> [script_args...] | run_py.py -c <code> [script_args...]\n"
            "Runs a task-local/temp Python script or inline code after configuring sys.path and os.uname() bootstrap.\n"
        )
        return 0 if args else 2

    cwd = Path.cwd().resolve()
    _ensure_sys_path(cwd)
    _patch_openpyxl_chartsheet()

    if args[0] == "-c":
        if len(args) < 2:
            sys.stderr.write("run_py error: -c requires an inline Python code string\n")
            return 2
        code_str, *rest = args[1:]
        sys.argv = ["-c", *rest]
        compiled = compile(code_str, "<run_py -c>", "exec")
        exec(compiled, {"__name__": "__main__", "__file__": "<string>", "__package__": None})
        return 0

    script_arg, *rest = args
    try:
        target = _discover_script_path(script_arg, cwd)
        if target.suffix.lower() != ".py":
            raise ValueError(f"Target must be a .py file: {script_arg!r}")
    except ValueError as exc:
        sys.stderr.write(f"run_py error: {exc}\n")
        return 2

    _ensure_sys_path(target.parent)
    sys.argv = [str(target), *rest]
    runpy.run_path(str(target), run_name="__main__")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
