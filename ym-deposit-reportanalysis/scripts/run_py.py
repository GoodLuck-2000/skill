"""Execute a task-directory or temporary Python script (or -c / stdin '-') with sandbox bootstrap applied."""

from __future__ import annotations

import builtins
from contextlib import redirect_stdout
import errno
import io
import os
from pathlib import Path
import runpy
import sys
import tempfile
import traceback

_SCRIPTS_DIR_PATH = Path(__file__).resolve().parent
_SCRIPTS_DIR = str(_SCRIPTS_DIR_PATH)
if _SCRIPTS_DIR not in sys.path:
    sys.path.append(_SCRIPTS_DIR)

from _bootstrap import bootstrap

bootstrap()

from xlsx_delivery import host_desktop_path_hint, reject_windows_or_parent_path, resolve_task_input_path

_TEMP_SUBDIR_NAMES = ("tmp", ".tmp", "temp", "_tmp", "scratch")
_CONTAINER_PREFIXES = ("workspace", "agent-workspace", "sandbox", "app")
_SKIP_WALK_DIRS = frozenset({
    ".venv",
    "venv",
    ".git",
    ".skills",
    "node_modules",
    "__pycache__",
    "output",
    "dist",
    "build",
    ".mypy_cache",
    ".pytest_cache",
})
_SKILL_PATH_MARKERS = frozenset({
    ".skills",
    "skills",
    "scripts",
    "ym-deposit-reportanalysis",
    "<skill-root>",
    "...",
})
_OS_NON_SKILL_ROOTS = frozenset({"etc", "usr", "var", "bin", "sbin", "lib", "lib64", "proc", "sys", "dev", "boot"})


def _patch_read_open() -> None:
    """Resolve Chinese/full-width punctuation mismatches on read-only open() when FileNotFoundError occurs."""
    orig_open = builtins.open
    if getattr(orig_open, "_patched_resolve_input", False):
        return

    def _safe_open(file, mode="r", buffering=-1, encoding=None, errors=None, newline=None, closefd=True, opener=None):
        try:
            return orig_open(
                file,
                mode,
                buffering=buffering,
                encoding=encoding,
                errors=errors,
                newline=newline,
                closefd=closefd,
                opener=opener,
            )
        except OSError as exc:
            if (
                exc.errno in (errno.ENOENT, errno.EINVAL)
                and isinstance(file, (str, os.PathLike))
                and isinstance(mode, str)
                and not any(flag in mode for flag in ("w", "a", "x", "+"))
            ):
                try:
                    resolved, resolved_label = resolve_task_input_path(file, "file")
                except ValueError:
                    resolved_label = None
                if resolved_label is not None and not resolved.is_absolute() and resolved.is_file():
                    return orig_open(
                        resolved,
                        mode,
                        buffering=buffering,
                        encoding=encoding,
                        errors=errors,
                        newline=newline,
                        closefd=closefd,
                        opener=opener,
                    )
            raise

    _safe_open._patched_resolve_input = True
    builtins.open = _safe_open
    io.open = _safe_open


def _patch_openpyxl_chartsheet() -> None:
    """Apply openpyxl runtime compatibility patches (chartsheet bug, Worksheet.max_col, filename resolution)."""
    try:
        import openpyxl
        from openpyxl.reader import excel as xl_reader
        from openpyxl.packaging.relationship import RelationshipList, get_rels_path, get_dependents
        from openpyxl.chartsheet import Chartsheet
        from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
        from openpyxl.xml.functions import fromstring
        from openpyxl.reader.drawings import find_images
        from openpyxl.worksheet.worksheet import Worksheet
        from openpyxl.worksheet._read_only import ReadOnlyWorksheet
    except Exception:
        return

    for ws_cls in (Worksheet, ReadOnlyWorksheet):
        if not hasattr(ws_cls, "max_col"):
            ws_cls.max_col = property(lambda self: self.max_column)

    orig_getitem = getattr(Worksheet, "__getitem__", None)
    if orig_getitem is not None and not getattr(orig_getitem, "_patched_safe_getitem", False):
        try:
            from openpyxl.cell.read_only import EMPTY_CELL
        except Exception:
            EMPTY_CELL = None

        def _safe_getitem(self, key):
            if (isinstance(key, int) and key <= 0) or (isinstance(key, str) and key.strip() == "0"):
                raise IndexError(
                    f"openpyxl row index must be >= 1 (got {key!r}); "
                    "use ws.cell(row=r, column=c).value or ws.iter_rows(values_only=True)"
                )
            try:
                return orig_getitem(self, key)
            except IndexError as exc:
                if "tuple index out of range" in str(exc) and EMPTY_CELL is not None:
                    ncols = max(1, min(int(getattr(self, "max_column", 1) or 1), 200))
                    return (EMPTY_CELL,) * ncols
                raise

        _safe_getitem._patched_safe_getitem = True
        Worksheet.__getitem__ = _safe_getitem
        ReadOnlyWorksheet.__getitem__ = _safe_getitem

    orig_load_workbook = getattr(openpyxl, "load_workbook", None)
    if orig_load_workbook is not None and not getattr(orig_load_workbook, "_patched_resolve_input", False):
        def _safe_load_workbook(filename, *args, **kwargs):
            if isinstance(filename, (str, os.PathLike)):
                try:
                    candidate = Path(filename)
                except OSError:
                    candidate = None
                if candidate is not None and not candidate.exists():
                    try:
                        resolved, resolved_label = resolve_task_input_path(filename, "workbook")
                        if resolved_label is not None and resolved.is_file():
                            filename = resolved
                    except ValueError:
                        pass
            return orig_load_workbook(filename, *args, **kwargs)

        _safe_load_workbook._patched_resolve_input = True
        openpyxl.load_workbook = _safe_load_workbook
        xl_reader.load_workbook = _safe_load_workbook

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


def _resolve_path_safe(raw: str) -> Path | None:
    if not raw or raw in (".",):
        return None
    try:
        return Path(raw).resolve()
    except OSError:
        return None


def _configure_sys_path(cwd: Path, script_dir: Path | None = None) -> None:
    """Keep stdlib and venv site-packages ahead of skill/cwd/temp dirs to avoid shadowing circular imports."""
    demoted_paths: list[Path] = [_SCRIPTS_DIR_PATH]
    for candidate in (script_dir, cwd):
        if candidate is not None:
            resolved = candidate.resolve()
            if resolved not in demoted_paths:
                demoted_paths.append(resolved)
    demoted_set = set(demoted_paths)

    front: list[str] = []
    seen_front: set[str] = set()
    for entry in sys.path:
        if entry in ("", "."):
            continue
        res = _resolve_path_safe(entry)
        if res is not None and res in demoted_set:
            continue
        if entry not in seen_front:
            seen_front.add(entry)
            front.append(entry)

    if Path(sys.prefix).resolve() != Path(sys.base_prefix).resolve():
        prefixes = {
            Path(sys.prefix).resolve(),
            Path(sys.base_prefix).resolve(),
            Path(sys.exec_prefix).resolve(),
        }
        core: list[str] = []
        extra: list[str] = []
        for entry in front:
            res = _resolve_path_safe(entry)
            if res is not None and any(res == p or res.is_relative_to(p) for p in prefixes):
                core.append(entry)
            else:
                extra.append(entry)
        front = [*core, *extra]

    tail: list[str] = []
    seen_tail = set(seen_front)
    for item in demoted_paths:
        text = str(item)
        if text not in seen_tail:
            seen_tail.add(text)
            tail.append(text)

    sys.path[:] = [*front, *tail]


def _builtin_scripts_map() -> dict[str, Path]:
    """Return mapping of runnable built-in skill script filename -> resolved path under scripts/."""
    scripts: dict[str, Path] = {}
    try:
        entries = sorted(_SCRIPTS_DIR_PATH.iterdir(), key=lambda p: p.name)
    except OSError:
        return scripts
    for entry in entries:
        if entry.is_file() and entry.suffix.lower() == ".py" and entry.name != "run_py.py":
            scripts[entry.name] = entry.resolve()
    return scripts


def _has_skill_path_marker(raw: str, parts: tuple[str, ...]) -> bool:
    if len(parts) < 2:
        return False
    parent_parts = parts[:-1]
    if not any(part in _SKILL_PATH_MARKERS for part in parent_parts):
        return False
    if raw.startswith("/") and parts[0] in _OS_NON_SKILL_ROOTS:
        return any(part in (".skills", "ym-deposit-reportanalysis", "<skill-root>") for part in parent_parts)
    return True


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


def _walk_cwd_for_script(
    cwd: Path,
    target_name: str | None = None,
    *,
    max_depth: int = 4,
    max_dirs: int = 500,
) -> list[Path]:
    """Bounded BFS inside cwd (excluding .venv/.git/.skills/output) to locate generated scripts."""
    queue: list[tuple[Path, int]] = [(cwd, 0)]
    visited_dirs: set[Path] = {cwd}
    matches: list[Path] = []
    seen_files: set[Path] = set()
    scanned = 0

    while queue and scanned < max_dirs:
        cur_dir, depth = queue.pop(0)
        scanned += 1
        try:
            entries = sorted(cur_dir.iterdir(), key=lambda p: p.name)
        except OSError:
            continue
        for entry in entries:
            try:
                resolved = entry.resolve()
            except OSError:
                continue
            if not resolved.is_relative_to(cwd):
                continue
            if entry.is_dir():
                if entry.name in _SKIP_WALK_DIRS or depth >= max_depth:
                    continue
                if resolved not in visited_dirs:
                    visited_dirs.add(resolved)
                    queue.append((resolved, depth + 1))
            elif entry.is_file():
                if target_name is None:
                    if entry.suffix.lower() == ".py" and resolved not in seen_files:
                        seen_files.add(resolved)
                        matches.append(resolved)
                elif entry.name == target_name and resolved not in seen_files:
                    seen_files.add(resolved)
                    matches.append(resolved)
    return matches


def _list_discovered_py_files(cwd: Path, limit: int = 10) -> list[str]:
    found = _walk_cwd_for_script(cwd, target_name=None, max_depth=3, max_dirs=200)
    rels = [p.relative_to(cwd).as_posix() for p in found]
    return sorted(rels, key=lambda r: (r.count("/"), r))[:limit]


def _discover_script_path(script_arg: str, cwd: Path) -> Path:
    """Resolve built-in skill scripts under scripts/ and locate model-generated scripts across cwd/temp."""
    rel = reject_windows_or_parent_path(script_arg, "script")
    raw = script_arg.strip()
    builtins_map = _builtin_scripts_map()
    target_name = rel.name
    raw_parts = Path(raw.lstrip("/")).parts if raw.startswith("/") else rel.parts

    # Tier 0a: symlinked/direct path that literally resolves to a built-in skill script in scripts/
    direct_resolved: Path | None = None
    if not rel.is_absolute():
        try:
            cand = (cwd / rel).resolve()
            if cand.is_file():
                direct_resolved = cand
        except OSError:
            direct_resolved = None
    elif raw.startswith("/"):
        try:
            cand = Path(raw).resolve()
            if cand.is_file():
                direct_resolved = cand
        except OSError:
            direct_resolved = None

    if (
        direct_resolved is not None
        and direct_resolved.parent == _SCRIPTS_DIR_PATH
        and direct_resolved.name in builtins_map
    ):
        return builtins_map[direct_resolved.name]

    # Tier 1: explicit relative path strictly inside cwd (user-written file takes precedence for workspace paths)
    if direct_resolved is not None and not rel.is_absolute() and direct_resolved.is_relative_to(cwd):
        return direct_resolved

    # Tier 0b: explicit skill-root / .skills / <skill-root> path pointing to a built-in script
    if _has_skill_path_marker(raw, raw_parts):
        if target_name in builtins_map:
            return builtins_map[target_name]
        if any(p in (".skills", "<skill-root>", "ym-deposit-reportanalysis", "...") for p in raw_parts[:-1]):
            raise ValueError(
                f"Built-in skill script not found: {script_arg!r}; "
                f"available built-in scripts under <skill-root>/scripts/: {sorted(builtins_map)}"
            )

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

    # Tier 3: probe cwd root, local temp subdirectories, and bounded workspace tree by filename
    if target_name and target_name not in (".", ".."):
        cwd_matches: list[Path] = []
        seen_cwd: set[Path] = set()
        for folder in _iter_cwd_temp_dirs(cwd):
            cand = (folder / target_name).resolve()
            if cand.is_relative_to(cwd) and cand.is_file() and cand not in seen_cwd:
                seen_cwd.add(cand)
                cwd_matches.append(cand)
        if not cwd_matches:
            cwd_matches = _walk_cwd_for_script(cwd, target_name)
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
        for idx, part in enumerate(raw_parts):
            if part in ("tmp", ".tmp", "temp") and idx < len(raw_parts) - 1:
                temp_sub = Path(*raw_parts[idx + 1 :])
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

    # Tier 5: bare built-in skill script name (e.g. `inspect_xlsx.py` or `scripts/inspect_xlsx.py`)
    if not raw.startswith("/") and target_name in builtins_map and (len(rel.parts) == 1 or rel.parts[0] == "scripts"):
        return builtins_map[target_name]

    discovered = _list_discovered_py_files(cwd)
    discovered_hint = f"; existing workspace .py files: {discovered}" if discovered else ""
    host_hint = host_desktop_path_hint(script_arg)
    if host_hint:
        host_hint = (
            f"{host_hint}; do NOT use write_file with host/absolute paths—create temp scripts in execute via "
            "\"run_py.py - <<'PY' ... PY\" or \"mkdir -p ./tmp && cat <<'PY' > ./tmp/step.py\" and check with ls -la ./ ./tmp/"
        )
    if raw.startswith("/"):
        raise ValueError(
            f"Script path must stay inside task directory or temp directory: {script_arg!r}{discovered_hint}{host_hint}; "
            'place scripts under ./ or ./tmp/, or use run_py.py - <<\'PY\' ... PY'
        )
    raise ValueError(
        f"Script file not found: {script_arg!r}{discovered_hint}{host_hint}; "
        'check the real path with ls before calling, place scripts under ./ or ./tmp/, or use run_py.py - <<\'PY\' ... PY'
    )


def _syntax_error_hint(exc: SyntaxError, code_str: str = "") -> str:
    """Return a targeted SyntaxError hint tailored to backslash f-string vs unclosed expression issues."""
    msg = str(exc)
    if "line continuation" in msg or "f-string" in msg or '\\"' in code_str or "\\'" in code_str:
        return (
            "run_py hint: Avoid backslash quote escapes inside f-strings or double-quoted shell strings "
            "(e.g. f\"{d[\\\"row\\\"]}\"); use a single-quoted heredoc instead: run_py.py - <<'PY' ... PY\n"
        )
    if any(tok in msg for tok in ("never closed", "unterminated", "unexpected EOF", "EOL while scanning")):
        return (
            "run_py hint: Unclosed bracket/quote or truncated long inline expression; split multi-line code "
            "into a single-quoted heredoc (run_py.py - <<'PY' ... PY) or ./tmp/step.py.\n"
        )
    return "run_py hint: For complex logic, prefer a clean multi-line script via run_py.py - <<'PY' ... PY or ./tmp/step.py.\n"


def _emit_partial_import_hint(exc: ImportError, cwd: Path, script_dir: Path | None = None) -> None:
    msg = str(exc)
    if "partially initialized module" not in msg:
        return
    mod = getattr(exc, "name", None) or "module"
    shadows: list[str] = []
    for folder in filter(None, [script_dir, cwd]):
        cand = folder / f"{mod}.py"
        if cand.is_file():
            shadows.append(cand.as_posix())
    if shadows:
        sys.stderr.write(
            f"run_py hint: Local file(s) {shadows} shadow third-party/stdlib module {mod!r}; "
            f"rename them (never name scripts {mod}.py).\n"
        )
    else:
        sys.stderr.write(
            f"run_py hint: Circular import while loading {mod!r}; always invoke scripts via "
            "\"<skill-root>/scripts/.venv/bin/python\" -I -B \"<skill-root>/scripts/run_py.py\" "
            "and avoid naming local scripts after packages (e.g. pandas.py, testing.py, test.py).\n"
        )


def _handle_system_exit(exc: SystemExit) -> int:
    code = exc.code
    if code is None:
        return 0
    if isinstance(code, int):
        return code
    sys.stderr.write(f"{code}\n")
    return 1


_DEFAULT_MAX_STDOUT_CHARS = 20000


class _CapturedStdout(io.StringIO):
    def __init__(self, orig_stdout) -> None:
        super().__init__()
        self._orig_encoding = getattr(orig_stdout, "encoding", None) or "utf-8"
        self._orig_errors = getattr(orig_stdout, "errors", None) or "replace"

    @property
    def encoding(self) -> str:
        return self._orig_encoding

    @property
    def errors(self) -> str:
        return self._orig_errors


def _resolve_max_stdout_chars() -> int:
    raw = os.environ.get("RUN_PY_MAX_STDOUT_CHARS")
    if raw is None or not raw.strip():
        return _DEFAULT_MAX_STDOUT_CHARS
    try:
        return int(raw.strip())
    except ValueError:
        return _DEFAULT_MAX_STDOUT_CHARS


def _emit_with_stdout_cap(runner) -> int:
    limit = _resolve_max_stdout_chars()
    if limit <= 0:
        return runner()
    orig_stdout = sys.stdout
    buf = _CapturedStdout(orig_stdout)
    try:
        with redirect_stdout(buf):
            return runner()
    finally:
        out = buf.getvalue()
        if len(out) <= limit:
            orig_stdout.write(out)
        else:
            half = max(1, (limit - 220) // 2)
            omitted = len(out) - 2 * half
            notice = (
                f"\n... [run_py truncated {omitted} chars of {len(out)} stdout to protect agent context "
                "and prevent compaction overflow; print only summary totals instead of full tables] ...\n"
            )
            orig_stdout.write(out[:half] + notice + out[-half:])


def _exec_inline_source(code_str: str, filename_label: str, argv0: str, rest: list[str], cwd: Path) -> int:
    """Compile and run -c / stdin Python code with targeted diagnostics on SyntaxError/ImportError."""
    sys.argv = [argv0, *rest]
    try:
        compiled = compile(code_str, filename_label, "exec")
    except SyntaxError as exc:
        traceback.print_exception(type(exc), exc, exc.__traceback__, file=sys.stderr)
        sys.stderr.write(_syntax_error_hint(exc, code_str))
        return 1

    def _run() -> int:
        try:
            exec(compiled, {"__name__": "__main__", "__file__": filename_label, "__package__": None})
        except SystemExit as exc:
            return _handle_system_exit(exc)
        except ImportError as exc:
            _emit_partial_import_hint(exc, cwd)
            raise
        return 0

    return _emit_with_stdout_cap(_run)


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help"):
        sys.stdout.write(
            "usage: run_py.py <script.py> [script_args...] | run_py.py -c <code> [script_args...] | run_py.py - [script_args...]\n"
            "Runs a task-local/temp Python script, built-in skill script, -c code, or stdin ('-') after configuring sys.path and sandbox patches.\n"
        )
        return 0 if args else 2

    cwd = Path.cwd().resolve()
    _configure_sys_path(cwd)
    _patch_read_open()
    _patch_openpyxl_chartsheet()

    if args[0] == "-c":
        if len(args) < 2:
            sys.stderr.write("run_py error: -c requires an inline Python code string\n")
            return 2
        return _exec_inline_source(args[1], "<run_py -c>", "-c", args[2:], cwd)

    if args[0] == "-":
        return _exec_inline_source(sys.stdin.read(), "<run_py stdin>", "-", args[1:], cwd)

    script_arg, *rest = args
    try:
        target = _discover_script_path(script_arg, cwd)
        if target.suffix.lower() != ".py":
            raise ValueError(f"Target must be a .py file: {script_arg!r}")
    except ValueError as exc:
        sys.stderr.write(f"run_py error: {exc}\n")
        return 2

    _configure_sys_path(cwd, target.parent)
    sys.argv = [str(target), *rest]

    def _run_file() -> int:
        try:
            runpy.run_path(str(target), run_name="__main__")
        except SystemExit as exc:
            return _handle_system_exit(exc)
        except SyntaxError as exc:
            traceback.print_exception(type(exc), exc, exc.__traceback__, file=sys.stderr)
            sys.stderr.write(_syntax_error_hint(exc))
            return 1
        except ImportError as exc:
            _emit_partial_import_hint(exc, cwd, target.parent)
            raise
        return 0

    return _emit_with_stdout_cap(_run_file)


if __name__ == "__main__":
    raise SystemExit(main())
