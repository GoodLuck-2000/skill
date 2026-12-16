"""Execute a task-directory or temporary Python script (or -c / stdin '-') with sandbox bootstrap applied."""

from __future__ import annotations

import atexit
import builtins
from contextlib import redirect_stdout
import errno
import importlib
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

from _bootstrap import bootstrap  # pylint: disable=wrong-import-position
from _et_compat import COMPAT_EXCEL_SUFFIXES, WPS_EXCEL_SUFFIXES, PreparedETWorkbook, prepare_et_workbook, rebuild_ooxml_et_via_xml_fallback  # pylint: disable=wrong-import-position
from xlsx_delivery import (  # pylint: disable=wrong-import-position
    EXCEL_SUFFIXES,
    host_desktop_path_hint,
    register_runtime_input,
    reject_windows_or_parent_path,
    resolve_task_input_path,
)

bootstrap()

_EXCEL_EXTENSIONS = frozenset({".xlsx", ".xlsm", ".xltx", ".xls", ".et", ".ett"})
_PREEXISTING_EXCEL_FILES: set[Path] = set()
_OPENED_EXCEL_SOURCES: set[Path] = set()
_CREATED_EXCEL_IN_PROCESS: set[Path] = set()
_PATCHED_REFS: dict[str, object] = {}
_ET_PROCESS_CACHE: dict[tuple[Path, int, int], PreparedETWorkbook] = {}
_ET_ATEXIT_REGISTERED = False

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


def _resolve_abs_for_guard(path_arg: str | os.PathLike, cwd: Path | None = None) -> Path | None:
    try:
        raw = os.fspath(path_arg)
    except TypeError:
        return None
    if not raw:
        return None
    p = Path(raw)
    try:
        if not p.is_absolute():
            p = (cwd or Path.cwd()) / p
        return p.resolve()
    except OSError:
        return None


def _snapshot_preexisting_excel_files(cwd: Path) -> None:
    """Record existing task-root Excel files at startup so scripts cannot overwrite uploaded inputs/templates."""
    _PREEXISTING_EXCEL_FILES.clear()
    _OPENED_EXCEL_SOURCES.clear()
    _CREATED_EXCEL_IN_PROCESS.clear()
    try:
        entries = list(cwd.iterdir())
    except OSError:
        return
    for entry in entries:
        try:
            if entry.is_file() and entry.suffix.lower() in _EXCEL_EXTENSIONS:
                _PREEXISTING_EXCEL_FILES.add(entry.resolve())
        except OSError:
            continue


def _raise_inplace_overwrite_error(target_abs: Path, via: str) -> None:
    suf = target_abs.suffix if target_abs.suffix.lower() in EXCEL_SUFFIXES else ".xlsx"
    suggested = f"{target_abs.stem}_已填充{suf}"
    raise PermissionError(
        f"Refusing in-place overwrite of uploaded/existing workbook {target_abs.name!r} via {via}: "
        "uploaded templates and data sources in ./ must stay untouched. "
        f"Save to a NEW filename in ./ (for example {suggested!r}) via "
        f"xlsx_delivery.save_workbook_delivery(wb, {suggested!r}, source_path={target_abs.name!r}, protected_inputs=[...])."
    )


def _guard_excel_write(file, mode) -> None:
    if not isinstance(file, (str, os.PathLike)) or not isinstance(mode, str):
        return
    if not any(flag in mode for flag in ("w", "a", "x", "+")):
        return
    target_abs = _resolve_abs_for_guard(file)
    if (
        target_abs is not None
        and target_abs.suffix.lower() in _EXCEL_EXTENSIONS
        and target_abs not in _CREATED_EXCEL_IN_PROCESS
        and (target_abs in _PREEXISTING_EXCEL_FILES or target_abs in _OPENED_EXCEL_SOURCES)
    ):
        _raise_inplace_overwrite_error(target_abs, f"open(..., mode={mode!r})")


def _record_excel_read(path_arg) -> None:
    if not isinstance(path_arg, (str, os.PathLike)):
        return
    opened_abs = _resolve_abs_for_guard(path_arg)
    if (
        opened_abs is not None
        and opened_abs.suffix.lower() in _EXCEL_EXTENSIONS
        and opened_abs not in _CREATED_EXCEL_IN_PROCESS
        and opened_abs.is_file()
    ):
        _OPENED_EXCEL_SOURCES.add(opened_abs)
        register_runtime_input(opened_abs)


def _patch_read_open() -> None:
    """Resolve smart-quote mismatches on read open() and guard pre-existing/loaded Excel files on write open()."""
    orig_open = builtins.open
    if orig_open is _PATCHED_REFS.get("open"):
        return

    def _safe_open(file, *args, **kwargs):
        mode = args[0] if args else kwargs.get("mode", "r")
        _guard_excel_write(file, mode)
        is_read_str = isinstance(file, (str, os.PathLike)) and isinstance(mode, str) and not any(
            flag in mode for flag in ("w", "a", "x", "+")
        )
        try:
            handle = orig_open(file, *args, **kwargs)
            if is_read_str:
                _record_excel_read(file)
            return handle
        except OSError as exc:
            if exc.errno in (errno.ENOENT, errno.EINVAL) and is_read_str:
                try:
                    resolved, resolved_label = resolve_task_input_path(file, "file")
                except ValueError:
                    resolved_label = None
                if resolved_label is not None and not resolved.is_absolute() and resolved.is_file():
                    handle = orig_open(resolved, *args, **kwargs)
                    _record_excel_read(resolved)
                    return handle
            raise

    _PATCHED_REFS["open"] = _safe_open
    builtins.open = _safe_open
    io.open = _safe_open


def _import_openpyxl_internals() -> dict[str, object] | None:
    try:
        rel_mod = importlib.import_module("openpyxl.packaging.relationship")
        return {
            "openpyxl": importlib.import_module("openpyxl"),
            "xl_reader": importlib.import_module("openpyxl.reader.excel"),
            "Workbook": importlib.import_module("openpyxl.workbook.workbook").Workbook,
            "RelationshipList": rel_mod.RelationshipList,
            "get_rels_path": rel_mod.get_rels_path,
            "get_dependents": rel_mod.get_dependents,
            "Chartsheet": importlib.import_module("openpyxl.chartsheet").Chartsheet,
            "SpreadsheetDrawing": importlib.import_module("openpyxl.drawing.spreadsheet_drawing").SpreadsheetDrawing,
            "fromstring": importlib.import_module("openpyxl.xml.functions").fromstring,
            "find_images": importlib.import_module("openpyxl.reader.drawings").find_images,
            "Worksheet": importlib.import_module("openpyxl.worksheet.worksheet").Worksheet,
            "ReadOnlyWorksheet": importlib.import_module("openpyxl.worksheet._read_only").ReadOnlyWorksheet,
        }
    except (ImportError, AttributeError, OSError):
        return None


def _patch_worksheet_compat(ws_cls, ro_cls) -> None:
    for cls in (ws_cls, ro_cls):
        if not hasattr(cls, "max_col"):
            cls.max_col = property(lambda self: self.max_column)
    orig_getitem = getattr(ws_cls, "__getitem__", None)
    if orig_getitem is None or orig_getitem is _PATCHED_REFS.get("ws_getitem"):
        return
    try:
        empty_cell = importlib.import_module("openpyxl.cell.read_only").EMPTY_CELL
    except (ImportError, AttributeError):
        empty_cell = None

    def _safe_getitem(self, key):
        if (isinstance(key, int) and key <= 0) or (isinstance(key, str) and key.strip() == "0"):
            raise IndexError(
                f"openpyxl row index must be >= 1 (got {key!r}); "
                "use ws.cell(row=r, column=c).value or ws.iter_rows(values_only=True)"
            )
        try:
            return orig_getitem(self, key)
        except IndexError as exc:
            if "tuple index out of range" in str(exc) and empty_cell is not None:
                ncols = max(1, min(int(getattr(self, "max_column", 1) or 1), 200))
                return (empty_cell,) * ncols
            raise

    _PATCHED_REFS["ws_getitem"] = _safe_getitem
    ws_cls.__getitem__ = _safe_getitem
    ro_cls.__getitem__ = _safe_getitem


def _cleanup_et_cache() -> None:
    for prep in list(_ET_PROCESS_CACHE.values()):
        prep.cleanup()
    _ET_PROCESS_CACHE.clear()


def _materialize_et_cached(resolved_path: Path) -> PreparedETWorkbook:
    global _ET_ATEXIT_REGISTERED  # pylint: disable=global-statement
    if not _ET_ATEXIT_REGISTERED:
        atexit.register(_cleanup_et_cache)
        _ET_ATEXIT_REGISTERED = True
    stat_res = resolved_path.stat()
    key = (resolved_path, stat_res.st_mtime_ns, stat_res.st_size)
    cached = _ET_PROCESS_CACHE.get(key)
    if cached is not None and cached.path.is_file():
        return cached
    prep = prepare_et_workbook(resolved_path, for_edit=False)
    _ET_PROCESS_CACHE[key] = prep
    return prep


def _resolve_existing_workbook_path(filename):
    if not isinstance(filename, (str, os.PathLike)):
        return filename, None
    try:
        cand_exists = Path(filename).exists()
    except OSError:
        cand_exists = True
    actual = filename
    if not cand_exists:
        try:
            resolved, resolved_label = resolve_task_input_path(filename, "workbook")
            if resolved_label is not None and resolved.is_file():
                actual = resolved
        except ValueError:
            pass
    return actual, _resolve_abs_for_guard(actual)


def _patch_load_workbook(openpyxl_mod, xl_reader) -> None:
    orig_load = getattr(openpyxl_mod, "load_workbook", None)
    if orig_load is None or orig_load is _PATCHED_REFS.get("load_workbook"):
        return

    def _safe_load_workbook(filename, *args, **kwargs):
        actual_filename, orig_abs = _resolve_existing_workbook_path(filename)
        load_target = actual_filename
        lossy_et = False
        prep_ref = None
        if orig_abs is not None and orig_abs.suffix.lower() in COMPAT_EXCEL_SUFFIXES and orig_abs.is_file():
            prep_ref = _materialize_et_cached(orig_abs)
            load_target = prep_ref.path
            lossy_et = prep_ref.lossy
        try:
            wb = orig_load(load_target, *args, **kwargs)
        except Exception:
            if prep_ref is not None and prep_ref.kind == "ooxml_zip":
                rebuilt = rebuild_ooxml_et_via_xml_fallback(orig_abs, prep_ref.path)
                if rebuilt is not None:
                    _ET_PROCESS_CACHE[(orig_abs, "xml_rebuild")] = rebuilt
                    lossy_et = True
                    wb = orig_load(rebuilt.path, *args, **kwargs)
                else:
                    raise
            else:
                raise
        if orig_abs is not None and orig_abs not in _CREATED_EXCEL_IN_PROCESS and orig_abs.is_file():
            _OPENED_EXCEL_SOURCES.add(orig_abs)
            register_runtime_input(orig_abs)
            try:
                setattr(wb, "_xlsx_source_path", orig_abs)
                if lossy_et:
                    setattr(wb, "_et_lossy_conversion", True)
            except (AttributeError, TypeError):
                pass
        return wb

    _PATCHED_REFS["load_workbook"] = _safe_load_workbook
    openpyxl_mod.load_workbook = _safe_load_workbook
    xl_reader.load_workbook = _safe_load_workbook


def _patch_pandas_read_excel() -> None:
    try:
        pd_mod = importlib.import_module("pandas")
    except (ImportError, OSError):
        return
    orig_read = getattr(pd_mod, "read_excel", None)
    if orig_read is None or orig_read is _PATCHED_REFS.get("pd_read_excel"):
        return

    def _safe_read_excel(*args, **kwargs):
        io_arg = args[0] if args else kwargs.get("io")
        actual_io, orig_abs = _resolve_existing_workbook_path(io_arg)
        new_args = args
        if orig_abs is not None and orig_abs.is_file():
            _OPENED_EXCEL_SOURCES.add(orig_abs)
            register_runtime_input(orig_abs)
            replacement = actual_io
            if orig_abs.suffix.lower() in COMPAT_EXCEL_SUFFIXES:
                replacement = str(_materialize_et_cached(orig_abs).path)
            if args:
                new_args = (replacement, *args[1:])
            elif "io" in kwargs:
                kwargs = {**kwargs, "io": replacement}
        try:
            return orig_read(*new_args, **kwargs)
        except Exception:
            if orig_abs is not None and orig_abs.suffix.lower() in COMPAT_EXCEL_SUFFIXES and orig_abs.is_file():
                prep_ref = _materialize_et_cached(orig_abs)
                if prep_ref.kind == "ooxml_zip":
                    rebuilt = rebuild_ooxml_et_via_xml_fallback(orig_abs, prep_ref.path)
                    if rebuilt is not None:
                        _ET_PROCESS_CACHE[(orig_abs, "xml_rebuild")] = rebuilt
                        fb_args = (str(rebuilt.path), *args[1:]) if args else new_args
                        fb_kwargs = {**kwargs, "io": str(rebuilt.path)} if (not args and "io" in kwargs) else kwargs
                        return orig_read(*fb_args, **fb_kwargs)
            raise

    _PATCHED_REFS["pd_read_excel"] = _safe_read_excel
    pd_mod.read_excel = _safe_read_excel


def _patch_workbook_save(workbook_cls) -> None:
    orig_save = getattr(workbook_cls, "save", None)
    if orig_save is None or orig_save is _PATCHED_REFS.get("wb_save"):
        return

    def _safe_wb_save(self, filename):
        target_abs = _resolve_abs_for_guard(filename) if isinstance(filename, (str, os.PathLike)) else None
        if target_abs is not None and target_abs not in _CREATED_EXCEL_IN_PROCESS:
            src_attr = getattr(self, "_xlsx_source_path", None)
            matches_self = False
            if src_attr is not None:
                try:
                    matches_self = Path(src_attr).resolve() == target_abs
                except OSError:
                    matches_self = False
            if matches_self or target_abs in _OPENED_EXCEL_SOURCES or target_abs in _PREEXISTING_EXCEL_FILES:
                _raise_inplace_overwrite_error(target_abs, "Workbook.save()")
        orig_save(self, filename)
        if target_abs is not None:
            _CREATED_EXCEL_IN_PROCESS.add(target_abs)

    _PATCHED_REFS["wb_save"] = _safe_wb_save
    workbook_cls.save = _safe_wb_save


def _patch_chartsheet_reader(xl_reader, mods: dict[str, object]) -> None:
    orig_read = getattr(xl_reader.ExcelReader, "read_chartsheet", None)
    if orig_read is None or orig_read is _PATCHED_REFS.get("read_chartsheet"):
        return

    def _safe_read_chartsheet(self, sheet, rel):
        try:
            return orig_read(self, sheet, rel)
        except AttributeError as exc:
            if "'list' object has no attribute 'find'" not in str(exc):
                raise
            sheet_path = rel.target
            rels_path = mods["get_rels_path"](sheet_path)
            rels = mods["get_dependents"](self.archive, rels_path) if rels_path in self.valid_files else mods["RelationshipList"]()
            with self.archive.open(sheet_path, "r") as src:
                node = mods["fromstring"](src.read())
            cs = mods["Chartsheet"].from_tree(node)
            setattr(cs, "_parent", self.wb)
            cs.title = sheet.name
            getattr(self.wb, "_add_sheet")(cs)
            rel_type = getattr(mods["SpreadsheetDrawing"], "_rel_type")
            for drel in rels.find(rel_type):
                charts, _ = mods["find_images"](self.archive, drel.target)
                for chart_obj in charts:
                    cs.add_chart(chart_obj)
            return None

    _PATCHED_REFS["read_chartsheet"] = _safe_read_chartsheet
    xl_reader.ExcelReader.read_chartsheet = _safe_read_chartsheet


def _patch_openpyxl_chartsheet() -> None:
    """Apply openpyxl runtime compatibility patches (chartsheet bug, Worksheet.max_col, filename & save guards)."""
    mods = _import_openpyxl_internals()
    if mods is None:
        return
    _patch_worksheet_compat(mods["Worksheet"], mods["ReadOnlyWorksheet"])
    _patch_load_workbook(mods["openpyxl"], mods["xl_reader"])
    _patch_workbook_save(mods["Workbook"])
    _patch_chartsheet_reader(mods["xl_reader"], mods)


def _apply_runtime_patches() -> None:
    _patch_read_open()
    _patch_openpyxl_chartsheet()
    _patch_pandas_read_excel()


def _resolve_path_safe(raw: str) -> Path | None:
    if not raw or raw in (".",):
        return None
    try:
        return Path(raw).resolve()
    except OSError:
        return None


def _prioritize_venv_paths(front: list[str]) -> list[str]:
    if Path(sys.prefix).resolve() == Path(sys.base_prefix).resolve():
        return front
    prefixes = {Path(sys.prefix).resolve(), Path(sys.base_prefix).resolve(), Path(sys.exec_prefix).resolve()}
    core: list[str] = []
    extra: list[str] = []
    for entry in front:
        res = _resolve_path_safe(entry)
        if res is not None and any(res == p or res.is_relative_to(p) for p in prefixes):
            core.append(entry)
        else:
            extra.append(entry)
    return [*core, *extra]


def _configure_sys_path(cwd: Path, script_dir: Path | None = None) -> None:
    """Keep stdlib and venv site-packages ahead of skill/cwd/temp dirs to avoid shadowing circular imports."""
    demoted_paths: list[Path] = [_SCRIPTS_DIR_PATH]
    for candidate in (script_dir, cwd):
        if candidate is not None and candidate.resolve() not in demoted_paths:
            demoted_paths.append(candidate.resolve())
    demoted_set = set(demoted_paths)

    front: list[str] = []
    seen: set[str] = set()
    for entry in sys.path:
        if entry in ("", ".") or entry in seen:
            continue
        res = _resolve_path_safe(entry)
        if res is not None and res in demoted_set:
            continue
        seen.add(entry)
        front.append(entry)

    front = _prioritize_venv_paths(front)
    tail = [str(item) for item in demoted_paths if str(item) not in seen]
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


def _resolve_direct_or_builtin(script_arg: str, raw: str, rel: Path, cwd: Path, builtins_map: dict[str, Path]) -> Path | None:
    direct_resolved: Path | None = None
    try:
        cand = Path(raw).resolve() if raw.startswith("/") else (cwd / rel).resolve()
        if cand.is_file():
            direct_resolved = cand
    except OSError:
        direct_resolved = None

    if direct_resolved is not None and direct_resolved.parent == _SCRIPTS_DIR_PATH and direct_resolved.name in builtins_map:
        return builtins_map[direct_resolved.name]
    if direct_resolved is not None and not rel.is_absolute() and direct_resolved.is_relative_to(cwd):
        return direct_resolved

    raw_parts = Path(raw.lstrip("/")).parts if raw.startswith("/") else rel.parts
    if _has_skill_path_marker(raw, raw_parts):
        if rel.name in builtins_map:
            return builtins_map[rel.name]
        if any(p in (".skills", "<skill-root>", "ym-deposit-reportanalysis", "...") for p in raw_parts[:-1]):
            raise ValueError(
                f"Built-in skill script not found: {script_arg!r}; "
                f"available built-in scripts under <skill-root>/scripts/: {sorted(builtins_map)}"
            )
    return None


def _probe_cwd_script(script_arg: str, target_name: str, cwd: Path) -> Path | None:
    if not target_name or target_name in (".", ".."):
        return None
    matches: list[Path] = []
    seen: set[Path] = set()
    for folder in _iter_cwd_temp_dirs(cwd):
        cand = (folder / target_name).resolve()
        if cand.is_relative_to(cwd) and cand.is_file() and cand not in seen:
            seen.add(cand)
            matches.append(cand)
    if not matches:
        matches = _walk_cwd_for_script(cwd, target_name)
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        rels = [m.relative_to(cwd).as_posix() for m in matches]
        raise ValueError(f"Ambiguous script path {script_arg!r}; found multiple matches in task directory: {rels}")
    return None


def _collect_temp_matches(temp_roots: list[Path], raw_parts: tuple[str, ...], target_name: str) -> list[Path]:
    temp_sub = next(
        (Path(*raw_parts[i + 1 :]) for i, p in enumerate(raw_parts) if p in ("tmp", ".tmp", "temp") and i < len(raw_parts) - 1),
        None,
    )
    matches: list[Path] = []
    seen: set[Path] = set()
    for tr in temp_roots:
        for probe in ([tr / temp_sub] if temp_sub is not None else []) + [tr / target_name]:
            cand = probe.resolve()
            if cand.is_relative_to(tr) and cand.is_file() and cand not in seen:
                seen.add(cand)
                matches.append(cand)
    return matches


def _probe_temp_script(script_arg: str, raw: str, rel: Path, cwd: Path) -> Path | None:
    temp_roots = _collect_temp_roots()
    abs_cand = _resolve_abs_for_guard(raw) if raw.startswith("/") else None
    if raw.startswith("/"):
        for sub in _candidate_subpaths_for_cwd(raw):
            if ".." not in sub.parts:
                cand = (cwd / sub).resolve()
                if cand.is_relative_to(cwd) and cand.is_file():
                    return cand
        if abs_cand is not None and any(abs_cand.is_relative_to(tr) for tr in temp_roots) and abs_cand.is_file():
            return abs_cand

    allow_probe = (not raw.startswith("/")) or raw.startswith(("/tmp/", "/var/tmp/")) or (
        abs_cand is not None and any(abs_cand.is_relative_to(tr) for tr in temp_roots)
    )
    target_name = rel.name
    if not allow_probe or not target_name or target_name in (".", ".."):
        return None
    raw_parts = Path(raw.lstrip("/")).parts if raw.startswith("/") else rel.parts
    matches = _collect_temp_matches(temp_roots, raw_parts, target_name)
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(f"Ambiguous temp script {script_arg!r}; found multiple matches: {[str(m) for m in matches]}")
    return None


def _discover_script_path(script_arg: str, cwd: Path) -> Path:
    """Resolve built-in skill scripts under scripts/ and locate model-generated scripts across cwd/temp."""
    rel = reject_windows_or_parent_path(script_arg, "script")
    raw = script_arg.strip()
    builtins_map = _builtin_scripts_map()
    target_name = rel.name

    found = (
        _resolve_direct_or_builtin(script_arg, raw, rel, cwd, builtins_map)
        or _probe_cwd_script(script_arg, target_name, cwd)
        or _probe_temp_script(script_arg, raw, rel, cwd)
    )
    if found is not None:
        return found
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
    prefix = "Script path must stay inside task directory or temp directory" if raw.startswith("/") else "Script file not found"
    raise ValueError(
        f"{prefix}: {script_arg!r}{discovered_hint}{host_hint}; "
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
        """Preserve original stdout encoding while buffering."""
        return self._orig_encoding

    @property
    def errors(self) -> str:
        """Preserve original stdout error handler while buffering."""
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
            exec(compiled, {"__name__": "__main__", "__file__": filename_label, "__package__": None})  # pylint: disable=exec-used
        except SystemExit as exc:
            return _handle_system_exit(exc)
        except ImportError as exc:
            _emit_partial_import_hint(exc, cwd)
            raise
        return 0

    return _emit_with_stdout_cap(_run)


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint for sandboxed Python script, -c, or stdin execution."""
    args = list(sys.argv[1:] if argv is None else argv)
    if not args or args[0] in ("-h", "--help"):
        sys.stdout.write(
            "usage: run_py.py <script.py> [script_args...] | run_py.py -c <code> [script_args...] | run_py.py - [script_args...]\n"
            "Runs a task-local/temp Python script, built-in skill script, -c code, or stdin ('-') after configuring sys.path and sandbox patches.\n"
        )
        return 0 if args else 2

    cwd = Path.cwd().resolve()
    _configure_sys_path(cwd)
    _snapshot_preexisting_excel_files(cwd)
    _apply_runtime_patches()

    try:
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
    finally:
        _cleanup_et_cache()


if __name__ == "__main__":
    raise SystemExit(main())
