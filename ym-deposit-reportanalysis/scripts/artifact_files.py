"""Format-independent task paths and atomic archive copies; no XLSX imports."""
from __future__ import annotations

import os
from pathlib import Path, PureWindowsPath
import re
import secrets
import shutil
import stat
from output_location import OutputLocation


_PUNCTUATION_TRANSLATION = str.maketrans({
    "“": '"',
    "”": '"',
    "‘": "'",
    "’": "'",
    "（": "(",
    "）": ")",
    "【": "[",
    "】": "]",
    "［": "[",
    "］": "]",
    "｛": "{",
    "｝": "}",
    "，": ",",
    "：": ":",
    "；": ";",
    "！": "!",
    "？": "?",
    "—": "-",
    "–": "-",
    "\u3000": " ",
    "\u00a0": " ",
})


def normalize_punctuation_name(name: str) -> str:
    """Normalize Chinese/full-width punctuation in filenames and sheet names to ASCII equivalents."""
    return name.translate(_PUNCTUATION_TRANSLATION)


def reject_windows_or_parent_path(path_arg: str | Path, label: str = "file") -> Path:
    """Reject Windows drive/backslash paths and parent-dir traversal; encourage ./<filename>."""
    raw = os.fspath(path_arg)
    if re.match(r"^[A-Za-z]:", raw) or "\\" in raw or ".." in Path(raw).parts:
        name_hint = raw.replace("\\", "/").rsplit("/", 1)[-1] or "file.xlsx"
        raise ValueError(
            f"Windows or parent traversal paths are not supported for {label}: {raw!r}; "
            f"use a task-root relative path such as ./{name_hint}"
        )
    return Path(raw)


def host_desktop_path_hint(path_arg: str | Path) -> str:
    """Return a targeted hint when a caller passes a macOS/Linux desktop or home absolute path."""
    raw = os.fspath(path_arg).strip()
    if raw.startswith(("/Users/", "/home/", "/root/", "~/")) or "/Desktop/" in raw:
        name = raw.rstrip("/").rsplit("/", 1)[-1] or "file.xlsx"
        return (
            f" (host/desktop path {raw!r} is not accessible in container sandbox; "
            f"run 'ls -la' in ./ and use relative './{name}' instead—never cd or call read_file on spreadsheets)"
        )
    return ""


class ArchiveConflictError(FileExistsError):
    """An archive name is already occupied; its existing bytes remain untouched."""
    error_code = "archive_conflict"


class ArchiveCleanupError(RuntimeError):
    """The archive failed and its exact task-owned temporary path remains unresolved."""
    def __init__(self, message, path, *, error_code=None):
        super().__init__(message)
        self.temporary_residuals = [path]
        self.error_code = error_code


def _check_delivery_path(task_dir: Path, relative_path: Path, *, directory: bool = False) -> None:
    """Check existing components without following delivery-path symlinks."""
    raw = str(relative_path)
    if (relative_path.is_absolute() or ".." in relative_path.parts
            or PureWindowsPath(raw).drive or "\\" in raw
            or any(ord(char) < 32 or ord(char) == 127 for char in raw)):
        raise ValueError("delivery paths must stay within the task directory")
    current = task_dir
    for index, part in enumerate(relative_path.parts):
        current = current / part
        if current.is_symlink():
            raise ValueError("symbolic links are unsupported in delivery paths")
        if current.exists():
            is_directory = directory or index < len(relative_path.parts) - 1
            if is_directory and not current.is_dir():
                raise ValueError("delivery output directory is blocked by a non-directory")
            if not is_directory and not current.is_file():
                raise ValueError("delivery output must be a regular file")


def _prepare_delivery_directory(task_dir: Path, output_dir: Path) -> None:
    _check_delivery_path(task_dir, output_dir, directory=True)
    (task_dir / output_dir).mkdir(parents=True, exist_ok=True)
    _check_delivery_path(task_dir, output_dir, directory=True)


def _paths_alias(left: Path, right: Path) -> bool:
    """Detect both resolved path aliases and existing hard links."""
    try:
        if left.resolve() == right.resolve():
            return True
        return os.path.samefile(left, right)
    except FileNotFoundError:
        return False
    except (OSError, RuntimeError) as exc:
        raise ValueError("could not safely compare output and input paths") from exc


def _archive_output_path(
    task_dir: Path,
    location: OutputLocation,
    main_output: Path,
    protected_paths: list[Path],
) -> Path:
    """Validate the optional archive target after the main output is published."""
    archive_path = location.output_dir / main_output.name
    _check_delivery_path(task_dir, archive_path)
    if _paths_alias(task_dir / archive_path, main_output):
        raise ValueError("archive output must not refer to the input file")
    if any(_paths_alias(task_dir / archive_path, path) for path in protected_paths):
        raise ValueError("archive output must not overwrite a protected input file")
    _prepare_delivery_directory(task_dir, location.output_dir)
    _check_delivery_path(task_dir, archive_path)
    if _paths_alias(task_dir / archive_path, main_output):
        raise ValueError("archive output must not refer to the input file")
    return archive_path


def _remove_owned_temp(temporary_name: str, temporary_identity: tuple[int, int]) -> None:
    current = os.stat(temporary_name, follow_symlinks=False)
    if (current.st_dev, current.st_ino) != temporary_identity:
        raise OSError("temporary file identity changed; retained")
    os.unlink(temporary_name)


def _write_archive_temp(main_path: Path, temporary_name: str, archive_mode: int, fchmod_fn) -> tuple[int, int]:
    flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW")
    descriptor = os.open(temporary_name, flags, 0o600)
    info = os.fstat(descriptor)
    temporary_identity = (info.st_dev, info.st_ino)
    try:
        with os.fdopen(descriptor, "wb") as archive_file:
            descriptor = -1
            with main_path.open("rb") as main_file:
                shutil.copyfileobj(main_file, archive_file)
            archive_file.flush()
            fchmod_fn(archive_file.fileno(), archive_mode)
            os.fsync(archive_file.fileno())
        current = os.stat(temporary_name, follow_symlinks=False)
        if (current.st_dev, current.st_ino) != temporary_identity:
            raise OSError("temporary file identity changed; retained")
        return temporary_identity
    except BaseException:
        if descriptor >= 0:
            try:
                os.close(descriptor)
            except OSError:
                pass
        try:
            _remove_owned_temp(temporary_name, temporary_identity)
        except OSError:
            pass
        raise


def _copy_main_to_archive(
    task_dir: Path,
    main_output: Path,
    location: OutputLocation,
    protected_paths: list[Path],
) -> Path:
    """Publish a complete copy exclusively; never overwrite an existing archive."""
    if not hasattr(os, "O_NOFOLLOW") or not hasattr(os, "fchmod"):
        raise RuntimeError("Safe atomic archive copy requires POSIX O_NOFOLLOW and fchmod")
    fchmod_fn = getattr(os, "fchmod")
    archive_output = _archive_output_path(task_dir, location, main_output, protected_paths)
    main_path = task_dir / main_output
    archive_path = task_dir / archive_output
    archive_mode = stat.S_IMODE(main_path.stat().st_mode)
    temporary_name = str(task_dir / f".archive-{secrets.token_hex(16)}.tmp")
    temporary_identity = _write_archive_temp(main_path, temporary_name, archive_mode, fchmod_fn)

    try:
        try:
            # Publication refuses a target appearing after validation. Never replace.
            os.link(temporary_name, archive_path, follow_symlinks=False)
        except FileExistsError as exc:
            raise ArchiveConflictError("Archive target already exists; existing archive preserved") from exc
    except BaseException as exc:
        try:
            _remove_owned_temp(temporary_name, temporary_identity)
        except FileNotFoundError:
            pass
        except OSError as cleanup_error:
            temporary_path = Path(temporary_name).relative_to(task_dir).as_posix()
            raise ArchiveCleanupError(
                f"{exc}; archive cleanup at {temporary_path}: temporary cleanup failed: {cleanup_error}",
                temporary_path,
                error_code=getattr(exc, "error_code", None),
            ) from exc
        raise

    try:
        _remove_owned_temp(temporary_name, temporary_identity)
    except OSError as exc:
        temporary_path = Path(temporary_name).relative_to(task_dir).as_posix()
        raise ArchiveCleanupError(
            "Archive published but temporary cleanup failed: " + str(exc),
            temporary_path,
        ) from exc
    return archive_output
