"""Bootstrap helpers for XLSX scripts: auto-switch into bundled .venv, guard os.uname(), and wrap missing deps."""

from __future__ import annotations

from collections import namedtuple
import importlib
import importlib.util
import os
from pathlib import Path
import sys

_UNAME_PATCHED = False
_UnameResult = namedtuple(
    "uname_result", ["sysname", "nodename", "release", "version", "machine"]
)


class DependencyError(RuntimeError):
    """Raised when a required third-party Python package cannot be imported."""


def require_package(import_name: str, *, package_name: str | None = None):
    """Import a third-party module or raise a structured DEPENDENCY_ERROR."""
    try:
        return importlib.import_module(import_name)
    except ImportError as exc:
        pkg = package_name or import_name.split(".")[0]
        raise DependencyError(
            f"DEPENDENCY_ERROR: 缺少必要依赖 `{pkg}`（{exc}）；"
            "Skill 运行环境不可用，请立即停止并报告管理员，严禁自行 pip install 或手写替代解析。"
        ) from exc


def _sandbox_uname():
    return _UnameResult("Linux", "sandbox", "5.15.0", "#1 SMP", "x86_64")


def patch_os_uname() -> None:
    """Install a fallback os.uname() when container/sandbox blocks uname with PermissionError/OSError."""
    if _UNAME_PATCHED:
        return
    uname_fn = getattr(os, "uname", None)
    if uname_fn is None:
        globals()["_UNAME_PATCHED"] = True
        return
    try:
        uname_fn()
    except OSError:
        os.uname = _sandbox_uname
        plat_mod = sys.modules.get("platform")
        if plat_mod is not None and hasattr(plat_mod, "_uname_cache"):
            setattr(plat_mod, "_uname_cache", None)
    globals()["_UNAME_PATCHED"] = True


def _resolve_venv_python(scripts_dir: Path) -> tuple[Path, Path] | tuple[None, None]:
    venv_root = scripts_dir / ".venv"
    candidates = [venv_root / "bin" / "python3", venv_root / "bin" / "python"]
    if os.name == "nt":
        candidates.extend([venv_root / "Scripts" / "python.exe", venv_root / "Scripts" / "python3.exe"])
    for candidate in candidates:
        if candidate.exists() and (os.name == "nt" or os.access(str(candidate), os.X_OK)):
            return venv_root, candidate
    return None, None


def _venv_is_incomplete_for_openpyxl(venv_root: Path) -> bool:
    """Return True if venv has a real site-packages directory lacking openpyxl while current Python has it."""
    site_dirs = [p for p in venv_root.glob("lib/python*/site-packages") if p.is_dir()]
    win_site = venv_root / "Lib" / "site-packages"
    if win_site.is_dir():
        site_dirs.append(win_site)
    if not site_dirs:
        return False
    if any((sd / "openpyxl").is_dir() or (sd / "openpyxl.py").is_file() for sd in site_dirs):
        return False
    return importlib.util.find_spec("openpyxl") is not None


def ensure_venv() -> None:
    """Re-exec under bundled scripts/.venv/bin/python if present and not yet active."""
    if os.environ.get("_XLSX_NO_VENV_REEXEC") == "1":
        return
    if not sys.argv or sys.argv[0] in ("", "-c", "-"):
        return

    scripts_dir = Path(__file__).resolve().parent
    venv_root, venv_py = _resolve_venv_python(scripts_dir)
    if venv_root is None or venv_py is None:
        return
    if os.environ.get("_XLSX_VENV_BOOTSTRAPPED") == str(venv_py):
        return

    try:
        in_venv = Path(sys.prefix).resolve() == venv_root.resolve()
    except OSError:
        in_venv = os.path.abspath(sys.prefix) == os.path.abspath(str(venv_root))

    if not in_venv and os.path.abspath(sys.executable) != os.path.abspath(str(venv_py)):
        if _venv_is_incomplete_for_openpyxl(venv_root):
            sys.stderr.write(
                "bootstrap-warning: bundled .venv lacks openpyxl; keeping current Python interpreter\n"
            )
            return
        os.environ["_XLSX_VENV_BOOTSTRAPPED"] = str(venv_py)
        exec_flags: list[str] = ["-B"]
        os.execv(str(venv_py), [str(venv_py), *exec_flags, *sys.argv])


def bootstrap() -> None:
    """Run ensure_venv() first, then patch os.uname() before importing openpyxl/pandas."""
    ensure_venv()
    patch_os_uname()
