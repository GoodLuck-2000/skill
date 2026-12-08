# -*- coding: utf-8 -*-
"""Bootstrap helpers: auto-switch into bundled .venv when valid and fallback gracefully to current Python."""

from __future__ import annotations

import importlib.util
import os
from pathlib import Path
import subprocess
import sys
from typing import Optional, Tuple

_REQUIRED_PACKAGE = "requests"


def _resolve_venv_python(scripts_dir: Path) -> Tuple[Optional[Path], Optional[Path]]:
    venv_root = scripts_dir / ".venv"
    candidates = [venv_root / "bin" / "python3", venv_root / "bin" / "python"]
    if os.name == "nt":
        candidates.extend([venv_root / "Scripts" / "python.exe", venv_root / "Scripts" / "python3.exe"])
    for candidate in candidates:
        if candidate.exists() and (os.name == "nt" or os.access(str(candidate), os.X_OK)):
            return venv_root, candidate
    return None, None


def _venv_is_incomplete(venv_root: Path, package_name: str = _REQUIRED_PACKAGE) -> bool:
    """Return True if .venv lacks the required package while the current interpreter already has it."""
    site_dirs = [p for p in venv_root.glob("lib/python*/site-packages") if p.is_dir()]
    win_site = venv_root / "Lib" / "site-packages"
    if win_site.is_dir():
        site_dirs.append(win_site)
    if not site_dirs:
        return False
    if any((sd / package_name).is_dir() or (sd / f"{package_name}.py").is_file() for sd in site_dirs):
        return False
    return importlib.util.find_spec(package_name) is not None


def ensure_venv() -> None:
    """Re-exec under bundled scripts/.venv Python if present, complete, and not yet active."""
    if os.environ.get("_REMINDER_NO_VENV_REEXEC") == "1":
        return
    if not sys.argv or sys.argv[0] in ("", "-c", "-"):
        return

    scripts_dir = Path(__file__).resolve().parent
    venv_root, venv_py = _resolve_venv_python(scripts_dir)
    if venv_root is None or venv_py is None:
        return
    if os.environ.get("_REMINDER_VENV_BOOTSTRAPPED") == str(venv_py):
        return

    try:
        in_venv = Path(sys.prefix).resolve() == venv_root.resolve()
    except OSError:
        in_venv = os.path.abspath(sys.prefix) == os.path.abspath(str(venv_root))

    if not in_venv and os.path.abspath(sys.executable) != os.path.abspath(str(venv_py)):
        if _venv_is_incomplete(venv_root):
            sys.stderr.write(
                f"bootstrap-warning: bundled .venv lacks {_REQUIRED_PACKAGE}; keeping current Python interpreter\n"
            )
            return
        os.environ["_REMINDER_VENV_BOOTSTRAPPED"] = str(venv_py)
        exec_args = [str(venv_py), "-B", *sys.argv]
        if os.name == "nt":
            proc = subprocess.run(exec_args, check=False)
            sys.exit(proc.returncode)
        os.execv(str(venv_py), exec_args)
