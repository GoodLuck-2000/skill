"""Shared XLSX runtime checks without task-file or output-directory access."""
from __future__ import annotations

import importlib
import importlib.util
from pathlib import Path
import re
import shutil
import sys
from xml.etree import ElementTree as ET
from xml.parsers import expat
import zlib

try:
    _SCRIPTS_DIR = str(Path(__file__).resolve().parents[1])
    if _SCRIPTS_DIR not in sys.path:
        sys.path.insert(0, _SCRIPTS_DIR)
    from _bootstrap import patch_os_uname  # pylint: disable=wrong-import-position
except ImportError:  # pragma: no cover
    def patch_os_uname() -> None:
        """Fallback no-op when bootstrap helper is unavailable."""
        return None


def check_runtime(*, require_openpyxl: bool = True, require_soffice: bool = False) -> bool:
    """Verify Python runtime, XML parser, openpyxl, optional packages, and soffice."""
    patch_os_uname()
    checks_passed = True
    version = ".".join(map(str, sys.version_info[:3]))
    print(f"python={version} required>=3.7 supported={sys.version_info >= (3, 7)}")
    if sys.version_info < (3, 7):
        checks_passed = False

    try:
        payload = b"xlsx-runtime-check"
        if zlib.decompress(zlib.compress(payload)) != payload:
            checks_passed = False
            print("zlib=failed")
        else:
            print("zlib=ok")
    except (zlib.error, OSError) as exc:
        checks_passed = False
        print(f"zlib=failed reason={exc}")

    try:
        match = re.search(r"(\d+)\.(\d+)\.(\d+)", expat.EXPAT_VERSION)
        expat_version = tuple(map(int, match.groups())) if match else (0, 0, 0)
        print(f"expat={expat.EXPAT_VERSION} version_tuple={expat_version}")
        ET.fromstring(b"<runtime-check><ok/></runtime-check>")
    except (expat.ExpatError, ET.ParseError, ValueError) as exc:
        checks_passed = False
        print(f"expat-xml=failed reason={exc}")

    try:
        openpyxl_mod = importlib.import_module("openpyxl")
        print(f"openpyxl={getattr(openpyxl_mod, '__version__', 'ok')} available=True")
    except (ImportError, AttributeError, OSError, RuntimeError, ValueError) as exc:
        print(f"openpyxl=missing available=False reason=DEPENDENCY_ERROR: {exc}")
        if require_openpyxl:
            checks_passed = False

    for pkg in ("pandas", "defusedxml", "markitdown", "xlrd", "python_calamine"):
        spec = importlib.util.find_spec(pkg)
        print(f"{pkg}={'available' if spec is not None else 'missing'}")

    soffice_path = shutil.which("soffice")
    print(f"soffice={soffice_path if soffice_path else 'missing'}")
    if require_soffice and not soffice_path:
        checks_passed = False

    return checks_passed
