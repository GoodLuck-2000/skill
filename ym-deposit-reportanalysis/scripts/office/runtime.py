"""Shared XLSX runtime checks without task-file or output-directory access."""
from __future__ import annotations

import importlib.util
from pathlib import Path
import re
import shutil
import sys
import zlib
from xml.parsers import expat
from xml.etree import ElementTree as ET

try:
    _scripts_dir = str(Path(__file__).resolve().parents[1])
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)
    from _bootstrap import patch_os_uname
except ImportError:  # pragma: no cover
    def patch_os_uname() -> None:
        return None


def check_runtime(*, require_openpyxl: bool = True, require_soffice: bool = False) -> bool:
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
    except Exception as exc:
        checks_passed = False
        print(f"zlib=failed reason={exc}")

    try:
        match = re.search(r"(\d+)\.(\d+)\.(\d+)", expat.EXPAT_VERSION)
        expat_version = tuple(map(int, match.groups())) if match else (0, 0, 0)
        print(f"expat={expat.EXPAT_VERSION} version_tuple={expat_version}")
        ET.fromstring(b"<runtime-check><ok/></runtime-check>")
    except Exception as exc:
        checks_passed = False
        print(f"expat-xml=failed reason={exc}")

    try:
        import openpyxl
        print(f"openpyxl={getattr(openpyxl, '__version__', 'ok')} available=True")
    except Exception as exc:
        print(f"openpyxl=missing available=False reason=DEPENDENCY_ERROR: {exc}")
        if require_openpyxl:
            checks_passed = False

    for pkg in ("pandas", "defusedxml", "markitdown"):
        spec = importlib.util.find_spec(pkg)
        print(f"{pkg}={'available' if spec is not None else 'missing'}")

    soffice_path = shutil.which("soffice")
    print(f"soffice={soffice_path if soffice_path else 'missing'}")
    if require_soffice and not soffice_path:
        checks_passed = False

    return checks_passed
