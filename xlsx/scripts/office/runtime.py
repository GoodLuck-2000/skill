"""Shared XLSX runtime checks without task-file or output-directory access."""
import importlib.util
import re
import shutil
import sys
import zlib
from xml.parsers import expat
from xml.etree import ElementTree as ET


def check_runtime(*, require_openpyxl: bool = True, require_soffice: bool = False) -> bool:
    checks_passed = True
    version = ".".join(map(str, sys.version_info[:3]))
    print(f"python={version} required>=3.10 supported={sys.version_info >= (3, 10)}")
    if sys.version_info < (3, 10):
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
        if expat_version < (2, 6, 0):
            checks_passed = False
        print(f"expat={expat.EXPAT_VERSION} required>=2.6.0 supported={expat_version >= (2, 6, 0)}")
        ET.fromstring(b"<runtime-check><ok/></runtime-check>")
    except Exception as exc:
        checks_passed = False
        print(f"expat-xml=failed reason={exc}")

    try:
        import openpyxl
        print(f"openpyxl={getattr(openpyxl, '__version__', 'ok')} available=True")
    except Exception as exc:
        print(f"openpyxl=missing available=False reason={exc}")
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
