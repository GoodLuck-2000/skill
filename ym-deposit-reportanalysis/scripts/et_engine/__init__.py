"""Embedded pure-stdlib WPS .et/.ett/.xls tolerant parser engine (vendored from et skill)."""

from __future__ import annotations

from pathlib import Path
import sys

_ENGINE_DIR = str(Path(__file__).resolve().parent)


def _ensure_engine_path() -> None:
    if _ENGINE_DIR not in sys.path:
        sys.path.append(_ENGINE_DIR)


def parse_et_bytes(raw: bytes, *, source: str | None = None) -> dict:
    """Parse spreadsheet bytes using the tolerant pure-stdlib WPS ET/BIFF/OOXML/text engine.

    Returns the full structured result dict (with ``status``, ``sheets``, ``issues``,
    ``omissions_affect_cell_values``, etc.). Raises ``ParseError`` or ``ValueError``
    on hard failures (e.g., encrypted containers, unsupported formats, or Expat < 2.6
    for OOXML packages).
    """
    _ensure_engine_path()
    import read_et  # pylint: disable=import-outside-toplevel

    return read_et.read_bytes(
        raw,
        source=source,
        profile="full",
        retain_metadata_payloads=False,
        read_charts=False,
    )
