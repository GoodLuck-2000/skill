"""Checked worksheet row streaming with metadata retained for later passes.

The full bounded byte input is security-validated before any callback. This
reduces retained row XML, not the size of the caller's cell result or SST.
"""
import io
from xml.etree import ElementTree as ET

from wps_ooxml import _checked, split_tag
from wps_ooxml_text import MAIN_NAMESPACES
from wps_ooxml_lxml import BackendSyntaxError, iter_rows


def worksheet_rows(data, consume, *, budget=None):
    """Validate fully before consuming rows; retain the metadata tree."""
    return prepare_worksheet(data, budget=budget)(consume)


def prepare_worksheet(data, *, budget=None):
    """Validate once and return a parser over the same immutable bytes."""
    allow_lxml = True

    def namespace_observer():
        nonlocal allow_lxml
        allow_lxml = False

    data = _checked(data, budget=budget, namespace_observer=namespace_observer)
    return lambda consume: _consume_rows(data, consume, use_lxml=allow_lxml)


def _consume_rows(data, consume, *, use_lxml=True):
    """Return the metadata tree after consuming direct sheetData children.

    Foreign wrappers and metadata remain intact, matching the existing direct
    child routing. Callbacks must not retain elements; processed row subtrees
    are removed and cleared. No result is exposed before whole-input checking.
    """
    if use_lxml:
        callback_started = False

        def consume_once(element):
            nonlocal callback_started
            callback_started = True
            consume(element)

        try:
            stream = iter_rows(data)
            if stream is not None:
                return _consume_events(stream, consume_once)
        except BackendSyntaxError:
            if callback_started:
                raise
            # Expat already validated these bytes. The retry uses fresh parser state.
    return _consume_events(ET.iterparse(io.BytesIO(data), events=("start", "end")), consume)


def _consume_events(stream, consume):
    """Apply the shared row-selection loop to either streaming backend."""
    stack = []
    root = None
    valid_root = False
    for event, element in stream:
        if event == "start":
            stack.append(element)
            if root is None:
                root = element
                namespace, local = split_tag(root.tag)
                valid_root = namespace in MAIN_NAMESPACES and local == "worksheet"
            continue
        if valid_root and len(stack) == 3:
            namespace, local = split_tag(stack[-2].tag)
            if namespace in MAIN_NAMESPACES and local == "sheetData":
                consume(element)
                stack[-2].remove(element)
                element.clear()
        stack.pop()
    return root
