# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""LibreOffice macro entry points; UI bindings are intentionally deferred.

LibreOffice runs this file as a standalone script, not as part of a package,
so it must import ``vistatype_lp`` by absolute name. The folder that contains
the ``vistatype_lp`` package is added to ``sys.path`` first. Install the whole
``vistatype_lp`` folder under the user profile's ``Scripts/python`` directory.

Each macro is one Undo step, except that Writer discards its undo history when
styles are changed through the API: after a macro that edits styles
(the full conversion, style normalization) Ctrl+Z cannot take it back, so save a
copy first.
"""
import os
import sys


def _ensure_package_on_path():
    candidates = []
    # LibreOffice runs this file with exec() and only sets __file__ afterwards,
    # but it compiles the source with the real path as the code filename.
    here = globals().get("__file__") or sys._getframe(0).f_code.co_filename
    if here and os.path.isabs(here):
        candidates.append(os.path.dirname(os.path.dirname(os.path.abspath(here))))
    for entry in list(sys.path):
        if os.path.basename(os.path.normpath(entry)) == "vistatype_lp":
            candidates.append(os.path.dirname(os.path.normpath(entry)))
        elif os.path.isdir(os.path.join(entry, "vistatype_lp")):
            candidates.append(entry)
    for candidate in candidates:
        if os.path.isdir(os.path.join(candidate, "vistatype_lp")):
            if candidate not in sys.path:
                sys.path.insert(0, candidate)
            return


_ensure_package_on_path()

from vistatype_lp.large_print import inspect_document, set_selected_text_size  # noqa: E402
from vistatype_lp.conversions import (  # noqa: E402
    cleanup_text_artifacts, normalize_paragraph_styles, resize_images_to_page,
    run_large_print_conversion, set_large_print_styles,
    fill_empty_cells_in_document, transpose_first_table, insert_counted_fill_in_line,
)


def _document():
    return XSCRIPTCONTEXT.getDocument()  # noqa: F821 - injected by LibreOffice


class _undo:
    """Group everything a macro does into one Undo step."""

    def __init__(self, doc, title):
        self._manager = None
        try:
            self._manager = doc.getUndoManager()
        except Exception:
            pass
        self._title = title

    def __enter__(self):
        if self._manager is not None:
            self._manager.enterUndoContext(self._title)
        return self

    def __exit__(self, *exc):
        if self._manager is not None:
            self._manager.leaveUndoContext()
        return False


def _convert(size):
    doc = _document()
    with _undo(doc, "VistaType Large Print %d pt" % size):
        result = run_large_print_conversion(doc, base_font_size=size)
    return "VistaType Large Print conversion complete: {0}.".format(result)


def ApplyLargePrint18pt(*args):
    return _convert(18)


def ApplyLargePrint24pt(*args):
    return _convert(24)


def RunLargePrintConversion18pt(*args):
    return _convert(18)


def RunLargePrintConversion24pt(*args):
    return _convert(24)


def _run(title, function, *params):
    doc = _document()
    with _undo(doc, title):
        return str(function(doc, *params))


def CleanupLargePrintText(*args):
    return _run("VistaType Large Print: clean up text", cleanup_text_artifacts)


def NormalizeLargePrintStyles(*args):
    return _run("VistaType Large Print: normalize styles", normalize_paragraph_styles, 18)


def ResizeLargePrintGraphics(*args):
    return _run("VistaType Large Print: resize graphics", resize_images_to_page)


def SetLargePrintStyles18pt(*args):
    return _run("VistaType Large Print: set styles 18 pt", set_large_print_styles, 18)


def FillEmptyLargePrintTableCells(*args):
    return _run("VistaType Large Print: fill empty cells", fill_empty_cells_in_document, "—")


def TransposeFirstLargePrintTable(*args):
    return _run("VistaType Large Print: transpose table", transpose_first_table)


def InsertCountedFillInLine(*args):
    doc = _document()
    cursor = doc.getCurrentController().getViewCursor()
    cursor.collapseToEnd()
    with _undo(doc, "VistaType Large Print: fill-in line"):
        return str(insert_counted_fill_in_line(doc, cursor, 40))


def InspectLargePrintSettings(*args):
    return str(inspect_document(_document()))


def SetSelectedText18pt(*args):
    doc = _document()
    with _undo(doc, "VistaType Large Print: selected text 18 pt"):
        count = set_selected_text_size(doc, 18)
    return "Set selected text to 18 pt ({0} characters).".format(count)


g_exportedScripts = (
    ApplyLargePrint18pt, ApplyLargePrint24pt,
    RunLargePrintConversion18pt, RunLargePrintConversion24pt,
    CleanupLargePrintText, NormalizeLargePrintStyles,
    ResizeLargePrintGraphics, SetLargePrintStyles18pt,
    InspectLargePrintSettings, SetSelectedText18pt,
    FillEmptyLargePrintTableCells, TransposeFirstLargePrintTable,
    InsertCountedFillInLine,
)
