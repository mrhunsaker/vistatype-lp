# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""LibreOffice macro entry points; UI bindings are intentionally deferred.

LibreOffice runs this file as a standalone script, not as part of a package,
so it must import ``vistatype_lp`` by absolute name. The folder that contains
the ``vistatype_lp`` package is added to ``sys.path`` first. Install the whole
``vistatype_lp`` folder under the user profile's ``Scripts/python`` directory.
"""
import os
import sys


def _ensure_package_on_path():
    candidates = []
    here = globals().get("__file__")
    if here:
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


def CleanupLargePrintText(*args):
    return str(cleanup_text_artifacts(_document()))


def NormalizeLargePrintStyles(*args):
    return str(normalize_paragraph_styles(_document(), base_font_size=18))


def ResizeLargePrintGraphics(*args):
    return str(resize_images_to_page(_document()))


def SetLargePrintStyles18pt(*args):
    return str(set_large_print_styles(_document(), base_font_size=18))


def FillEmptyLargePrintTableCells(*args):
    return str(fill_empty_cells_in_document(_document(), "—"))


def TransposeFirstLargePrintTable(*args):
    return str(transpose_first_table(_document()))


def InsertCountedFillInLine(*args):
    doc = _document()
    cursor = doc.getCurrentController().getViewCursor()
    cursor.collapseToEnd()
    return str(insert_counted_fill_in_line(doc, cursor, 40))


def InspectLargePrintSettings(*args):
    return str(inspect_document(_document()))


def SetSelectedText18pt(*args):
    count = set_selected_text_size(_document(), 18)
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
