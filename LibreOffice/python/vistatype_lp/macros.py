# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""LibreOffice macro entry points; UI bindings are intentionally deferred."""
from .large_print import apply_large_print, inspect_document, set_selected_text_size
from .conversions import (
    cleanup_text_artifacts, normalize_paragraph_styles, resize_images_to_page,
    run_large_print_conversion, set_large_print_styles,
)


def _document():
    return XSCRIPTCONTEXT.getDocument()


def ApplyLargePrint18pt(*args):
    result = run_large_print_conversion(_document(), base_font_size=18)
    return "VistaType Large Print conversion complete: {0}.".format(result)


def ApplyLargePrint24pt(*args):
    result = run_large_print_conversion(_document(), base_font_size=24)
    return "VistaType Large Print conversion complete: {0}.".format(result)


def RunLargePrintConversion18pt(*args):
    return str(run_large_print_conversion(_document(), base_font_size=18))


def RunLargePrintConversion24pt(*args):
    return str(run_large_print_conversion(_document(), base_font_size=24))


def CleanupLargePrintText(*args):
    return str(cleanup_text_artifacts(_document()))


def NormalizeLargePrintStyles(*args):
    return str(normalize_paragraph_styles(_document(), base_font_size=18))


def ResizeLargePrintGraphics(*args):
    return str(resize_images_to_page(_document()))


def SetLargePrintStyles18pt(*args):
    return str(set_large_print_styles(_document(), base_font_size=18))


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
)
