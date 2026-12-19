# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""LibreOffice macro entry points."""
from .large_print import apply_large_print, inspect_document, set_selected_text_size

def _document():
    return XSCRIPTCONTEXT.getDocument()

def ApplyLargePrint18pt(*args):
    result = apply_large_print(_document(), font_size=18, page_preset="letter")
    return "VistaType Large Print applied: {font_size:g} pt, {page_preset}.".format(**result)

def ApplyLargePrint24pt(*args):
    result = apply_large_print(_document(), font_size=24, page_preset="letter")
    return "VistaType Large Print applied: {font_size:g} pt, {page_preset}.".format(**result)

def InspectLargePrintSettings(*args):
    return str(inspect_document(_document()))

def SetSelectedText18pt(*args):
    count = set_selected_text_size(_document(), 18)
    return "Set selected text to 18 pt ({0} characters).".format(count)

g_exportedScripts = (ApplyLargePrint18pt, ApplyLargePrint24pt, InspectLargePrintSettings, SetSelectedText18pt)
