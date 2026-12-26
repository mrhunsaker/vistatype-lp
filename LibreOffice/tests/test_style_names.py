# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Style lookups must work when only programmatic names are accepted (LibreOffice 26.8)."""
import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "python"))

from vistatype_lp.conversions import set_legacy_style_character_spacing
from vistatype_lp.large_print import inspect_document
from vistatype_lp.writer_util import resolve_paragraph_style


class _Style:
    def __init__(self):
        self.values = {"CharFontName": "Arial", "CharHeight": 18.0, "Width": 21590, "Height": 27940}

    def getPropertyValue(self, name):
        return self.values[name]

    def setPropertyValue(self, name, value):
        self.values[name] = value

    def getPropertySetInfo(self):
        return self

    def hasPropertyByName(self, name):
        return True


class _Family(dict):
    """Knows "Standard" only; asking for the display name raises KeyError."""

    def hasByName(self, name):
        return name in self

    def getByName(self, name):
        return self[name]


class _Doc:
    def __init__(self):
        self.paragraph_styles = _Family(Standard=_Style())
        self.families = _Family(ParagraphStyles=self.paragraph_styles,
                                PageStyles=_Family(Standard=_Style()))

    def getStyleFamilies(self):
        return self.families

    def getCurrentController(self):
        return self

    def getViewCursor(self):
        cursor = _Style()
        cursor.values["PageStyleName"] = "Standard"
        return cursor


class ProgrammaticStyleNameTests(unittest.TestCase):
    def test_default_style_aliases_resolve_to_standard(self):
        for name in ("Normal", "Default Paragraph Style", "Standard"):
            self.assertEqual(resolve_paragraph_style(_Doc(), name), "Standard")

    def test_inspect_document(self):
        self.assertEqual(inspect_document(_Doc())["default_font_size"], 18.0)

    def test_character_spacing_reaches_default_style(self):
        doc = _Doc()
        self.assertEqual(set_legacy_style_character_spacing(doc, 18)["styles_updated"], 1)
        self.assertIn("CharKerning", doc.paragraph_styles["Standard"].values)


if __name__ == "__main__":
    unittest.main()
