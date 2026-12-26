# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""VistaType colors, taken from the Word template LargePrintTemplate.dotx.

Word's banded table styles have no dependable Writer counterpart, so banding is
applied to the cells. Yellow caption and description backgrounds are a
LibreOffice-port choice; the Word template does not have them.
"""
from typing import Any

from .writer_util import border_line, has_property, table_border_name
from .writer_util import LARGE_PRINT_FONT, resolve_paragraph_style, walk_text

# Not a macro file: an empty tuple keeps these functions out of Tools > Macros. Run macros.py.
g_exportedScripts = ()

BLACK, WHITE, AUTO = 0x000000, 0xFFFFFF, -1
YELLOW_HIGHLIGHT = 0xFFFF5B
YELLOW_TEXT = 0xFFFF00
PRODNOTE_RED = 0xEE0000

HEADING_COLORS = {"Heading 2": 0x9C7052, "Heading 3": 0x008000,
                  "Heading 4": 0xC000F9, "Heading 5": 0x4A5DFF}
BOX_COLORS = {"Black": BLACK, "Blue": 0x4A5DFF, "Red": 0xFF0000, "White": WHITE,
              "Orange": 0xE45A2D, "Violet": 0xC000F9}
FILL_COLORS = {"Aqua": 0x7DF9EF, "Blue": 0x64C8FF, "Green": 0x00FF64, "Tan": 0xD2A963,
               "Yellow": YELLOW_HIGHLIGHT}
WORD_COLORS = dict(FILL_COLORS, Pink=0xF4A3D4, Black=BLACK)
TEXT_COLORS = {"Blue": 0x4A5DFF, "Red": 0xFF0000, "Green": 0x008000,
               "Orange": 0xE45A2D, "Violet": 0xC000F9}
CAPTION_STYLES = ("Caption", "Illustration", "Figure", "Drawing", "Table", "Text")

# scheme -> (header row, odd band, even band), each (cell color, text color or None)
TABLE_SCHEMES = {
    "yellow": ((YELLOW_HIGHLIGHT, None), (YELLOW_HIGHLIGHT, None), (WHITE, None)),
    "gray": ((0xBFBFBF, None), (0xD2D2D2, None), (WHITE, None)),
    "black": ((BLACK, YELLOW_TEXT), (YELLOW_HIGHLIGHT, BLACK), (BLACK, YELLOW_TEXT)),
}


def _line(color: int, width: int = 79) -> Any:
    return border_line(color, width)


def _style(doc: Any, family: str, name: str, kind: str) -> Any:
    """Return the named style, creating it when the document lacks it."""
    styles = doc.getStyleFamilies().getByName(family)
    if not styles.hasByName(name):
        style = doc.createInstance("com.sun.star.style." + kind)
        styles.insertByName(name, style)
        if kind == "ParagraphStyle":
            styles.getByName(name).setParentStyle(resolve_paragraph_style(doc, "Normal"))
    return styles.getByName(name)


def _fill(style: Any, color: int) -> None:
    style.setPropertyValue("ParaBackColor", color)
    style.setPropertyValue("ParaBackTransparent", False)


def _border(style: Any, color: int, sides=("Top", "Bottom", "Left", "Right")) -> None:
    for side in sides:
        style.setPropertyValue(side + "Border", _line(color))
        style.setPropertyValue(side + "BorderDistance", 140)


def apply_palette_styles(doc: Any, base_font_size: float = 18) -> int:
    """Create or recolor the VistaType heading, box, highlight and caption styles."""
    import uno

    count = 0
    paragraphs = doc.getStyleFamilies().getByName("ParagraphStyles")
    for name, color in HEADING_COLORS.items():
        if paragraphs.hasByName(name):
            paragraphs.getByName(name).setPropertyValue("CharColor", color)
            count += 1
    for word, color in BOX_COLORS.items():
        _border(_style(doc, "ParagraphStyles", "Box " + word, "ParagraphStyle"), color)
        count += 1
    for word, color in FILL_COLORS.items():
        style = _style(doc, "ParagraphStyles", "Para " + word, "ParagraphStyle")
        _fill(style, color)
        _border(style, color)
        count += 1
    for name, border in (("Para Black", BLACK), ("Para Black Inverted", WHITE)):
        style = _style(doc, "ParagraphStyles", name, "ParagraphStyle")
        _fill(style, BLACK)
        _border(style, border)
        style.setPropertyValue("CharColor", WHITE)
        count += 1
    page_number = _style(doc, "ParagraphStyles", "Print Pg Num", "ParagraphStyle")
    _fill(page_number, 0xF4A3D4)
    _border(page_number, BLACK, ("Top", "Bottom"))
    prodnote = _style(doc, "ParagraphStyles", "Prodnote", "ParagraphStyle")
    _fill(prodnote, YELLOW_HIGHLIGHT)
    prodnote.setPropertyValue("CharColor", PRODNOTE_RED)
    count += 2
    upright = uno.Enum("com.sun.star.awt.FontSlant", "NONE")
    for name in CAPTION_STYLES:
        if paragraphs.hasByName(name):
            style = paragraphs.getByName(name)
            _fill(style, YELLOW_HIGHLIGHT)
            style.setPropertyValue("CharColor", BLACK)
            style.setPropertyValue("CharPosture", upright)
            style.setPropertyValue("CharHeight", float(base_font_size))
            style.setPropertyValue("CharFontName", LARGE_PRINT_FONT)
            count += 1
    for word, color in WORD_COLORS.items():
        style = _style(doc, "CharacterStyles", "Words " + word, "CharacterStyle")
        style.setPropertyValue("CharBackColor", color)
        if color == BLACK:
            style.setPropertyValue("CharColor", WHITE)
        count += 1
    inverted = _style(doc, "CharacterStyles", "Words Black Inverted", "CharacterStyle")
    inverted.setPropertyValue("CharBackColor", WHITE)
    inverted.setPropertyValue("CharColor", BLACK)
    for word, color in TEXT_COLORS.items():
        _style(doc, "CharacterStyles", "Text " + word, "CharacterStyle").setPropertyValue("CharColor", color)
        count += 1
    return count + 1


def band_table(table: Any, scheme: str = "yellow") -> int:
    """Color a table's rows in alternating bands. ``scheme``: yellow, gray, black or none."""
    if scheme != "none" and scheme not in TABLE_SCHEMES:
        raise ValueError("Unknown table color scheme: %s" % scheme)
    cells = 0
    for name in table.getCellNames():
        cell = table.getCellByName(name)
        row = int("".join(c for c in name.split(".")[0] if c.isdigit()))
        if scheme == "none":
            color, ink = -1, None
        else:
            header, odd, even = TABLE_SCHEMES[scheme]
            color, ink = header if row == 1 else (odd if row % 2 == 0 else even)
        cell.setPropertyValue("BackColor", color)
        if has_property(cell, "VertOrient"):
            cell.setPropertyValue("VertOrient", 2)  # centered
        for paragraph in walk_text(cell):
            cursor = paragraph.getText().createTextCursorByRange(paragraph)
            if ink is not None:
                cursor.setPropertyValue("CharColor", ink)
            elif cursor.getPropertyValue("CharColor") == YELLOW_TEXT:
                cursor.setPropertyValue("CharColor", AUTO)  # left over from black pages
        cells += 1
    if scheme != "none":
        _color_borders(table, WHITE if scheme == "black" else BLACK)
    return cells


def _color_borders(table: Any, color: int) -> None:
    """Recolor the table's lines, keeping their widths."""
    prop = table_border_name(table)
    borders = getattr(table, prop)
    for side in ("TopLine", "BottomLine", "LeftLine", "RightLine", "HorizontalLine", "VerticalLine"):
        line = getattr(borders, side)
        line.Color = color
        setattr(borders, side, line)
        setattr(borders, "Is%sValid" % side, True)
    setattr(table, prop, borders)


def band_all_tables(doc: Any, scheme: str = "yellow") -> int:
    tables = doc.getTextTables()
    for name in tables.getElementNames():
        band_table(tables.getByName(name), scheme)
    return len(tables.getElementNames())


def show_image_descriptions(doc: Any) -> int:
    """Put each picture's description (or title) under it as a highlighted caption.

    Pictures without either, and descriptions already shown, are skipped.
    """
    graphics = doc.getGraphicObjects()
    added = 0
    for name in graphics.getElementNames():
        graphic = graphics.getByName(name)
        words = (graphic.getPropertyValue("Description") or graphic.getPropertyValue("Title")).strip()
        if not words:
            continue
        line = "Image description: " + " ".join(words.split())
        anchor = graphic.getAnchor()
        text = anchor.getText()
        cursor = text.createTextCursorByRange(anchor)
        cursor.gotoEndOfParagraph(False)
        probe = text.createTextCursorByRange(cursor)
        if probe.gotoNextParagraph(False):
            probe.gotoEndOfParagraph(True)
            if probe.getString() == line:
                continue
        text.insertControlCharacter(cursor, 0, False)
        text.insertString(cursor, line, False)
        cursor.setPropertyValue("ParaStyleName", "Caption")
        added += 1
    return added
