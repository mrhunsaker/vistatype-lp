# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Page sizes and margins, and the full-width print page number bar.

As in the Word version, a tablet "page" has the physical size of its screen.
iPad sizes are pixels divided by pixels per inch; "older" sizes are the Word
presets. Bound paper layouts mirror the margins and add a binding margin of
half the margin width to the inside edge.
"""
import re
from typing import Any

from .palette import apply_palette_styles
from .writer_util import has_property
from .writer_util import iter_paragraphs, resolve_paragraph_style

# Not a macro file: an empty tuple keeps these functions out of Tools > Macros. Run macros.py.
g_exportedScripts = ()

VARIABLE = "VistaTypePageLayout"
NBSP = "\u00a0"
BAR_PINK = 0xF4A3D4  # also the color of "pn", which hides it against the bar

# key -> (description, width in, height in)
TABLETS = {
    "IpadMini": ("iPad mini (A20 Pro)", 4.64, 7.10),
    "Ipad11": ("iPad and iPad Air 11-inch", 6.21, 8.94),
    "IpadPro11": ("iPad Pro 11-inch (M5)", 6.32, 9.17),
    "IpadAir13": ("iPad Air 13-inch", 7.76, 10.35),
    "IpadPro13": ("iPad Pro 13-inch (M5)", 7.82, 10.42),
    "Tablet97": ("older 9.7-inch tablet", 5.82, 7.76),
    "Tablet101": ("older 10.1-inch tablet", 5.33, 8.52),
    "Tablet102": ("older 10.2-inch tablet", 6.14, 8.18),
    "Tablet105": ("older 10.5-inch tablet", 6.32, 8.42),
    "Tablet11": ("older 11-inch tablet", 6.30, 9.01),
}
TABLET_MARGIN = 0.2
PAPER_MARGINS = {"1Inch": 1.0, "075Inch": 0.75, "HalfInch": 0.5}


def layouts() -> dict[str, dict[str, Any]]:
    """Every layout by key: width, height, margin and binding in inches."""
    result = {}
    for key, margin in PAPER_MARGINS.items():
        for bound in (False, True):
            result["Letter" + key + ("Bound" if bound else "")] = dict(
                width=8.5, height=11.0, margin=margin, binding=margin / 2 if bound else 0.0)
    for key, (_name, width, height) in TABLETS.items():
        for side, size in (("Portrait", (width, height)), ("Landscape", (height, width))):
            result[key + side] = dict(width=size[0], height=size[1], margin=TABLET_MARGIN, binding=0.0)
    return result


def _hmm(inches: float) -> int:
    return round(inches * 2540)


def text_width_hmm(page: Any) -> int:
    gutter = page.GutterMargin if has_property(page, "GutterMargin") else 0
    return int(page.Width - page.LeftMargin - page.RightMargin - gutter)


def stored_layout(doc: Any) -> str:
    """The layout chosen earlier for this document, or an empty string."""
    properties = doc.getDocumentProperties().getUserDefinedProperties()
    if properties.getPropertySetInfo().hasPropertyByName(VARIABLE):
        value = str(properties.getPropertyValue(VARIABLE))
        return value if value in layouts() else ""
    return ""


def _store(doc: Any, key: str) -> None:
    properties = doc.getDocumentProperties().getUserDefinedProperties()
    if properties.getPropertySetInfo().hasPropertyByName(VARIABLE):
        properties.setPropertyValue(VARIABLE, key)
    else:
        properties.addProperty(VARIABLE, 128, key)  # 128: removable


def apply_page_layout(doc: Any, key: str) -> dict[str, Any]:
    """Set every page style in use to a layout, then refit tabs, pictures and tables."""
    import uno

    from .conversions import resize_images_to_page

    spec = layouts()[key]
    pages = doc.getStyleFamilies().getByName("PageStyles")
    usage = uno.Enum("com.sun.star.style.PageStyleLayout", "MIRRORED" if spec["binding"] else "ALL")
    changed = 0
    for name in pages.getElementNames():
        page = pages.getByName(name)
        if name != "Standard" and not page.isInUse():
            continue
        page.IsLandscape = spec["width"] > spec["height"]
        page.Width, page.Height = _hmm(spec["width"]), _hmm(spec["height"])
        for side in ("Left", "Right", "Top", "Bottom"):
            setattr(page, side + "Margin", _hmm(spec["margin"]))
        page.PageStyleLayout = usage
        if has_property(page, "GutterMargin"):
            page.GutterMargin = _hmm(spec["binding"])
        else:  # OpenOffice: add the binding margin to the inside (left) margin
            page.LeftMargin = _hmm(spec["margin"] + spec["binding"])
        changed += 1
    _store(doc, key)
    width = text_width_hmm(pages.getByName("Standard"))
    set_tab_stops(doc, width)
    height_in = spec["height"] - 2 * spec["margin"]
    resize_images_to_page(doc, width / 2540 - 0.05, height_in - 0.25)
    tables = doc.getTextTables()
    for name in tables.getElementNames():
        table = tables.getByName(name)
        if table.Width > width:
            table.HoriOrient = 6  # fill the space between the margins
    return {"layout": key, "page_styles": changed, "text_width_hmm": width}


def set_tab_stops(doc: Any, position: int) -> None:
    """Right tabs at the right margin for contents and print page number styles."""
    import uno

    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    right = uno.Enum("com.sun.star.style.TabAlign", "RIGHT")
    for word_name, fill in (("TOC 1", "."), ("TOC 2", "."), ("TOC 3", "."), ("TOC 4", "."),
                            ("TOC 5", "."), ("Print Pg Num", " ")):
        name = resolve_paragraph_style(doc, word_name)
        if name is None:
            continue
        stop = uno.createUnoStruct("com.sun.star.style.TabStop")
        stop.Position, stop.Alignment, stop.FillChar, stop.DecimalChar = position, right, fill, "."
        styles.getByName(name).ParaTabStops = (stop,)


def page_label(value: str, styled: bool) -> str:
    """The page number in a "$pg 12" tag or an already formatted bar, else ""."""
    text = value.replace(NBSP, " ").strip()
    if text.startswith("$pg"):
        text = text[3:].strip()
    elif not styled:
        return ""
    parts = [part.strip() for part in text.split("\t") if part.strip()]
    if not parts:
        return ""
    label = re.sub(r"^pn\s*", "", parts[0])
    repeated = re.fullmatch(r"(.+?)\s+pn\s*\1", label)
    if repeated:
        label = repeated[1]
    return label if len(label) <= 20 else ""


def format_page_number_bars(doc: Any) -> int:
    """Make every page number a pink bar: number at the left margin and at the right.

    The right-hand number is preceded by "pn" in the bar's own color, so it can
    be searched for in a PDF but is not seen.
    """
    from .legacy_ports import start_pg_tags_on_own_paragraph

    start_pg_tags_on_own_paragraph(doc)  # keep surrounding text out of the bar
    found = []
    for paragraph in iter_paragraphs(doc):
        styled = paragraph.getPropertyValue("ParaStyleName") == "Print Pg Num"
        label = page_label(paragraph.getString(), styled)
        if label:
            found.append((paragraph, label))
    if not found:
        return 0
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    if not styles.hasByName("Print Pg Num"):
        apply_palette_styles(doc, styles.getByName("Standard").CharHeight)
    bar = styles.getByName("Print Pg Num")
    bar.ParaLeftMargin = bar.ParaRightMargin = bar.ParaFirstLineIndent = 0
    bar.ParaBackColor = BAR_PINK
    bar.ParaBackTransparent = False
    pages = doc.getStyleFamilies().getByName("PageStyles")
    set_tab_stops(doc, text_width_hmm(pages.getByName("Standard")))
    for paragraph, label in found:
        paragraph.setPropertyValue("ParaStyleName", "Print Pg Num")
        text = paragraph.getText()
        cursor = text.createTextCursorByRange(paragraph)
        cursor.setAllPropertiesToDefault()
        cursor.setString("%s\tpn%s" % (label, label))
        hidden = text.createTextCursorByRange(paragraph.getStart())
        hidden.goRight(len(label) + 1, False)
        hidden.goRight(2, True)
        hidden.CharColor = BAR_PINK
    return len(found)
