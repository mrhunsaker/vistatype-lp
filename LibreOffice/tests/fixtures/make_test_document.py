# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Build macro-test.odt, the manual test document. Run from LibreOffice/:

    python3 tests/fixtures/make_test_document.py
"""
import importlib.util
import os
import re
import struct
import tempfile
import zipfile
import zlib

import uno
from com.sun.star.awt import Size
from com.sun.star.beans import PropertyValue

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("probe", os.path.join(HERE, "..", "..", "audit", "live_probe.py"))
P = importlib.util.module_from_spec(spec)
spec.loader.exec_module(P)


def prop(name, value):
    return PropertyValue(Name=name, Value=value)


def png(path, width=900, height=300):
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    row = b"\x00" + b"\x33\x66\x99" * width
    with open(path, "wb") as out:
        out.write(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
                  + chunk(b"IDAT", zlib.compress(row * height)) + chunk(b"IEND", b""))


def embed_picture(odt_path, image_path):
    """Put the picture into the saved package (headless import of it is unreliable)."""
    with zipfile.ZipFile(odt_path) as package:
        parts = [(item, package.read(item)) for item in package.infolist()]
    with zipfile.ZipFile(odt_path, "w", zipfile.ZIP_DEFLATED) as package:
        for item, data in parts:  # original order keeps "mimetype" first and stored
            if item.filename == "content.xml":
                image = (b'<draw:image xlink:href="Pictures/wide.png" xlink:type="simple" '
                         b'xlink:show="embed" xlink:actuate="onLoad"/>')
                data, found = re.subn(
                    rb'(<draw:frame [^>]*?)(/>|>)',
                    lambda m: m[1] + b">" + image + (b"</draw:frame>" if m[2] == b"/>" else b""), data)
                assert found == 1, "expected one picture frame"
            elif item.filename == "META-INF/manifest.xml":
                data = data.replace(b"</manifest:manifest>", b'<manifest:file-entry '
                                    b'manifest:full-path="Pictures/wide.png" '
                                    b'manifest:media-type="image/png"/></manifest:manifest>')
            package.writestr(item, data)
        package.write(image_path, "Pictures/wide.png")


def build(doc):
    text = doc.getText()
    cursor = text.createTextCursor()

    def para(*runs, style="Standard"):
        """Add a paragraph; each run is a string or (string, {property: value})."""
        cursor.gotoEnd(False)
        cursor.ParaStyleName = style
        cursor.setAllPropertiesToDefault()
        cursor.setPropertyToDefault("CharStyleName")
        cursor.setPropertyToDefault("CharCaseMap")
        cursor.setPropertyValue("HyperLinkURL", "")
        for run in runs:
            value, props = (run, {}) if isinstance(run, str) else run
            cursor.gotoEnd(False)
            start = cursor.getStart()
            text.insertString(cursor, value, False)
            span = text.createTextCursorByRange(start)
            span.gotoEnd(True)
            span.setAllPropertiesToDefault()
            span.setPropertyToDefault("CharStyleName")  # not reset by the call above
            span.setPropertyToDefault("CharCaseMap")
            span.setPropertyValue("HyperLinkURL", "")
            for key, setting in props.items():
                span.setPropertyValue(key, setting)
        cursor.gotoEnd(False)
        text.insertControlCharacter(cursor, 0, False)

    def table(rows):
        cursor.gotoEnd(False)
        cursor.ParaStyleName = "Standard"
        cursor.setAllPropertiesToDefault()
        grid = doc.createInstance("com.sun.star.text.TextTable")
        grid.initialize(len(rows), len(rows[0]))
        text.insertTextContent(cursor, grid, False)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                grid.getCellByName("ABCDEF"[c] + str(r + 1)).setString(value)
        return grid

    para("VistaType Macro Test Document", style="Title")
    para("1. Headings", style="Heading 1")
    for level in (2, 3, 4, 5):
        para("Heading level %d" % level, style="Heading %d" % level)

    para("2. Body text and sizes", style="Heading 1")
    para("Standard paragraph with no direct formatting.")
    para("Text body paragraph.", style="Text body")
    para(("This sentence has a hand-applied 9 pt size. ", {"CharHeight": 9.0}),
         ("Bold 11 pt. ", {"CharHeight": 11.0, "CharWeight": 150.0}),
         ("Italic words here.", {"CharPosture": uno.Enum("com.sun.star.awt.FontSlant", "ITALIC")}))
    para("Preformatted Text style keeps its own size.", style="Preformatted Text")
    para("Select this sentence, then run SetSelectedText18pt.")

    para("3. Cleanup targets", style="Heading 1")
    for line in ("Two  spaces   and    many spaces.", "Space before punctuation , like this ; and this .",
                 "   Leading and trailing spaces.   ", "\tLeading and trailing tabs.\t",
                 "Space and tab \t together.", "Non-breaking\u00a0spaces\u00a0here.",
                 "Zero\u200bwidth\u200bspace.", "Soft hy\u00adphen, double -- hyphen, spaced - hyphen.",
                 "En dash \u2013 spaced and em dash \u2014 spaced.", "Fractions: \u00bd \u00bc \u00be \u2153.",
                 "Square bullets: \u25aa one \u25a0 two \u25a1 three.", "First line\nafter a manual line break."):
        para(line)
    para("Ordinals: 1", ("st", {"CharEscapement": 33, "CharEscapementHeight": 58}),
         " and 2", ("nd", {"CharEscapement": 33, "CharEscapementHeight": 58}), ".")
    para(("Small caps words", {"CharCaseMap": 4}), " followed by normal words.")
    para("Underlined tab:", ("\t", {"CharUnderline": 1}), "end.")
    para(("White text that should turn automatic.", {"CharColor": 0xFFFFFF}))
    para(("Strong Emphasis text.", {"CharStyleName": "Strong Emphasis"}))
    para("Link: ", ("example website", {"HyperLinkURL": "https://example.com"}), " and ",
         ("email", {"HyperLinkURL": "mailto:person@example.com"}), ".")
    para("Three blank paragraphs follow.")
    for _ in range(3):
        para("")
    para("A page tag inside a line $pg 12 should move to its own paragraph.")

    styles = doc.StyleFamilies.getByName("ParagraphStyles")
    for name in ("Heading #2", "Body text (1)"):  # ABBYY FineReader style names
        styles.insertByName(name, doc.createInstance("com.sun.star.style.ParagraphStyle"))
        para('This paragraph uses the imported "%s" style.' % name, style=name)

    para("4. Lists", style="Heading 1")
    for item in ("Bullet one", "Bullet two", "Bullet three"):
        para(item, style="List 1")
    for item in ("Numbered one", "Numbered two", "Numbered three"):
        para(item, style="Numbering 1")

    para("5. Tables", style="Heading 1")
    para("First table: TransposeFirstLargePrintTable swaps its rows and columns.")
    table([["Name", "Mon", "Tue"], ["Ana", "1", "2"], ["Ben", "3", "4"]])
    para("Second table: empty cells for FillEmptyLargePrintTableCells.")
    table([["Item", "Qty", "Note"], ["Pens", "", "blue"], ["", "4", ""]])
    para("Third table: merged heading cell.")
    merged = table([["Merged heading", ""], ["Left", "Right"]])
    span = merged.createCursorByCellName("A1")
    span.goRight(1, True)
    span.mergeRange()

    para("6. Graphics", style="Heading 1")
    para("The picture below is 9 inches wide and should shrink.")
    graphic = doc.createInstance("com.sun.star.text.TextGraphicObject")
    graphic.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
    graphic.setSize(Size(22860, 7620))
    graphic.Description = "A wide blue rectangle."
    cursor.gotoEnd(False)
    text.insertTextContent(cursor, graphic, False)
    text.insertControlCharacter(cursor, 0, False)

    para("Figure 1. A blue rectangle.", style="Caption")

    para("7. Fill-in line", style="Heading 1")
    para("Click at the end of this line, then run InsertCountedFillInLine. Name:")

    para("8. Contents-style lines, footnote and second page", style="Heading 1")
    para("Chapter One\t3")
    para("Chapter Two\t17")
    para("A sentence with a footnote.")
    cursor.gotoEnd(False)
    cursor.goLeft(1, False)
    note = doc.createInstance("com.sun.star.text.Footnote")
    text.insertTextContent(cursor, note, False)
    note.setString("Footnote text.")
    cursor.gotoEnd(False)
    cursor.BreakType = uno.Enum("com.sun.star.style.BreakType", "PAGE_BEFORE")
    text.insertString(cursor, "This paragraph starts page 2.", False)

    page = doc.StyleFamilies.getByName("PageStyles").getByName("Standard")
    page.HeaderIsOn = True
    page.HeaderText.setString("VistaType test header")
    page.FooterIsOn = True
    footer = page.FooterText
    end = footer.createTextCursor()
    footer.insertString(end, "Page ", False)
    number = doc.createInstance("com.sun.star.text.textfield.PageNumber")
    number.NumberingType = 4  # ARABIC
    number.SubType = uno.Enum("com.sun.star.text.PageNumberType", "CURRENT")
    footer.insertTextContent(end, number, False)


def main():
    process, profile = P.start_soffice(2140)
    try:
        P.Ctx.desktop = P.connect(2140)
        doc = P.new_doc()
        with tempfile.TemporaryDirectory() as folder:
            image = os.path.join(folder, "wide.png")
            png(image)
            build(doc)
            target = os.path.join(HERE, "macro-test.odt")
            doc.storeToURL(uno.systemPathToFileUrl(target), (prop("FilterName", "writer8"),))
            embed_picture(target, image)
        doc.close(True)
        print(target)
    finally:
        P.stop_soffice(process, profile)


if __name__ == "__main__":
    main()
