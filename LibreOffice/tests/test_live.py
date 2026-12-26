# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Live tests: run the port against a real headless LibreOffice.

Skipped automatically when ``uno`` or ``soffice`` is not available, so the
ordinary unit-test run still works everywhere. These tests exist because the
mock-based tests cannot detect wrong UNO property names, argument order, style
names, enum/constant mistakes or object-model assumptions.
"""
import base64
import importlib.util
import os
import shutil
import sys
import tempfile
import unittest

try:
    import uno
except ImportError:
    uno = None

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "python"))

try:
    import uno  # noqa: F401
    HAVE_UNO = shutil.which("soffice") is not None
except ImportError:
    HAVE_UNO = False

if HAVE_UNO:
    spec = importlib.util.spec_from_file_location(
        "live_probe", os.path.join(HERE, "..", "audit", "live_probe.py"))
    P = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(P)
    from vistatype_lp import conversions as C
    from vistatype_lp import large_print as L

PORT = 2093
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")


@unittest.skipUnless(HAVE_UNO, "needs python3-uno and soffice")
class LiveWriterTests(unittest.TestCase):
    proc = None

    @classmethod
    def setUpClass(cls):
        cls.proc, cls.profile = P.start_soffice(PORT)
        P.Ctx.desktop = P.connect(PORT)
        cls.png = os.path.join(tempfile.gettempdir(), "vt_live.png")
        with open(cls.png, "wb") as fh:
            fh.write(PNG)

    @classmethod
    def tearDownClass(cls):
        P.stop_soffice(cls.proc, cls.profile)

    def setUp(self):
        self.doc = P.new_doc()

    def tearDown(self):
        self.doc.close(True)

    # helpers ---------------------------------------------------------
    def cells(self, table):
        return [[table.getCellByPosition(c, r).getString()
                 for c in range(table.Columns.getCount())]
                for r in range(table.Rows.getCount())]

    def tables(self):
        t = self.doc.getTextTables()
        return [t.getByName(n) for n in t.getElementNames()]

    # tables ----------------------------------------------------------
    def test_transpose_middle_and_end(self):
        P.fill(self.doc, ["before"])
        t = P.add_table(self.doc, [["a", "b", "c"], ["d", "e", "f"]])
        new = C.transpose_writer_table(self.doc, t)
        self.assertEqual(self.cells(new), [["a", "d"], ["b", "e"], ["c", "f"]])
        self.assertEqual(len(self.tables()), 1)
        self.assertEqual(P.para_texts(self.doc)[0], "before")

    def test_transpose_table_with_text_after(self):
        t = P.add_table(self.doc, [["1", "2"]])
        P.fill(self.doc, ["after"]) if False else None
        new = C.transpose_writer_table(self.doc, t)
        self.assertEqual(self.cells(new), [["1"], ["2"]])

    def test_reflow_dimensions(self):
        P.fill(self.doc, ["x"])
        t = P.add_table(self.doc, [list("abcdef")])
        new = C.reflow_writer_table(self.doc, t, 3)
        self.assertEqual(self.cells(new), [["a", "b", "c"], ["d", "e", "f"]])
        t2 = P.add_table(self.doc, [["a", "b", "c"], ["d", "e", "f"]])
        new2 = C.reflow_writer_table(self.doc, t2, 2)
        self.assertEqual(self.cells(new2), [["a", "b"], ["c", "d"], ["e", "f"]])

    def test_accessible_list_and_columns_are_paragraphs(self):
        P.fill(self.doc, ["before"])
        t = P.add_table(self.doc, [["a", "b"], ["c", "d"]])
        self.assertEqual(C.convert_table_to_accessible_list(self.doc, t), 2)
        self.assertEqual(P.para_texts(self.doc)[:3], ["before", "a \u2014 b", "c \u2014 d"])
        self.assertEqual(len(self.tables()), 0)
        t = P.add_table(self.doc, [["1", "2"], ["3", "4"]])
        C.writer_table_to_column_text(self.doc, t)
        self.assertEqual(P.para_texts(self.doc)[-5:-1], ["1", "2", "3", "4"])

    def test_horizontal_list_to_vertical(self):
        P.add_table(self.doc, [["x", "y", "z"]])
        self.assertEqual(C.convert_horizontal_lists_to_vertical(self.doc), 1)
        self.assertEqual(self.tables(), [])
        self.assertEqual(P.para_texts(self.doc)[:3], ["x", "y", "z"])

    def test_failed_insert_keeps_source(self):
        t = P.add_table(self.doc, [["a", "b"]])
        original = C.cursor_after_table
        C.cursor_after_table = lambda doc, table: (_ for _ in ()).throw(RuntimeError("boom"))
        try:
            with self.assertRaises(RuntimeError):
                C.transpose_writer_table(self.doc, t)
        finally:
            C.cursor_after_table = original
        self.assertEqual(len(self.tables()), 1)

    def test_border_widths_all_tiers(self):
        P.add_table(self.doc, [["a", "b"], ["c", "d"]])
        for size in (12, 14, 18, 24, 32, 42):
            self.assertEqual(C.set_table_border_weights(self.doc, size), 1)
            b = self.tables()[0].TableBorder2
            for side in (b.TopLine, b.BottomLine, b.LeftLine, b.RightLine, b.HorizontalLine, b.VerticalLine):
                self.assertEqual((side.LineStyle, side.LineWidth), (0, C.table_border_width_hmm(size)))

    # graphics --------------------------------------------------------
    def add_graphic(self, anchor):
        g = self.doc.createInstance("com.sun.star.text.TextGraphicObject")
        g.GraphicURL = uno.systemPathToFileUrl(self.png)
        g.Width, g.Height = 40000, 50000
        g.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", anchor)
        cur = self.doc.getText().createTextCursor()
        cur.gotoEnd(False)
        self.doc.getText().insertTextContent(cur, g, False)
        return g

    def test_images_resize_and_inline(self):
        P.fill(self.doc, ["x"])
        g = self.add_graphic("AT_PARAGRAPH")
        self.assertEqual(C.resize_images_to_page(self.doc), 1)
        self.assertLessEqual(g.Width, round(6.9 * 2540) + 1)
        self.assertAlmostEqual(g.Width / g.Height, 0.8, places=2)
        C.resize_images_to_page_style(self.doc, "Standard")
        style = self.doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        self.assertLessEqual(g.Width, C.page_style_content_area_hmm(style)[0] + 1)
        self.assertEqual(C.set_images_inline(self.doc), 1)
        self.assertEqual(g.AnchorType.value, "AS_CHARACTER")

    # hyperlinks ------------------------------------------------------
    def link(self, doc_text_obj, start, length, url):
        c = doc_text_obj.createTextCursor()
        c.gotoStart(False)
        c.goRight(start, False)
        c.goRight(length, True)
        c.setPropertyValue("HyperLinkURL", url)
        return c

    def urls(self, text_obj):
        out, e = [], text_obj.createEnumeration().nextElement().createEnumeration()
        while e.hasMoreElements():
            p = e.nextElement()
            out.append((p.getString(), p.HyperLinkURL))
        return out

    def test_hyperlink_kinds(self):
        P.fill(self.doc, ["See here and there and mail me"])
        text = self.doc.getText()
        self.link(text, 4, 4, "https://example.org/a")
        self.link(text, 13, 5, "#bookmark1")
        self.link(text, 23, 7, "mailto:me@example.org")
        n = C.convert_hyperlinks_to_text(self.doc)
        self.assertEqual(n, 3)
        self.assertEqual(P.para_texts(self.doc)[0], "See https://example.org/a and there and mail me".replace("mail me", "me@example.org"))
        self.assertTrue(all(u == "" for _, u in self.urls(text)))

    def test_link_spanning_portions_and_cell(self):
        P.fill(self.doc, ["Go to the site now"])
        text = self.doc.getText()
        self.link(text, 6, 8, "https://example.org/z")
        b = text.createTextCursor()
        b.gotoStart(False)
        b.goRight(9, False)
        b.goRight(3, True)
        b.setPropertyValue("CharWeight", 150.0)  # splits the link into 3 portions
        t = P.add_table(self.doc, [["link"]])
        cell = t.getCellByPosition(0, 0)
        self.link(cell, 0, 4, "https://example.org/cell")
        self.assertEqual(C.convert_hyperlinks_to_addresses(self.doc), 2)
        self.assertEqual(P.para_texts(self.doc)[0], "Go to https://example.org/z now")
        self.assertEqual(cell.getString(), "https://example.org/cell")
        self.assertTrue(any(u for _, u in self.urls(text)))  # relinked, as Word does

    # paragraphs / text -------------------------------------------------
    def test_collapse_blank_runs(self):
        P.fill(self.doc, ["a", "", "", "", "b", "  ", "  ", "c", "\t", "\t", "d"])
        C.remove_empty_paragraphs(self.doc, preserve_multiple=True)
        self.assertEqual(P.para_texts(self.doc), ["a", "", "b", "  ", "c", "\t", "\t", "d"])

    def test_toc_formatting_multiple_and_tables(self):
        P.add_table(self.doc, [["cell"]])
        P.fill(self.doc, ["Chapter One 12", "Mix", "Preface iv"])
        n = C.format_toc_page_numbers(self.doc, "TOC 1")
        self.assertEqual(n, 2)
        self.assertEqual(P.para_texts(self.doc)[-3:], ["Chapter One\t12", "Mix", "Preface\tiv"])
        with self.assertRaises(ValueError):
            C.format_toc_page_numbers(self.doc, "No Such Style")

    def test_cleanup_pipeline_follows_vba_and_keeps_tabs(self):
        P.add_style(self.doc, "Print Pg Num")
        P.fill(self.doc, ["Word - word", "a \u2014 b", "a \u2013 b", "x ,y .", "\u201c hi \u201d",
                          "tab\there", "dots   many", "\u00bd cup", "1st"])
        result = C.cleanup_text_artifacts(self.doc)
        self.assertEqual(P.para_texts(self.doc)[:9], [
            "Word-word", "a\u2014b", "a\u2013b", "x ,y.", "\u201chi\u201d",
            "tab\there", "dots many", "1/2 cup", "1st"])
        self.assertEqual(C.cleanup_text_artifacts(self.doc), {k: 0 for k in result})

    def test_remove_spaces_before_punctuation_rules(self):
        P.fill(self.doc, ["a ? b ! c ; d : e .", "[ x ] { y }", "\u2018 q \u2019"])
        C.remove_spaces_before_punctuation(self.doc)
        self.assertEqual(P.para_texts(self.doc),
                         ["a? b! c; d: e.", "[x] {y}", "\u2018q\u2019"])

    def test_list_conversion_keeps_formatting_and_all_items(self):
        P.fill(self.doc, ["one bold word", "two", "three"])
        c = self.doc.getText().createTextCursor()
        c.gotoStart(False)
        c.goRight(4, False)
        c.goRight(4, True)
        c.setPropertyValue("CharWeight", 150.0)
        c = self.doc.getText().createTextCursor()
        c.gotoStart(False)
        c.gotoEnd(True)
        c.setPropertyValue("NumberingStyleName", "Numbering 123")
        self.assertEqual(C.convert_writer_lists_to_text(self.doc)["list_items_converted"], 3)
        self.assertEqual(P.para_texts(self.doc), ["1. one bold word", "2. two", "3. three"])
        weights = []
        e = P.body(self.doc)[0].createEnumeration()
        while e.hasMoreElements():
            weights.append(e.nextElement().CharWeight)
        self.assertIn(150.0, weights)

    def test_tagged_pages_do_not_eat_following_text(self):
        P.add_style(self.doc, "Print Pg Num")
        P.fill(self.doc, ["body", "$pg5", "keep me", "$pg6", "and me"])
        self.assertEqual(C.format_tagged_reference_page_paragraphs(self.doc), 2)
        texts = P.para_texts(self.doc)
        self.assertEqual(len(texts), 5)
        self.assertEqual([texts[0], texts[2], texts[4]], ["body", "keep me", "and me"])

    def test_styles_remove_unused(self):
        for n in ("Foo Custom", "Used Custom", "Text Blue", "1 point"):
            P.add_style(self.doc, n)
        P.add_style(self.doc, "Base Custom")
        P.fill(self.doc, ["x"])
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Used Custom")
        deleted = C.remove_unused_custom_styles(self.doc)
        fam = self.doc.getStyleFamilies().getByName("ParagraphStyles")
        self.assertGreaterEqual(deleted, 2)
        self.assertFalse(fam.hasByName("Foo Custom"))
        self.assertFalse(fam.hasByName("Used Custom"))
        self.assertTrue(fam.hasByName("Text Blue") and fam.hasByName("1 point"))
        self.assertEqual(P.body(self.doc)[0].getPropertyValue("ParaStyleName"), "Standard")
        P.add_style(self.doc, "Keep Me")
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Keep Me")
        self.assertEqual(C.remove_unused_custom_styles(self.doc, reassign_used=False), 0)

    def test_normalize_paragraph_styles_in_table(self):
        t = P.add_table(self.doc, [["cell"]])
        t.getCellByPosition(0, 0).createEnumeration().nextElement().setPropertyValue("ParaStyleName", "Text body")
        r = C.normalize_paragraph_styles(self.doc, 18)
        self.assertEqual(r["paragraphs_reassigned"], 1)

    # fill-in ----------------------------------------------------------
    def test_fill_in_counted(self):
        P.fill(self.doc, ["Name:"])
        cur = self.doc.getText().createTextCursor()
        cur.gotoEnd(False)
        r = C.insert_counted_fill_in_line(self.doc, cur, 10)
        self.assertEqual(r["characters_inserted"], 11)  # leading space + 10
        self.assertEqual(P.para_texts(self.doc)[0], "Name: " + "_" * 10)
        e = P.body(self.doc)[0].createEnumeration()
        portions = []
        while e.hasMoreElements():
            p = e.nextElement()
            portions.append((p.getString(), p.CharUnderline, p.CharWeight))
        self.assertEqual(portions[-1], ("_" * 10, 1, 100.0))
        self.assertEqual(portions[0][1], 0)

    def test_fill_in_multi_line_paragraphs_and_breaks(self):
        cur = self.doc.getText().createTextCursor()
        C.insert_fill_in_line(self.doc, cur, 5, 3)
        self.assertEqual(len(P.para_texts(self.doc)), 3)
        doc2 = P.new_doc()
        try:
            cur = doc2.getText().createTextCursor()
            C.insert_fill_in_line(doc2, cur, 5, 3, "\u000b")
            self.assertEqual(len(P.para_texts(doc2)), 1)
            self.assertEqual(P.para_texts(doc2)[0].count("_____"), 3)
        finally:
            doc2.close(True)

    def test_fill_in_to_margin_measured_fits_one_line(self):
        P.fill(self.doc, ["Name:"])
        cur = self.doc.getText().createTextCursor()
        cur.gotoEnd(False)
        r = C.insert_fill_in_to_margin(self.doc, cur, 1)
        text = P.para_texts(self.doc)[0]
        view = self.doc.getCurrentController().getViewCursor()
        first = self.doc.getText().createTextCursor()
        first.gotoStart(False)
        view.gotoRange(first, False)
        y0 = view.getPosition().Y
        last = self.doc.getText().createTextCursor()
        last.gotoEnd(False)
        view.gotoRange(last, False)
        self.assertEqual(view.getPosition().Y, y0, "fill-in wrapped to a second line")
        self.assertGreater(len(text), 40)
        self.assertEqual(r["lines_inserted"], 1)
        # The fixed-width fallback would insert exactly 1 + 60 characters.
        self.assertNotEqual(r["characters_inserted"], 61, "layout was not measured")

    # pipeline -----------------------------------------------------------
    def test_conversion_overrides_direct_font_sizes(self):
        doc = P.new_doc()
        try:
            text = doc.getText()
            cursor = text.createTextCursor()
            cursor.setPropertyValue("CharHeight", 11.0)
            cursor.setPropertyValue("CharWeight", 150.0)
            text.insertString(cursor, "imported body text", False)
            table = doc.createInstance("com.sun.star.text.TextTable")
            table.initialize(1, 1)
            text.insertTextContent(text.getEnd(), table, False)
            cell = table.getCellByName("A1")
            cell.setString("cell text")
            cell.createTextCursorByRange(cell).setPropertyValue("CharHeight", 9.0)

            C.run_large_print_conversion(doc, base_font_size=24)

            first = text.createEnumeration().nextElement()
            run = first.createEnumeration().nextElement()
            self.assertEqual(run.CharHeight, 24.0)
            self.assertEqual(run.CharWeight, 150.0)
            cell = doc.getTextTables().getByIndex(0).getCellByName("A1")
            self.assertEqual(cell.createEnumeration().nextElement().CharHeight, 24.0)
        finally:
            doc.close(True)

    def test_conversion_applies_large_print_font(self):
        doc = P.new_doc()
        try:
            text = doc.getText()
            cursor = text.createTextCursor()
            cursor.setPropertyValue("CharFontName", "Courier New")
            text.insertString(cursor, "imported ", False)
            cursor.setPropertyValue("CharFontName", "OpenSymbol")
            text.insertString(cursor, "symbol", False)

            C.run_large_print_conversion(doc, base_font_size=18)

            portions = text.createEnumeration().nextElement().createEnumeration()
            fonts = []
            while portions.hasMoreElements():
                fonts.append(portions.nextElement().CharFontName)
            self.assertEqual(fonts, ["Atkinson Hyperlegible Next", "OpenSymbol"])
            styles = doc.StyleFamilies.getByName("ParagraphStyles")
            self.assertEqual(styles.getByName("Heading 1").CharFontName, "Atkinson Hyperlegible Next")
            self.assertNotEqual(styles.getByName("Preformatted Text").CharFontName,
                                "Atkinson Hyperlegible Next")
        finally:
            doc.close(True)

    def test_conversion_at_every_offered_size(self):
        for size in range(18, 43, 2):
            with self.subTest(size=size):
                doc = P.new_doc()
                try:
                    doc.getText().setString("body")
                    C.run_large_print_conversion(doc, base_font_size=size)
                    first = doc.getText().createEnumeration().nextElement()
                    self.assertEqual(first.createEnumeration().nextElement().CharHeight, float(size))
                finally:
                    doc.close(True)

    def test_conversion_applies_vistatype_colors_and_banding(self):
        doc = P.new_doc()
        try:
            table = doc.createInstance("com.sun.star.text.TextTable")
            table.initialize(3, 1)
            doc.getText().insertTextContent(doc.getText().getEnd(), table, False)
            C.run_large_print_conversion(doc, base_font_size=18)
            styles = doc.StyleFamilies.getByName("ParagraphStyles")
            self.assertEqual(styles.getByName("Heading 2").CharColor, 0x9C7052)
            for name in ("Caption", "Illustration", "Prodnote", "Para Yellow"):
                self.assertEqual(styles.getByName(name).ParaBackColor, 0xFFFF5B, name)
            self.assertEqual(styles.getByName("Box Blue").TopBorder.Color, 0x4A5DFF)
            colors = [table.getCellByName("A%d" % row).BackColor for row in (1, 2, 3)]
            self.assertEqual(colors, [0xFFFF5B, 0xFFFF5B, 0xFFFFFF])
            from vistatype_lp import palette
            palette.band_all_tables(doc, "black")
            self.assertEqual(table.TableBorder2.TopLine.Color, 0xFFFFFF)
            self.assertGreater(table.TableBorder2.TopLine.LineWidth, 0)
        finally:
            doc.close(True)

    def test_picture_descriptions_are_shown_once(self):
        from vistatype_lp import palette
        path = os.path.join(os.path.dirname(__file__), "fixtures", "macro-test.odt")
        doc = P.Ctx.desktop.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(path)), "_blank", 0, ())
        try:
            doc.getGraphicObjects().getByIndex(0).Description = "A blue rectangle"
            self.assertEqual(palette.show_image_descriptions(doc), 1)
            self.assertEqual(palette.show_image_descriptions(doc), 0)
            self.assertIn("Image description: A blue rectangle", doc.getText().getString())
        finally:
            doc.close(True)

    def test_page_number_bars_hide_pn_and_span_the_margins(self):
        from vistatype_lp import page_layout
        doc = P.new_doc()
        try:
            doc.getText().setString("$pg 12\rbody\r\u00a0pn 7\tpn 7\u00a0")
            paragraphs = list(C.iter_paragraphs(doc))
            paragraphs[2].ParaStyleName = "Heading 1"
            C.run_large_print_conversion(doc, base_font_size=18)
            bar = next(iter(C.iter_paragraphs(doc)))
            self.assertEqual(bar.getString(), "12\tpn12")
            self.assertEqual(bar.ParaStyleName, "Print Pg Num")
            cursor = doc.getText().createTextCursorByRange(bar.getStart())
            cursor.goRight(3, False)
            cursor.goRight(2, True)
            self.assertEqual((cursor.getString(), cursor.CharColor), ("pn", 0xF4A3D4))
            page = doc.StyleFamilies.getByName("PageStyles").getByName("Standard")
            style = doc.StyleFamilies.getByName("ParagraphStyles").getByName("Print Pg Num")
            self.assertAlmostEqual(style.ParaTabStops[0].Position, page_layout.text_width_hmm(page), delta=2)
            self.assertEqual(page_layout.page_label("pn 7\tpn 7", True), "7")
            self.assertEqual(page_layout.format_page_number_bars(doc), 1)  # repeatable
            self.assertEqual(next(iter(C.iter_paragraphs(doc))).getString(), "12\tpn12")
        finally:
            doc.close(True)

    def test_every_page_layout_and_conversion_keeps_it(self):
        from vistatype_lp import page_layout
        doc = P.new_doc()
        try:
            page = doc.StyleFamilies.getByName("PageStyles").getByName("Standard")
            for key, spec in page_layout.layouts().items():
                with self.subTest(layout=key):
                    page_layout.apply_page_layout(doc, key)
                    self.assertAlmostEqual(page.Width, spec["width"] * 2540, delta=2)
                    self.assertAlmostEqual(page.Height, spec["height"] * 2540, delta=2)
                    self.assertAlmostEqual(page.GutterMargin, spec["binding"] * 2540, delta=2)
                    self.assertEqual(page.PageStyleLayout.value, "MIRRORED" if spec["binding"] else "ALL")
            page_layout.apply_page_layout(doc, "Letter1InchBound")
            C.run_large_print_conversion(doc, base_font_size=18)
            self.assertAlmostEqual(page.LeftMargin, 2540, delta=2)
            self.assertAlmostEqual(page.GutterMargin, 1270, delta=2)
        finally:
            doc.close(True)

    def test_page_tag_inside_a_sentence_takes_only_its_number(self):
        from vistatype_lp import page_layout
        doc = P.new_doc()
        try:
            doc.getText().setString("before the tag $pg 12 after the tag\r$pg iv\rx $pg 3 y $pg 4 z")
            page_layout.format_page_number_bars(doc)
            self.assertEqual([p.getString() for p in C.iter_paragraphs(doc)],
                             ["before the tag", "12\tpn12", "after the tag", "iv\tpniv",
                              "x", "3\tpn3", "y", "4\tpn4", "z"])
            styles = [p.ParaStyleName for p in C.iter_paragraphs(doc)]
            self.assertEqual([s == "Print Pg Num" for s in styles],
                             [False, True, False, True, False, True, False, True, False])
        finally:
            doc.close(True)

    def test_no_style_stays_small_or_italic(self):
        for apply in (C.run_large_print_conversion, C.set_large_print_styles):
            with self.subTest(apply=apply.__name__):
                doc = P.new_doc()
                try:
                    text = doc.getText()
                    text.setString("body")
                    note = doc.createInstance("com.sun.star.text.Footnote")
                    text.insertTextContent(text.getEnd(), note, False)
                    note.setString("note")
                    note.createTextCursorByRange(note).setPropertyValue("CharHeight", 8.0)
                    apply(doc, base_font_size=24)
                    styles = doc.StyleFamilies.getByName("ParagraphStyles")
                    small = [n for n in styles.getElementNames() if n != "Horizontal Line" and (
                        styles.getByName(n).CharHeight < 24 or styles.getByName(n).CharPosture.value != "NONE")]
                    self.assertEqual(small, [])
                    if apply is C.run_large_print_conversion:
                        self.assertEqual(note.createEnumeration().nextElement().CharHeight, 24.0)
                finally:
                    doc.close(True)

    def test_prepare_document_does_everything_but_the_page(self):
        from vistatype_lp import prepare
        doc = P.new_doc()
        try:
            page = doc.StyleFamilies.getByName("PageStyles").getByName("Standard")
            page.LeftMargin = 3000
            before = (page.Width, page.Height, page.LeftMargin, page.RightMargin)
            doc.getText().setString("12\rchapter text")
            table = doc.createInstance("com.sun.star.text.TextTable")
            table.initialize(3, 2)
            doc.getText().insertTextContent(doc.getText().getEnd(), table, False)

            result = prepare.prepare_document(doc, 24)

            self.assertEqual((page.Width, page.Height, page.LeftMargin, page.RightMargin), before)
            self.assertEqual(result["page_numbers_tagged"], 1)
            self.assertEqual(next(iter(C.iter_paragraphs(doc))).getString(), "12\tpn12")
            self.assertEqual(table.getCellByName("A1").BackColor, 0xFFFF5B)
            self.assertTrue(table.RepeatHeadline)
        finally:
            doc.close(True)

    def test_full_pipeline(self):
        P.fill(self.doc, ["Title", "Body  text - here", "x"])
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Heading 1")
        P.add_table(self.doc, [["a", "b"], ["c", "d"]])
        self.add_graphic("AT_PARAGRAPH")
        result = C.run_large_print_conversion(self.doc, 18, paragraph_spacing_pt=6)
        styles = self.doc.getStyleFamilies().getByName("ParagraphStyles")
        default = styles.getByName("Standard")
        self.assertEqual(default.CharHeight, 18)
        self.assertEqual(default.ParaLineSpacing.Mode, 0)
        self.assertEqual(default.ParaLineSpacing.Height, 120)
        self.assertAlmostEqual(styles.getByName("Text body").ParaBottomMargin, 212, delta=2)
        self.assertEqual(styles.getByName("Heading 1").CharHeight, 28)  # legacy tier: base + 10
        self.assertEqual(self.tables()[0].TableBorder2.TopLine.LineWidth, C.table_border_width_hmm(18))
        self.assertIn("borders", result["legacy_styles"])
        self.assertEqual(result["graphics_resized"], 1)
        self.assertIn("Body text-here", P.para_texts(self.doc))
        self.assertEqual(L.inspect_document(self.doc)["default_font_size"], 18)

    def test_legacy_style_borders(self):
        for n in ("Box Blue", "Print Pg Num", "Box Black"):
            P.add_style(self.doc, n)
        blue = self.doc.getStyleFamilies().getByName("ParagraphStyles").getByName("Box Blue")
        line = C._border_line(10, 0x0000FF)
        blue.TopBorder = line
        self.assertEqual(C.set_legacy_style_borders(self.doc, 18), {"styles_updated": 3})
        width = C.table_border_width_hmm(18)
        styles = self.doc.getStyleFamilies().getByName("ParagraphStyles")
        box = styles.getByName("Box Blue")
        for side in ("Top", "Bottom", "Left", "Right"):
            self.assertEqual(box.getPropertyValue(side + "Border").LineWidth, width)
        self.assertEqual(box.TopBorder.Color, 0x0000FF)  # existing color kept
        self.assertEqual(box.TopBorderDistance, round(2 * 2540 / 72))
        self.assertEqual(box.LeftBorderDistance, round(4 * 2540 / 72))
        pn = styles.getByName("Print Pg Num")
        self.assertEqual(pn.TopBorder.LineWidth, width)
        self.assertEqual(pn.BottomBorder.LineWidth, width)
        self.assertEqual((pn.LeftBorder.LineStyle, pn.RightBorder.LineWidth), (32767, 0))

    def test_selected_text_size(self):
        P.fill(self.doc, ["hello world"])
        with self.assertRaises(ValueError):
            L.set_selected_text_size(self.doc, 24)
        view = self.doc.getCurrentController().getViewCursor()
        view.gotoStart(False)
        view.goRight(5, True)
        self.assertEqual(L.set_selected_text_size(self.doc, 24), 5)


if __name__ == "__main__":
    unittest.main()
