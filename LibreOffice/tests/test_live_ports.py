# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Live tests for the ports of previously unported VBA routines (legacy_ports)."""
import os
import tempfile
import unittest

from test_live import HAVE_UNO

if HAVE_UNO:
    import uno
    from test_live import P, C
    from vistatype_lp import legacy_ports as LP
    from vistatype_lp.writer_util import selected_paragraphs  # noqa: F401


def _runs(paragraph):
    out, e = [], paragraph.createEnumeration()
    while e.hasMoreElements():
        out.append(e.nextElement())
    return out


@unittest.skipUnless(HAVE_UNO, "needs python3-uno and soffice")
class LivePortTests(unittest.TestCase):
    PORT = 2094

    @classmethod
    def setUpClass(cls):
        cls.proc, cls.profile = P.start_soffice(cls.PORT)
        P.Ctx.desktop = P.connect(cls.PORT)

    @classmethod
    def tearDownClass(cls):
        P.stop_soffice(cls.proc, cls.profile)

    def setUp(self):
        self.doc = P.new_doc()

    def tearDown(self):
        self.doc.close(True)

    def cursor_at(self, offset, length=0):
        c = self.doc.getText().createTextCursor()
        c.gotoStart(False)
        c.goRight(offset, False)
        if length:
            c.goRight(length, True)
        return c

    # --- common cleanup steps ------------------------------------------------
    def test_strong_to_bold_and_white_text(self):
        P.fill(self.doc, ["strong word", "white text"])
        c = self.cursor_at(0, 6)
        c.setPropertyValue("CharStyleName", "Strong Emphasis")
        paragraphs = P.body(self.doc)
        w = self.doc.getText().createTextCursorByRange(paragraphs[1].getStart())
        w.gotoEndOfParagraph(True)
        w.setPropertyValue("CharColor", 0xFFFFFF)
        self.assertEqual(LP.replace_strong_with_bold(self.doc), 1)
        c = self.cursor_at(0, 6)
        self.assertEqual((c.CharStyleName, c.CharWeight), ("", 150.0))
        self.assertEqual(LP.replace_white_text_with_automatic(self.doc), 1)
        w = self.doc.getText().createTextCursorByRange(P.body(self.doc)[1].getStart())
        w.gotoEndOfParagraph(True)
        self.assertEqual(w.CharColor, -1)

    def test_paragraph_after_inline_image(self):
        P.fill(self.doc, ["abcd"])
        g = self.doc.createInstance("com.sun.star.text.TextGraphicObject")
        path = os.path.join(tempfile.gettempdir(), "vt_ports.png")
        import base64
        with open(path, "wb") as fh:
            fh.write(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="))
        g.GraphicURL = uno.systemPathToFileUrl(path)
        g.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
        g.Width, g.Height = 1000, 1000
        self.doc.getText().insertTextContent(self.cursor_at(2), g, False)
        self.assertEqual(LP.add_paragraph_after_inline_images(self.doc), 1)
        self.assertEqual(len(P.para_texts(self.doc)), 2)
        self.assertEqual(LP.add_paragraph_after_inline_images(self.doc), 0)

    def test_pg_tags(self):
        P.fill(self.doc, ["text $pg5 more", "", "$pg6"])
        self.assertGreaterEqual(LP.start_pg_tags_on_own_paragraph(self.doc), 2)
        self.assertEqual(P.para_texts(self.doc), ["text", "$pg5", "more", "$pg6"])
        self.assertEqual(LP.color_dollar_pg_red(self.doc), 2)
        self.assertEqual(self.doc.getText().createTextCursorByRange(
            P.body(self.doc)[3].getStart()).CharColor, 0xFF0000)
        self.assertEqual(LP.start_pg_tags_on_own_paragraph(self.doc), 0)

    def test_italics_to_dashed_underline(self):
        P.fill(self.doc, ["plain italic, bold-it end"])
        c = self.cursor_at(6, 7)  # "italic,"
        c.setPropertyValue("CharPosture", uno.Enum("com.sun.star.awt.FontSlant", "ITALIC"))
        c = self.cursor_at(14, 7)  # "bold-it"
        c.setPropertyValue("CharPosture", uno.Enum("com.sun.star.awt.FontSlant", "ITALIC"))
        c.setPropertyValue("CharWeight", 150.0)
        self.assertEqual(LP.replace_italics_with_dashed_underline(self.doc), 2)
        word = self.cursor_at(6, 6)
        self.assertEqual(word.CharUnderline, 5)  # DASH
        self.assertEqual(word.CharPosture.value, "NONE")
        self.assertEqual(self.cursor_at(12, 1).CharUnderline, 0)  # the comma
        self.assertEqual(self.cursor_at(14, 7).CharWeight, 100.0)
        self.assertEqual(LP.replace_italics_with_dashed_underline(self.doc), 0)

    def test_text_frames_removed_with_markers(self):
        P.fill(self.doc, ["anchor paragraph"])
        frame = self.doc.createInstance("com.sun.star.text.TextFrame")
        frame.Width, frame.Height = 5000, 2000
        frame.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AT_PARAGRAPH")
        self.doc.getText().insertTextContent(self.cursor_at(0), frame, False)
        frame.getText().setString("inside the box")
        self.assertEqual(LP.remove_text_boxes_and_frames(self.doc), 1)
        self.assertEqual(self.doc.getTextFrames().getCount(), 0)
        self.assertEqual(P.para_texts(self.doc)[:4], [LP.FRAME_BELOW, "inside the box", LP.FRAME_ABOVE, "anchor paragraph"])
        self.assertEqual(self.cursor_at(0, 5).CharColor, 0xFF0000)

    def test_section_break_becomes_page_break(self):
        P.fill(self.doc, ["one", "two"])
        p = P.body(self.doc)[1]
        p.setPropertyValue("PageDescName", "Standard")
        self.assertEqual(LP.replace_section_breaks_with_page_breaks(self.doc), 1)
        p = P.body(self.doc)[1]
        self.assertFalse(p.PageDescName)
        self.assertEqual(p.BreakType.value, "PAGE_BEFORE")

    def test_cleanup_pipeline_new_steps_idempotent(self):
        P.fill(self.doc, ["a  b", "$pg3 text"])
        first = C.cleanup_text_artifacts(self.doc)
        for key in ("paragraph_after_image", "abbyy_styles", "italics", "white_text",
                    "pg_tag_paragraphs", "strong_to_bold"):
            self.assertIn(key, first)
        self.assertEqual(C.cleanup_text_artifacts(self.doc), {k: 0 for k in first})

    # --- reference pages -----------------------------------------------------
    def test_manual_tag_and_retag(self):
        P.fill(self.doc, ["7", "8"])
        para = P.body(self.doc)[0]
        self.assertEqual(LP.manual_tag_with_dollar_pg(para), "$pg7")
        self.assertEqual(LP.manual_tag_with_dollar_pg(P.body(self.doc)[0]), "$pg7")
        self.assertEqual(self.cursor_at(0, 3).CharColor, 0xFF0000)
        self.assertEqual(LP.remove_dollar_pg_for_retag(P.body(self.doc)[0]), "$pg")
        self.assertEqual(P.para_texts(self.doc)[0], "7")
        report = LP.validate_dollar_pg(self.doc)
        self.assertEqual(report["tag_paragraphs"], 0)

    def test_autotag(self):
        P.fill(self.doc, ["12", "ordinary text", "iv", "Chapter", "3-4", "A12", "pn7", "$pn9", "Mix", "  ", "$pg5"])
        r = LP.autotag_page_numbers(self.doc)
        self.assertEqual(P.para_texts(self.doc), [
            "$pg12", "ordinary text", "$pgiv", "Chapter", "$pg3-4", "$pgA12", "$pg7", "$pg9",
            "Mix", "  ", "$pg5"][:9] + ["", "$pg5"])  # blank-only paragraph loses its spaces
        self.assertEqual(r["tagged"], 4)
        self.assertEqual(r["normalized"], 2)
        self.assertEqual(r["tag_paragraphs"], 7)
        self.assertEqual(self.cursor_at(0, 3).CharColor, 0xFF0000)
        self.assertEqual(LP.autotag_page_numbers(self.doc)["tagged"], 0)  # idempotent
        self.assertIn("validation", LP.autotag_page_numbers(self.doc, validate=True))

    def test_attach_template_workflow(self):
        src = P.new_doc()
        try:
            P.add_style(src, "Box Black")
            path = os.path.join(tempfile.gettempdir(), "vt_attach_template.ott")
            src.storeToURL(uno.systemPathToFileUrl(path), (P._pv("FilterName", "writer8_template"),))
        finally:
            src.close(True)
        url = uno.systemPathToFileUrl(path)
        P.add_style(self.doc, "Foo Custom")
        P.fill(self.doc, ["Title", "body  text", "more"])
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Heading 1")
        P.body(self.doc)[1].setPropertyValue("ParaStyleName", "Foo Custom")
        P.add_table(self.doc, [["a", "b"]])
        steps = LP.attach_template_and_convert(
            self.doc, url, 18, top=1, bottom=1, left=1.5, right=1.25, page_width=8.5,
            page_height=11, landscape=True, mirror_margins=True, gutter=0.5, media="Large Print")
        styles = self.doc.getStyleFamilies().getByName("ParagraphStyles")
        self.assertTrue(styles.hasByName("Box Black"))
        self.assertFalse(styles.hasByName("Foo Custom"))
        self.assertEqual(P.para_texts(self.doc)[1], "body text")
        paragraph = P.body(self.doc)[1]
        cursor = self.doc.getText().createTextCursorByRange(paragraph.getStart())
        cursor.goRight(2, True)
        self.assertEqual((cursor.CharFontName, cursor.CharHeight), ("Atkinson Hyperlegible Next", 18.0))
        self.assertEqual(styles.getByName("Heading 1").CharHeight, 28)  # legacy tier kept
        page = self.doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        self.assertTrue(page.IsLandscape)
        self.assertAlmostEqual(page.Width, 27940, delta=2)
        self.assertAlmostEqual(page.Height, 21590, delta=2)
        self.assertAlmostEqual(page.LeftMargin, 3810, delta=2)
        self.assertAlmostEqual(page.RightMargin, 3175, delta=2)
        self.assertEqual(page.PageStyleLayout.value, "MIRRORED")
        self.assertEqual(LP.read_document_variable(self.doc, "Media"), "Large Print")
        self.assertEqual(LP.read_document_variable(self.doc, "GutterSize"), "0.5")
        self.assertEqual(LP.read_document_variable(self.doc, "LpTemplatePath"), url)
        self.assertEqual(self.doc.getTextTables().getByIndex(0).TableBorder2.TopLine.LineWidth,
                         C.table_border_width_hmm(18))
        self.assertIn("tab_stops", steps)

    def test_attach_template_missing_file(self):
        with self.assertRaises(FileNotFoundError):
            LP.attach_template_and_convert(self.doc, uno.systemPathToFileUrl("/nonexistent/x.ott"))
        self.assertFalse(LP.is_lp_template_attached(self.doc))

    def test_tables_neighbours(self):
        P.fill(self.doc, ["a", "", "", "b"])
        P.add_table(self.doc, [["x"]])
        removed = LP.remove_empty_paragraphs_before_tables(self.doc)
        self.assertEqual(removed, 0)  # the table sits after "b"
        doc2 = P.new_doc()
        try:
            P.fill(doc2, ["a", "", ""])
            t = P.add_table(doc2, [["x"]])
            self.assertEqual(t.getName(), doc2.getTextTables().getByIndex(0).getName())
        finally:
            doc2.close(True)

    def test_table_first_in_document_reported(self):
        P.add_table(self.doc, [["x"]])
        r = LP.fix_reference_pages_around_tables(self.doc)
        self.assertEqual(len(r["needs_paragraph_above"]), 1)

    def test_tab_stops(self):
        for name in ("Contents 1", "Print Pg Num"):
            P.add_style(self.doc, name)
        r = LP.set_toc_and_print_page_num_tab_stops(self.doc)
        page = self.doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        width = page.Width - page.LeftMargin - page.RightMargin
        self.assertEqual(r["tab_position_hmm"], width)
        styles = self.doc.getStyleFamilies().getByName("ParagraphStyles")
        toc = styles.getByName("Contents 1").ParaTabStops[0]
        pn = styles.getByName("Print Pg Num").ParaTabStops[0]
        self.assertAlmostEqual(toc.Position, width, delta=2)  # Writer rounds tab positions
        self.assertEqual((toc.Alignment.value, toc.FillChar.value), ("RIGHT", "."))
        self.assertEqual(pn.FillChar.value, " ")

    def test_hidden_pn(self):
        P.add_style(self.doc, "Print Pg Num")
        P.fill(self.doc, ["\u00a0\t\u00a05"])
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Print Pg Num")
        self.assertEqual(LP.add_hidden_pn_to_page_number_bar(self.doc), 1)
        self.assertEqual(P.para_texts(self.doc)[0], "\u00a0\tpn5")
        self.assertEqual(self.cursor_at(2, 2).CharColor, 0xD4A3F4)

    # --- page / display / misc ------------------------------------------------
    def test_page_colors(self):
        r = LP.set_page_to_black(self.doc)
        self.assertGreater(r["page_styles"], 0)
        page = self.doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        self.assertEqual(page.BackColor, 0)
        self.assertEqual(LP.toggle_page_color(self.doc), "white")
        self.assertEqual(page.BackColor, 0xFFFFFF)
        self.assertEqual(LP.toggle_page_color(self.doc), "black")

    def test_black_page_swaps_styles(self):
        for n in ("Para Black", "Para Black Inverted"):
            P.add_style(self.doc, n)
        P.fill(self.doc, ["x"])
        P.body(self.doc)[0].setPropertyValue("ParaStyleName", "Para Black")
        LP.set_page_to_black(self.doc)
        self.assertEqual(P.body(self.doc)[0].ParaStyleName, "Para Black Inverted")
        LP.set_page_to_white(self.doc)
        self.assertEqual(P.body(self.doc)[0].ParaStyleName, "Para Black")

    def test_display_and_paragraph_toggles(self):
        self.assertIsInstance(LP.set_display_for_large_print(self.doc), dict)
        P.fill(self.doc, ["p"])
        para = P.body(self.doc)[0]
        self.assertTrue(LP.toggle_page_break_before(para))
        self.assertFalse(LP.toggle_page_break_before(para))
        self.assertTrue(LP.toggle_keep_lines_together(para))  # now keeping lines together
        self.assertFalse(para.ParaSplit)
        P.add_style(self.doc, "Contents 2")
        para.setPropertyValue("ParaStyleName", "Contents 2")
        self.assertTrue(LP.range_has_toc_style([para]))

    def test_document_variables_and_compat(self):
        self.assertEqual(LP.read_document_variable(self.doc, "Nope", "dflt"), "dflt")
        LP.write_document_variable(self.doc, "Mode", "a")
        LP.write_document_variable(self.doc, "Mode", "b")
        self.assertEqual(LP.read_document_variable(self.doc, "Mode"), "b")
        self.assertEqual(LP.check_compatibility(self.doc), (True, ""))

    def test_template_attach(self):
        src = P.new_doc()
        try:
            P.add_style(src, "Box Black")
            path = os.path.join(tempfile.gettempdir(), "vt_lp_template.ott")
            src.storeToURL(uno.systemPathToFileUrl(path), (P._pv("FilterName", "writer8_template"),))
        finally:
            src.close(True)
        self.assertFalse(LP.is_lp_template_attached(self.doc))
        self.assertTrue(LP.attach_lp_template(self.doc, uno.systemPathToFileUrl(path)))
        self.assertEqual(LP.read_document_variable(self.doc, "LpTemplatePath"),
                         uno.systemPathToFileUrl(path))

    def test_document_events(self):
        recorder = LP.install_document_event_listener(self.doc)
        path = os.path.join(tempfile.gettempdir(), "vt_events.odt")
        self.doc.storeToURL(uno.systemPathToFileUrl(path), ())
        self.assertTrue(recorder.events)
        self.assertEqual(recorder.last_event, recorder.events[-1])

    # --- tables ---------------------------------------------------------------
    def test_header_case_and_integrity(self):
        t = P.add_table(self.doc, [["the lord of the rings", "name"], ["x", "y"]])
        self.assertEqual(LP.apply_character_case_to_row_headers(t, "P"), 2)  # both header cells change
        self.assertEqual(t.getCellByPosition(0, 0).getString(), "The Lord of the Rings")
        self.assertEqual(LP.apply_character_case_to_column_headers(t, "U"), 2)
        self.assertEqual(t.getCellByPosition(0, 1).getString(), "X")
        self.assertTrue(LP.validate_table_integrity_for_list_or_rotation(t)["ok"])
        cur = t.createCursorByCellName("A2")
        cur.goRight(1, True)
        cur.mergeRange()
        self.assertTrue(LP.validate_table_integrity_for_list_or_rotation(t)["has_merge"])
        self.assertFalse(LP.table_first_cell_is_empty(t))

    def test_keep_with_next_and_header_setup(self):
        t = P.add_table(self.doc, [["a", "b", "c"], ["d", "e", "f"]])
        self.assertGreaterEqual(LP.table_mark_keep_with_next(t, "S"), 4)
        self.assertTrue(t.getCellByPosition(0, 0).createEnumeration().nextElement().ParaKeepTogether)
        self.assertFalse(t.getCellByPosition(2, 0).createEnumeration().nextElement().ParaKeepTogether)
        LP.table_mark_keep_with_next(t, "E")
        self.assertEqual(len(LP.iter_cell_paragraphs(t.getCellByPosition(2, 0))), 2)
        r = LP.table_row_column_header_setup(t, color="red", bold=True)
        self.assertGreater(r["paragraphs_styled"], 0)
        c = t.getCellByPosition(0, 0).createTextCursor()
        c.gotoEnd(True)
        self.assertEqual((c.CharColor, c.CharWeight), (0xFF0000, 150.0))

    def test_transcriber_note_and_borders(self):
        P.fill(self.doc, ["before"])
        t = P.add_table(self.doc, [["a", "b"]])
        P.add_style(self.doc, "Box Blue")
        note = LP.insert_table_transcriber_note(self.doc, t, "list")
        texts = P.para_texts(self.doc)
        self.assertIn(note, texts)
        para = P.body(self.doc)[texts.index(note) + 1]  # +1 because the table is an element
        self.assertEqual(para.getString(), note)
        self.assertEqual(para.ParaStyleName, "Box Blue")
        self.assertTrue(LP.set_table_border_weight(t, 24))
        view = self.doc.getCurrentController().getViewCursor()
        view.gotoRange(t.getCellByPosition(0, 0).createTextCursor(), False)
        self.assertTrue(LP.set_selected_table_border_weight(self.doc, 18))
        view.gotoStart(False)
        view.gotoRange(self.doc.getText().createTextCursor(), False)

    def test_pictures_in_table_inline_and_incell_style(self):
        t = P.add_table(self.doc, [["cell text"]])
        g = self.doc.createInstance("com.sun.star.text.TextGraphicObject")
        path = os.path.join(tempfile.gettempdir(), "vt_ports.png")
        if not os.path.exists(path):
            import base64
            with open(path, "wb") as fh:
                fh.write(base64.b64decode(
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="))
        g.GraphicURL = uno.systemPathToFileUrl(path)
        g.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AT_PARAGRAPH")
        g.Width, g.Height = 1000, 1000
        cell = t.getCellByPosition(0, 0)
        cell.insertTextContent(cell.createTextCursor(), g, False)
        self.assertEqual(LP.make_pictures_in_table_inline(self.doc, t), 1)
        self.assertEqual(g.AnchorType.value, "AS_CHARACTER")
        for n in ("List 2", "List 4"):
            P.add_style(self.doc, n)
        self.assertGreaterEqual(LP.style_in_cell_paragraph_and_image(self.doc, t), 1)

    def test_r_only_table_to_list_with_image(self):
        import base64
        P.fill(self.doc, ["before"])
        t = P.add_table(self.doc, [["a", "b"], ["c", "d"]])
        for n in ("Box Blue", "List 2", "List 4"):
            P.add_style(self.doc, n)
        g = self.doc.createInstance("com.sun.star.text.TextGraphicObject")
        path = os.path.join(tempfile.gettempdir(), "vt_ports2.png")
        with open(path, "wb") as fh:
            fh.write(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="))
        g.GraphicURL = uno.systemPathToFileUrl(path)
        g.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
        g.Width, g.Height = 1200, 800
        cell = t.getCellByPosition(1, 0)
        cell.insertTextContent(cell.createTextCursor(), g, False)
        bold = t.getCellByPosition(0, 1).createTextCursor()
        bold.gotoEnd(True)
        bold.setPropertyValue("CharWeight", 150.0)
        n = LP.convert_r_only_table_to_list(self.doc, t)
        self.assertEqual(self.doc.getTextTables().getCount(), 0)
        texts = P.para_texts(self.doc)
        self.assertEqual(texts[0], "before")
        self.assertTrue(texts[1].startswith("Note: The original table has been changed into a list."))
        self.assertEqual(texts[2:6], ["a", "b", "c", "d"])
        self.assertEqual(self.doc.getGraphicObjects().getCount(), 1)
        self.assertGreaterEqual(n, 5)
        c = self.doc.getText().createTextCursorByRange(P.body(self.doc)[4].getStart())
        self.assertEqual(P.body(self.doc)[4].getString(), "c")
        self.assertEqual(self.doc.getText().createTextCursorByRange(P.body(self.doc)[4].getStart()).CharWeight, 150.0)
        del c

    def test_rc_table_to_list(self):
        P.fill(self.doc, ["before"])
        t = P.add_table(self.doc, [["Name", "Age"], ["Bob", "5"], ["Ann", "7"]])
        for n in ("Box Blue", "List", "List 2"):
            P.add_style(self.doc, n)
        LP.convert_rc_table_to_list(self.doc, t)
        texts = P.para_texts(self.doc)
        self.assertEqual(texts[2:6], ["Name Bob:", "Age 5", "Name Ann:", "Age 7"])
        self.assertEqual(self.doc.getTextTables().getCount(), 0)
        self.assertEqual(P.body(self.doc)[2].ParaStyleName, "List")
        self.assertEqual(P.body(self.doc)[3].ParaStyleName, "List 2")

    def test_box_bullets_removed(self):
        P.fill(self.doc, ["\uf0b7 item one", "tab\there"])
        c = self.cursor_at(0, 12)
        c.setPropertyValue("CharUnderline", 1)
        c.setPropertyValue("CharColor", 0x00FF00)
        r = LP.remove_box_bullets_bullets_and_numbers(self.doc)
        self.assertEqual(P.para_texts(self.doc), ["item one", "tabhere"])
        self.assertEqual(self.cursor_at(0, 4).CharUnderline, 0)
        self.assertGreaterEqual(r["bullets"], 1)


if __name__ == "__main__":
    unittest.main()
