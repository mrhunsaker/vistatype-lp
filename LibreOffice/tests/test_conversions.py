"""Unit tests for conversion helpers that do not require a live UNO runtime."""
import unittest

from vistatype_lp.conversions import (
    fill_empty_table_cells,
    legacy_table_cell_is_empty,
    legacy_table_header_cell_is_empty,
    clean_table_cell_text,
    clean_writer_table_text,
    build_table_transcriber_note,
    prepare_final_column_group_paragraphs,
    replace_compact_fractions,
    convert_small_caps_to_uppercase,
    collapse_repeated_underscores,
    insert_fill_in_line,
    insert_counted_fill_in_line,
    convert_table_to_accessible_list,
    set_table_header_row,
    find_toc_page_number,
    normalize_print_page_number_text,
    normalize_reference_page_candidate,
    is_reference_page_candidate,
    tag_reference_page_text,
    count_reference_page_tags,
    format_tagged_reference_page_text,
    inspect_reference_page_tags,
    find_reference_page_candidates,
    normalize_publisher_page_markers,
    remove_empty_reference_page_tags,
    abbyy_style_replacement,
    replace_underlined_tabs_with_underscores,
    set_paragraph_keep_with_next,
    toggle_paragraph_keep_with_next,
    toggle_paragraph_space_after,
    is_blank_paragraph_mark_text,
    collapse_multiple_blank_paragraphs,
    normalize_legacy_hyphen_text,
    normalize_legacy_dash_text,
    convert_writer_lists_to_text,
    legacy_list_first_line_indent_hmm,
    set_legacy_list_paragraph_indents,
    legacy_character_spacing_hmm,
    set_legacy_style_character_spacing,
    legacy_heading_character_spacing_hmm,
    set_legacy_unified_style_font_sizes,
    set_legacy_heading_styles,
    normalize_legacy_hyphens,
    normalize_legacy_dashes,
    delete_square_bullet_characters,
    strip_mailto_prefix,
    normalize_legacy_list_item_text,
    normalize_materialized_list_items,
    materialize_list_label,
    materialize_list_items,
    table_border_width_hmm,
    page_style_content_area_hmm,
    prepare_header_prefixed_table_list,
    convert_hyperlinks_to_text,
    legacy_box_paragraph_border_spec,
    legacy_print_page_border_spec,
    remove_tab_space_combinations,
    table_cells_to_column_text,
    reflow_table_cells,
    reflow_writer_table,
)


class FakeCursor:
    def __init__(self):
        self.collapsed = False

    def collapseToEnd(self):
        self.collapsed = True


class FakeText:
    def __init__(self):
        self.inserted = []

    def insertString(self, cursor, value, absorb):
        self.inserted.append((value, absorb, cursor.collapsed))


class FakeDocument:
    def __init__(self):
        self.text = FakeText()

    def getText(self):
        return self.text


class FakeCell:
    def __init__(self, value=""):
        self.value = value

    def getString(self):
        return self.value

    def setString(self, value):
        self.value = value


class FakeCount:
    def __init__(self, count):
        self.count = count

    def getCount(self):
        return self.count


class FakeTable:
    def __init__(self, values):
        self.values = values
        self.Rows = FakeCount(len(values))
        self.Columns = FakeCount(len(values[0]) if values else 0)

    def getCellByPosition(self, col, row):
        return self.values[row][col]


class AbbyyStyleMappingTests(unittest.TestCase):
    def test_heading_levels_are_mapped_and_clamped(self):
        for level in range(1, 6):
            self.assertEqual(abbyy_style_replacement(f"Heading #{level}"), f"Heading {level}")
        for level in range(6, 10):
            self.assertEqual(abbyy_style_replacement(f"Heading #{level}"), "Heading 5")

    def test_body_and_other_styles_map_to_normal(self):
        for name in [f"Body text ({level})" for level in range(1, 10)] + ["Other"]:
            self.assertEqual(abbyy_style_replacement(name), "Normal")

    def test_unrecognized_styles_are_untouched(self):
        for name in ["Heading 1", "Body Text", "Heading #10", "Normal"]:
            self.assertIsNone(abbyy_style_replacement(name))


class ConversionHelperTests(unittest.TestCase):
    def test_fill_in_inserts_without_absorbing_selection(self):
        doc = FakeDocument()
        cursor = FakeCursor()
        result = insert_fill_in_line(doc, cursor, 5, 2)
        self.assertEqual(result, {"lines_inserted": 2, "characters_inserted": 11})
        self.assertEqual(doc.text.inserted, [("_____\n_____", False, True)])

    def test_counted_fill_in_exact_length(self):
        doc = FakeDocument()
        insert_counted_fill_in_line(doc, FakeCursor(), 17)
        self.assertEqual(doc.text.inserted[0][0], "_" * 17)

    def test_toc_page_number_detection(self):
        self.assertEqual(find_toc_page_number("Chapter One 12"), (12, 14))
        self.assertEqual(find_toc_page_number("Chapter One 12\n"), (12, 14))
        self.assertEqual(find_toc_page_number("Appendix IV\r"), (9, 11))
        self.assertEqual(find_toc_page_number("Heading without number\n"), None)
        self.assertEqual(find_toc_page_number("$pg 12\n"), (4, 6))

    def test_reference_page_number_text_normalization(self):
        self.assertEqual(normalize_print_page_number_text("pn 14"), "\u00a0\tpn 14")
        self.assertEqual(normalize_print_page_number_text("Reference 14"), "\u00a0Reference 14")
        self.assertEqual(normalize_print_page_number_text("page pn 2 pn 3"), "\u00a0page \tpn 2 pn 3")

    def test_fill_in_rejects_out_of_range(self):
        with self.assertRaises(ValueError):
            insert_fill_in_line(FakeDocument(), FakeCursor(), 0)

    def test_fill_empty_cells_preserves_existing_content(self):
        cells = [[FakeCell("Heading"), FakeCell("")],
                 [FakeCell("  "), FakeCell("Value")]]
        changed = fill_empty_table_cells(FakeTable(cells), "—")
        self.assertEqual(changed, 2)
        self.assertEqual(cells[0][0].value, "Heading")
        self.assertEqual(cells[0][1].value, "—")
        self.assertEqual(cells[1][0].value, "—")
        self.assertEqual(cells[1][1].value, "Value")

    def test_fill_empty_cells_rejects_unsupported_replacement(self):
        with self.assertRaises(ValueError):
            fill_empty_table_cells(FakeTable([[FakeCell()]]), "blank")




class ReferencePageTaggingTests(unittest.TestCase):
    def test_candidate_shapes(self):
        for value in ("12", "12-14", "A12", "A12-B14", "iv", "XII"):
            self.assertTrue(is_reference_page_candidate(value), value)
        for value in ("", "Chapter 2", "12 Main Street", "a rather long paragraph"):
            self.assertFalse(is_reference_page_candidate(value), value)

    def test_manual_tag_is_idempotent_and_preserves_whitespace(self):
        self.assertEqual(tag_reference_page_text("  A12  "), "  $pgA12  ")
        self.assertEqual(tag_reference_page_text("$pgA12"), "$pgA12")
        with self.assertRaises(ValueError):
            tag_reference_page_text("References")

    def test_normalize_and_count_tags(self):
        self.assertEqual(normalize_reference_page_candidate("  $pg iv\n"), "iv")
        self.assertEqual(count_reference_page_tags(["$pg12", "ordinary", "x $pg y"]), 2)

class ReferencePageFormattingTests(unittest.TestCase):
    def test_legacy_reference_page_layout_duplicates_payload(self):
        self.assertEqual(
            format_tagged_reference_page_text("$pg12-14"),
            "\u00a012-14\tpn12-14\u00a0",
        )

    def test_layout_preserves_payload_spacing_and_unicode(self):
        self.assertEqual(
            format_tagged_reference_page_text("$pg  A12 "),
            "\u00a0  A12 \tpn  A12 \u00a0",
        )

    def test_empty_or_untagged_paragraph_is_not_formatted(self):
        self.assertIsNone(format_tagged_reference_page_text("$pg   "))
        self.assertIsNone(format_tagged_reference_page_text("A12"))

    def test_validation_report_separates_leading_empty_and_misplaced_tags(self):
        report = inspect_reference_page_tags(
            ["$pg12", "plain", "$pg  ", "note $pg12"]
        )
        self.assertEqual(report["tag_count"], 3)
        self.assertEqual(report["formatted_candidates"], [{"index": 0, "text": "$pg12"}])
        self.assertEqual(report["empty_tags"], [2])
        self.assertEqual(report["nonleading_tags"], [{"index": 3, "text": "note $pg12"}])

class ReferencePageCandidateReviewTests(unittest.TestCase):
    def test_publisher_markers_are_normalized(self):
        self.assertEqual(
            normalize_publisher_page_markers("$pn 12 $ppn 13 ppn14"),
            "$pg 12 $pg 13 $pg14",
        )

    def test_candidate_review_is_non_destructive_and_reports_indexes(self):
        source = ["Intro", "12", "iv", "Chapter 2", "$pn 14", "A12-B14"]
        report = find_reference_page_candidates(source)
        self.assertEqual([item["index"] for item in report], [1, 2, 4, 5])
        self.assertFalse(report[0]["already_tagged"])
        self.assertTrue(report[2]["already_tagged"])
        self.assertEqual(source[4], "$pn 14")


    def test_empty_reference_page_tags_are_removed_without_touching_other_markers(self):
        source = ["$pg", "$pg   ", "$pg12", "Text $pg", "ordinary"]
        cleaned, count = remove_empty_reference_page_tags(source)
        self.assertEqual(cleaned, ["", "   ", "$pg12", "Text $pg", "ordinary"])
        self.assertEqual(count, 2)
        self.assertEqual(source, ["$pg", "$pg   ", "$pg12", "Text $pg", "ordinary"])

    def test_long_or_prose_paragraphs_are_not_candidates(self):
        source = ["This paragraph mentions page 12", "12345678901", "A very long heading"]
        self.assertEqual(find_reference_page_candidates(source), [])


def iter_enum(items):
    class Enumeration:
        def __init__(self, values):
            self.values = list(values)
            self.index = 0
        def hasMoreElements(self):
            return self.index < len(self.values)
        def nextElement(self):
            value = self.values[self.index]
            self.index += 1
            return value
    return Enumeration(items)


class UnderlinedTabReplacementTests(unittest.TestCase):
    def test_underlined_tab_replacement_is_only_applied_to_underlined_runs(self):
        class Run:
            def __init__(self, value, underline):
                self.value = value
                self.underline = underline
            def getString(self):
                return self.value
            def getPropertyValue(self, name):
                return self.underline
            def setString(self, value):
                self.value = value

        class Paragraph:
            def __init__(self, runs):
                self.runs = runs
            def createEnumeration(self):
                return iter_enum(self.runs)

        class Text:
            def __init__(self, paragraphs):
                self.paragraphs = paragraphs
            def createEnumeration(self):
                return iter_enum(self.paragraphs)

        class Doc:
            def __init__(self, paragraphs):
                self.text = Text(paragraphs)
            def getText(self):
                return self.text

        underlined = Run("Name\t", 1)
        ordinary = Run("Column\t", 0)
        doc = Doc([Paragraph([underlined, ordinary])])
        self.assertEqual(replace_underlined_tabs_with_underscores(doc), 1)
        self.assertEqual(underlined.value, "Name_")
        self.assertEqual(ordinary.value, "Column\t")


class ParagraphPaginationHelpersTests(unittest.TestCase):
    class Paragraph:
        def __init__(self, after=200, keep=False):
            self.props = {"ParaBottomMargin": after, "ParaKeepWithNext": keep}
        def getPropertyValue(self, name):
            return self.props[name]
        def setPropertyValue(self, name, value):
            self.props[name] = value

    def test_keep_with_next_can_be_set_and_toggled(self):
        para = self.Paragraph(keep=False)
        self.assertTrue(set_paragraph_keep_with_next(para, True))
        self.assertFalse(toggle_paragraph_keep_with_next(para))
        self.assertFalse(para.props["ParaKeepWithNext"])

    def test_space_after_toggle_matches_legacy_glue_behavior(self):
        para = self.Paragraph(after=240, keep=False)
        self.assertTrue(toggle_paragraph_space_after(para, 120))
        self.assertEqual(para.props["ParaBottomMargin"], 0)
        self.assertTrue(para.props["ParaKeepWithNext"])
        self.assertFalse(toggle_paragraph_space_after(para, 120))
        self.assertEqual(para.props["ParaBottomMargin"], 120)
        self.assertFalse(para.props["ParaKeepWithNext"])


class BlankParagraphCollapseTests(unittest.TestCase):
    def test_collapse_runs_of_blank_paragraphs_to_one(self):
        source = ["First", "", " ", "\r", "Second", "", "Third"]
        cleaned, removed = collapse_multiple_blank_paragraphs(source)
        self.assertEqual(cleaned, ["First", "", "Second", "", "Third"])
        self.assertEqual(removed, 2)
        self.assertEqual(source, ["First", "", " ", "\r", "Second", "", "Third"])

    def test_tabs_and_nbsp_are_not_blank_like_legacy_vba(self):
        self.assertFalse(is_blank_paragraph_mark_text("\t"))
        self.assertFalse(is_blank_paragraph_mark_text("\u00a0"))
        self.assertTrue(is_blank_paragraph_mark_text("  \r"))


class LegacyDashAndHyphenTextTests(unittest.TestCase):
    def test_hyphen_cleanup_removes_soft_hyphens_and_spacing(self):
        self.assertEqual(normalize_legacy_hyphen_text("co\u00adoperate"), "cooperate")
        self.assertEqual(normalize_legacy_hyphen_text("word  -  word"), "word-word")
        self.assertEqual(normalize_legacy_hyphen_text("a---b"), "a-b")

    def test_dash_cleanup_matches_legacy_no_space_rule(self):
        self.assertEqual(normalize_legacy_dash_text("a – – b", "–"), "a–b")
        self.assertEqual(normalize_legacy_dash_text("a——b", "—"), "a—b")

    def test_dash_cleanup_rejects_other_characters(self):
        with self.assertRaises(ValueError):
            normalize_legacy_dash_text("a - b", "-")


class LegacySquareBulletCompatibilityTests(unittest.TestCase):
    def test_deletes_word_symbol_font_square_bullet_codepoint(self):
        class Descriptor:
            def setSearchString(self, value):
                self.search = value
            def setReplaceString(self, value):
                self.replacement = value
        class FakeDoc:
            def __init__(self):
                self.value = "\uf0b7 keep ▪"
            def createReplaceDescriptor(self):
                return Descriptor()
            def replaceAll(self, descriptor):
                count = self.value.count(descriptor.search)
                self.value = self.value.replace(descriptor.search, descriptor.replacement)
                return count
        doc = FakeDoc()
        removed = delete_square_bullet_characters(doc)
        self.assertGreaterEqual(removed, 1)
        self.assertNotIn("\uf0b7", doc.value)
        self.assertIn("keep", doc.value)


class MailtoPrefixTests(unittest.TestCase):
    def test_removes_only_leading_mailto_scheme(self):
        self.assertEqual(strip_mailto_prefix("mailto:editor@example.org"), "editor@example.org")
        self.assertEqual(strip_mailto_prefix("MAILTO:editor@example.org"), "editor@example.org")
        self.assertEqual(strip_mailto_prefix("https://example.org/mailto:test"), "https://example.org/mailto:test")
        self.assertEqual(strip_mailto_prefix("editor@example.org"), "editor@example.org")


class TestLegacyBodyStyleAliases(unittest.TestCase):
    def test_normalization_aliases_cover_legacy_body_styles(self):
        import inspect
        from vistatype_lp.conversions import normalize_paragraph_styles

        source = inspect.getsource(normalize_paragraph_styles)
        expected = (
            "Body Text", "Body Text 2", "Body Text 3",
            "Body Text First Indent", "Body Text First Indent 2",
            "Body Text Indent", "Body Text Indent 2", "Body Text Indent 3",
            "Normal (Web)", "Plain Text", "HTML Address",
            "Normal Indent", "Normal Indent 2",
        )
        for style_name in expected:
            self.assertIn(style_name, source)



class LegacyListTextNormalizationTests(unittest.TestCase):
    def test_translates_legacy_symbol_and_wingdings_bullets(self):
        self.assertEqual(normalize_legacy_list_item_text("\uf0b7\tFirst"), "• First")
        self.assertEqual(normalize_legacy_list_item_text("\uf0fc\tSecond"), "• Second")

    def test_normalizes_materialized_number_and_letter_labels(self):
        self.assertEqual(normalize_legacy_list_item_text("12.\tItem  two"), "12. Item two")
        self.assertEqual(normalize_legacy_list_item_text("a)\tItem"), "a) Item")

    def test_sequence_reports_changed_items(self):
        result, changed = normalize_materialized_list_items(["•\tOne", "Plain item"])
        self.assertEqual(result, ["• One", "Plain item"])
        self.assertEqual(changed, 1)



class TableTranscriberNoteTests(unittest.TestCase):
    def test_list_conversion_note_without_empty_cell_disclosure(self):
        self.assertEqual(
            build_table_transcriber_note("list"),
            "Note: The original table has been changed into a list.",
        )

    def test_transpose_note_with_em_dash_disclosure(self):
        self.assertEqual(
            build_table_transcriber_note("transpose", "—"),
            'Note: The original table has been rotated (transposed). Empty table cells are shown as "—".',
        )

    def test_list_note_with_na_disclosure(self):
        self.assertEqual(
            build_table_transcriber_note("list", "N/A"),
            'Note: The original table has been changed into a list. Empty table cells are shown as "N/A".',
        )

    def test_rejects_unknown_conversion_and_replacement(self):
        with self.assertRaises(ValueError):
            build_table_transcriber_note("rotate")
        with self.assertRaises(ValueError):
            build_table_transcriber_note("list", "empty")


class HeaderPrefixedTableListTests(unittest.TestCase):
    def test_prefixes_each_data_cell_with_its_column_header(self):
        self.assertEqual(
            prepare_header_prefixed_table_list(
                [["Name", "Age"], ["Ada", "36"], ["Lin", "42"]]),
            [["Name Ada:", "Age 36"], ["Name Lin:", "Age 42"]])

    def test_empty_headers_do_not_add_leading_separator(self):
        self.assertEqual(
            prepare_header_prefixed_table_list([["", "Value"], ["A", "B"]]),
            [["A:", "Value B"]])

    def test_rejects_missing_data_or_irregular_rows(self):
        with self.assertRaises(ValueError):
            prepare_header_prefixed_table_list([["Header"]])
        with self.assertRaises(ValueError):
            prepare_header_prefixed_table_list([["A", "B"], ["C"]])


class TableColumnTextTests(unittest.TestCase):
    def test_flattens_cells_in_row_major_order(self):
        self.assertEqual(table_cells_to_column_text(["A", "B", "C"]),
                         "A\nB\nC")

    def test_preserves_empty_cells_as_blank_paragraphs(self):
        self.assertEqual(table_cells_to_column_text(["A", "", None, "D"]),
                         "A\n\n\nD")

    def test_removes_cell_terminal_paragraph_breaks(self):
        self.assertEqual(table_cells_to_column_text(["A\r\n", "B"]),
                         "A\nB")


class WriterTableReflowAdapterTests(unittest.TestCase):
    def test_populates_destination_before_disposing_source(self):
        events = []
        class Cell:
            def __init__(self, value=""):
                self.value = value
            def getString(self):
                return self.value
            def setString(self, value):
                self.value = value
                events.append(("set", value))
        class Source:
            Rows = type("Rows", (), {"getCount": lambda self: 2})()
            Columns = type("Columns", (), {"getCount": lambda self: 2})()
            def getCellNames(self):
                return ["A1", "A2", "B1", "B2"]
            def getCellByPosition(self, col, row):
                return Cell([["A", "B"], ["C", "D"]][row][col])
            def getAnchor(self):
                return Anchor()
            def dispose(self):
                events.append(("source-dispose", None))
        class Anchor:
            def getStart(self):
                return self
        class Cursor:
            def collapseToStart(self):
                pass
        class Text:
            def createTextCursorByRange(self, anchor):
                return Cursor()
            def insertTextContent(self, cursor, destination, absorb):
                events.append(("insert", None))
        class Destination:
            def initialize(self, cols, rows):
                self.cells = {(c, r): Cell() for c in range(cols) for r in range(rows)}
            def getCellByPosition(self, col, row):
                return self.cells[(col, row)]
            def dispose(self):
                events.append(("destination-dispose", None))
        class Doc:
            def getText(self):
                return Text()
            def createInstance(self, service):
                return Destination()
        result = reflow_writer_table(Doc(), Source(), 3)
        self.assertEqual(result.cells[(0, 0)].value, "A")
        self.assertEqual(result.cells[(1, 0)].value, "B")
        self.assertEqual(result.cells[(2, 0)].value, "C")
        self.assertEqual(result.cells[(0, 1)].value, "D")
        self.assertEqual(events[-1], ("source-dispose", None))

    def test_rejects_merged_or_irregular_table_before_mutation(self):
        class Source:
            Rows = type("Rows", (), {"getCount": lambda self: 2})()
            Columns = type("Columns", (), {"getCount": lambda self: 2})()
            def getCellNames(self):
                return ["A1", "A2", "B1"]
        with self.assertRaises(ValueError):
            reflow_writer_table(object(), Source(), 2)


class TableReflowTests(unittest.TestCase):
    def test_reflows_row_major_into_requested_columns(self):
        self.assertEqual(reflow_table_cells(["A", "B", "C", "D", "E"], 3),
                         [["A", "B", "C"], ["D", "E", ""]])

    def test_exact_division_needs_no_padding(self):
        self.assertEqual(reflow_table_cells([1, 2, 3, 4], 2), [[1, 2], [3, 4]])

    def test_empty_input_returns_no_rows(self):
        self.assertEqual(reflow_table_cells([], 3), [])

    def test_rejects_invalid_column_count(self):
        for columns in (0, -1, 1.5, True):
            with self.subTest(columns=columns):
                with self.assertRaises(ValueError):
                    reflow_table_cells([1, 2], columns)


class LegacyParagraphBorderSpecTests(unittest.TestCase):
    def test_box_border_spec_matches_legacy_distances(self):
        spec = legacy_box_paragraph_border_spec(18)
        self.assertEqual(spec["sides"], ("Top", "Bottom", "Left", "Right"))
        self.assertEqual(spec["line_style"], "single")
        self.assertEqual(spec["line_width_hmm"], table_border_width_hmm(18))
        self.assertEqual(spec["distance_top_hmm"], 71)
        self.assertEqual(spec["distance_bottom_hmm"], 141)
        self.assertEqual(spec["distance_left_hmm"], 141)
        self.assertEqual(spec["distance_right_hmm"], 141)

    def test_print_page_border_is_top_and_bottom_only(self):
        spec = legacy_print_page_border_spec(22)
        self.assertEqual(spec["enabled_sides"], ("Top", "Bottom"))
        self.assertEqual(spec["disabled_sides"], ("Left", "Right"))
        self.assertEqual(spec["line_width_hmm"], table_border_width_hmm(22))


class LegacyUnifiedStyleSizeTests(unittest.TestCase):
    def test_maps_normal_and_sets_available_styles(self):
        class Info:
            def hasPropertyByName(self, name):
                return name == "CharHeight"
        class Style:
            def __init__(self):
                self.values = {}
            def getPropertySetInfo(self):
                return Info()
            def setPropertyValue(self, name, value):
                self.values[name] = value
        class Styles:
            def __init__(self):
                self.values = {"Default Paragraph Style": Style(), "TOC 1": Style(), "List Paragraph": Style()}
            def hasByName(self, name):
                return name in self.values
            def getByName(self, name):
                return self.values[name]
        class Families:
            def __init__(self):
                self.styles = Styles()
            def getByName(self, name):
                return self.styles
        class Doc:
            def __init__(self):
                self.families = Families()
            def getStyleFamilies(self):
                return self.families
        doc = Doc()
        result = set_legacy_unified_style_font_sizes(doc, 18)
        self.assertEqual(result, {"styles_updated": 3, "base_font_size": 18})
        for style in doc.families.styles.values.values():
            self.assertEqual(style.values["CharHeight"], 18.0)

    def test_rejects_out_of_range_size(self):
        with self.assertRaises(ValueError):
            set_legacy_unified_style_font_sizes(object(), 80)


class LegacyHeadingStyleTests(unittest.TestCase):
    def test_heading_spacing_tiers(self):
        self.assertEqual(legacy_heading_character_spacing_hmm(14), 64)
        self.assertEqual(legacy_heading_character_spacing_hmm(38), 106)
        self.assertEqual(legacy_heading_character_spacing_hmm(42), 113)

    def test_heading_style_properties(self):
        class Info:
            def hasPropertyByName(self, name):
                return name in {"CharHeight", "CharWeight", "CharEscapement", "CharKerning"}
        class Style:
            def __init__(self):
                self.values = {}
            def getPropertySetInfo(self):
                return Info()
            def setPropertyValue(self, name, value):
                self.values[name] = value
        class Styles:
            def __init__(self):
                self.values = {f"Heading {n}": Style() for n in range(1, 6)}
            def hasByName(self, name):
                return name in self.values
            def getByName(self, name):
                return self.values[name]
        class Families:
            def __init__(self):
                self.styles = Styles()
            def getByName(self, name):
                return self.styles
        class Doc:
            def __init__(self):
                self.families = Families()
            def getStyleFamilies(self):
                return self.families
        doc = Doc()
        result = set_legacy_heading_styles(doc, 14)
        self.assertEqual(result, {"heading_styles_updated": 5, "heading_character_spacing_hmm": 64})
        first = doc.families.styles.values["Heading 1"].values
        self.assertEqual(first, {"CharHeight": 24.0, "CharWeight": 150.0, "CharEscapement": 0, "CharKerning": 64})


class LegacyCharacterSpacingTests(unittest.TestCase):
    def test_exact_spacing_tiers_in_writer_units(self):
        expected = {
            14: 28, 16: 37, 18: 46, 20: 55, 22: 64,
            24: 72, 26: 81, 28: 90, 30: 99, 32: 108,
            34: 116, 36: 125, 38: 129, 40: 143, 42: 152,
        }
        for size, spacing in expected.items():
            with self.subTest(size=size):
                self.assertEqual(legacy_character_spacing_hmm(size), spacing)

    def test_rejects_unsupported_size(self):
        with self.assertRaises(ValueError):
            legacy_character_spacing_hmm(19)

    def test_writer_style_adapter_updates_available_targets(self):
        class Info:
            def hasPropertyByName(self, name):
                return name == "CharKerning"
        class Style:
            def __init__(self):
                self.values = {}
            def getPropertySetInfo(self):
                return Info()
            def setPropertyValue(self, name, value):
                self.values[name] = value
        class Styles:
            def __init__(self):
                self.values = {"Default Paragraph Style": Style(), "List Paragraph": Style()}
            def hasByName(self, name):
                return name in self.values
            def getByName(self, name):
                return self.values[name]
        class Families:
            def __init__(self):
                self.styles = Styles()
            def getByName(self, name):
                return self.styles
        class Doc:
            def __init__(self):
                self.families = Families()
            def getStyleFamilies(self):
                return self.families
        doc = Doc()
        result = set_legacy_style_character_spacing(doc, 14)
        self.assertEqual(result, {"styles_updated": 2, "character_spacing_hmm": 28})
        for style in doc.families.styles.values.values():
            self.assertEqual(style.values["CharKerning"], 28)


class LegacyListIndentTests(unittest.TestCase):
    def test_exact_legacy_indent_tiers(self):
        expected = {
            14: -660, 16: -762, 18: -864, 20: -965,
            22: -1041, 24: -1118, 26: -1194, 28: -1270,
            30: -1346, 32: -1448, 34: -1549, 36: -1626,
            38: -1727, 40: -1829, 42: -1956,
        }
        for size, indent in expected.items():
            with self.subTest(size=size):
                self.assertEqual(legacy_list_first_line_indent_hmm(size), indent)
                self.assertEqual(legacy_list_first_line_indent_hmm(str(size)), indent)

    def test_rejects_unsupported_size(self):
        for size in (13, 15, 44, "large", None):
            with self.subTest(size=size):
                with self.assertRaises(ValueError):
                    legacy_list_first_line_indent_hmm(size)

    def test_writer_adapter_updates_only_list_paragraphs(self):
        class Info:
            def hasPropertyByName(self, name):
                return name == "ParaFirstLineIndent"
        class Paragraph:
            def __init__(self, style):
                self.style = style
                self.values = {}
            def supportsService(self, name):
                return True
            def getPropertyValue(self, name):
                return self.style
            def getPropertySetInfo(self):
                return Info()
            def setPropertyValue(self, name, value):
                self.values[name] = value
        class Enumeration:
            def __init__(self, items):
                self.items, self.index = items, 0
            def hasMoreElements(self):
                return self.index < len(self.items)
            def nextElement(self):
                item = self.items[self.index]
                self.index += 1
                return item
        class Text:
            def __init__(self, items):
                self.items = items
            def createEnumeration(self):
                return Enumeration(self.items)
        class Doc:
            def __init__(self, items):
                self.text = Text(items)
            def getText(self):
                return self.text
        listed, ordinary = Paragraph("List Paragraph"), Paragraph("Body Text")
        result = set_legacy_list_paragraph_indents(Doc([listed, ordinary]), 14)
        self.assertEqual(result, {"list_paragraphs_updated": 1, "first_line_indent_hmm": -660})
        self.assertEqual(listed.values["ParaFirstLineIndent"], -660)
        self.assertEqual(ordinary.values, {})


class WriterListMaterializationTests(unittest.TestCase):
    def test_materializes_rendered_label_without_reconstructing_numbering(self):
        self.assertEqual(materialize_list_label("3.2.", "Nested item"), "3.2. Nested item")
        self.assertEqual(materialize_list_label("•", "Bullet"), "• Bullet")

    def test_empty_label_preserves_item_text(self):
        self.assertEqual(materialize_list_label("", "Text"), "Text")

    def test_materializes_pairs_in_order(self):
        self.assertEqual(
            materialize_list_items([("1.", "First"), ("a)", "Second")]),
            ["1. First", "a) Second"],
        )

    def test_rejects_malformed_item_pair(self):
        with self.assertRaises(ValueError):
            materialize_list_items([("only-label",)])



class WriterListAdapterRollbackTests(unittest.TestCase):
    class PropertyInfo:
        def hasPropertyByName(self, name):
            return name == "NumberingStyleName"

    class Paragraph:
        def __init__(self, value, label, style="Numbering 123"):
            self.value = value
            self.label = label
            self.style = style
            self.fail_clear = False
            self.props = {"NumberingStyleName": style}
        def supportsService(self, name):
            return name == "com.sun.star.text.Paragraph"
        @property
        def NumberingIsNumber(self):
            return bool(self.style)
        def getPropertyValue(self, name):
            if name == "ListLabelString":
                return self.label
            if name == "NumberingStyleName":
                return self.style
            raise KeyError(name)
        def setPropertyValue(self, name, value):
            if name == "NumberingStyleName" and value == "" and self.fail_clear:
                raise RuntimeError("simulated UNO failure")
            self.style = value
        def getPropertySetInfo(self):
            return WriterListAdapterRollbackTests.PropertyInfo()
        def getString(self):
            return self.value
        def setString(self, value):
            self.value = value

    class Doc:
        def __init__(self, paragraphs):
            self.paragraphs = paragraphs
        def getText(self):
            return self
        def createEnumeration(self):
            return iter_enum(self.paragraphs)

    def test_failure_rolls_back_text_and_numbering_for_all_items(self):
        first = self.Paragraph("First", "1.")
        second = self.Paragraph("Second", "2.")
        second.fail_clear = True
        doc = self.Doc([first, second])
        with self.assertRaisesRegex(RuntimeError, "rolled back"):
            convert_writer_lists_to_text(doc)
        self.assertEqual((first.value, first.style), ("First", "Numbering 123"))
        self.assertEqual((second.value, second.style), ("Second", "Numbering 123"))

    def test_success_materializes_labels_and_clears_numbering(self):
        first = self.Paragraph("First", "1.")
        second = self.Paragraph("Second", "2.")
        result = convert_writer_lists_to_text(self.Doc([first, second]))
        self.assertEqual(result, {"list_items_converted": 2})
        self.assertEqual(first.value, "1. First")
        self.assertEqual(second.value, "2. Second")
        self.assertEqual(first.style, "")
        self.assertEqual(second.style, "")


class LegacyDashWriterAdapterTests(unittest.TestCase):
    class Descriptor:
        def setSearchString(self, value):
            self.search = value
        def setReplaceString(self, value):
            self.replacement = value
        def __setattr__(self, name, value):
            object.__setattr__(self, name, value)

    class Doc:
        def __init__(self):
            self.descriptors = []
        def createReplaceDescriptor(self):
            return LegacyDashWriterAdapterTests.Descriptor()
        def replaceAll(self, descriptor):
            self.descriptors.append(descriptor)
            return 1

    def test_hyphen_adapter_uses_legacy_no_space_rules(self):
        doc = self.Doc()
        self.assertEqual(normalize_legacy_hyphens(doc), 3)
        self.assertEqual(
            [(d.search, d.replacement) for d in doc.descriptors],
            [("\u00ad", ""), (r" *-{2,} *", "-"), (r" *- *", "-")],
        )

    def test_dash_adapter_accepts_only_en_and_em_dash(self):
        doc = self.Doc()
        self.assertEqual(normalize_legacy_dashes(doc, "–"), 2)
        self.assertEqual(
            [(d.search, d.replacement) for d in doc.descriptors],
            [(r" *–{2,} *", "–"), (r" *– *", "–")],
        )
        with self.assertRaises(ValueError):
            normalize_legacy_dashes(doc, "-")



class HyperlinkConversionSemanticsTests(unittest.TestCase):
    class PropertyInfo:
        def hasPropertyByName(self, name):
            return name in ("SubURL", "URL")
    class Anchor:
        def __init__(self, value):
            self.value = value
        def getString(self):
            return self.value
        def setString(self, value):
            self.value = value
    class Field:
        def __init__(self, label, url, sub_url=""):
            self.anchor = HyperlinkConversionSemanticsTests.Anchor(label)
            self.props = {"URL": url, "SubURL": sub_url}
        def supportsService(self, name):
            return name == "com.sun.star.text.TextField.URL"
        def getAnchor(self):
            return self.anchor
        def getPropertySetInfo(self):
            return HyperlinkConversionSemanticsTests.PropertyInfo()
        def getPropertyValue(self, name):
            return self.props[name]
    class Fields:
        def __init__(self, values):
            self.values = values
        def createEnumeration(self):
            return iter_enum(self.values)
    class ReplaceDescriptor:
        def setSearchString(self, value):
            self.search = value
        def setReplaceString(self, value):
            self.replacement = value
        def __setattr__(self, name, value):
            object.__setattr__(self, name, value)
    class Doc:
        def __init__(self, fields):
            self.fields = fields
            self.replace_calls = []
        def getTextFields(self):
            return HyperlinkConversionSemanticsTests.Fields(self.fields)
        def createReplaceDescriptor(self):
            return HyperlinkConversionSemanticsTests.ReplaceDescriptor()
        def replaceAll(self, descriptor):
            self.replace_calls.append(descriptor)
            return 0

    def test_external_links_become_addresses_and_internal_labels_remain(self):
        external = self.Field("click here", "https://example.org/page")
        internal = self.Field("go to section", "", "_Ref123")
        doc = self.Doc([external, internal])
        self.assertEqual(convert_hyperlinks_to_text(doc), 2)
        self.assertEqual(external.anchor.value, "https://example.org/page")
        self.assertEqual(internal.anchor.value, "go to section")
        self.assertEqual(doc.replace_calls[0].search, "mailto:")
        self.assertEqual(doc.replace_calls[0].replacement, "")
        self.assertFalse(doc.replace_calls[0].SearchCaseSensitive)

    def test_mailto_external_address_is_normalized_by_document_replace(self):
        field = self.Field("email me", "mailto:reader@example.org")
        doc = self.Doc([field])
        self.assertEqual(convert_hyperlinks_to_text(doc), 1)
        self.assertEqual(field.anchor.value, "mailto:reader@example.org")
        self.assertEqual(doc.replace_calls[0].search, "mailto:")



class TabSpaceCombinationTests(unittest.TestCase):
    class Descriptor:
        def setSearchString(self, value):
            self.search = value
        def setReplaceString(self, value):
            self.replacement = value
        def __setattr__(self, name, value):
            object.__setattr__(self, name, value)
    class Doc:
        def __init__(self):
            self.descriptors = []
        def createReplaceDescriptor(self):
            return TabSpaceCombinationTests.Descriptor()
        def replaceAll(self, descriptor):
            self.descriptors.append(descriptor)
            return 1

    def test_removes_space_tab_runs_in_both_orders(self):
        doc = self.Doc()
        self.assertEqual(remove_tab_space_combinations(doc), 2)
        self.assertEqual(
            [(d.search, d.replacement) for d in doc.descriptors],
            [(r" +\t+", ""), (r"\t+ +", "")],
        )



class RepeatedUnderscoreCleanupTests(unittest.TestCase):
    class Descriptor:
        def setSearchString(self, value):
            self.search = value
        def setReplaceString(self, value):
            self.replacement = value
        def __setattr__(self, name, value):
            object.__setattr__(self, name, value)

    class Doc:
        def __init__(self):
            self.descriptors = []
        def createReplaceDescriptor(self):
            return RepeatedUnderscoreCleanupTests.Descriptor()
        def replaceAll(self, descriptor):
            self.descriptors.append(descriptor)
            return 3

    def test_collapses_runs_to_single_underscore(self):
        doc = self.Doc()
        self.assertEqual(collapse_repeated_underscores(doc), 3)
        self.assertEqual(len(doc.descriptors), 1)
        self.assertEqual(doc.descriptors[0].search, r"_{2,}")
        self.assertEqual(doc.descriptors[0].replacement, "_")
        self.assertTrue(doc.descriptors[0].SearchRegularExpression)


class SmallCapsConversionTests(unittest.TestCase):
    def test_uppercases_text_and_clears_small_caps_mapping(self):
        import sys
        from types import SimpleNamespace
        fake_uno = SimpleNamespace(Enum=lambda type_name, value: value)
        previous = sys.modules.get("uno")
        sys.modules["uno"] = fake_uno
        try:
            class Run:
                def __init__(self):
                    self.CharCaseMap = "SMALLCAPS"
                    self.value = "example"
                def getString(self):
                    return self.value
                def setString(self, value):
                    self.value = value
            run = Run()
            class Paragraph:
                def createEnumeration(self):
                    return iter_enum([run])
            class Text:
                def createEnumeration(self):
                    return iter_enum([Paragraph()])
            class Doc:
                def getText(self):
                    return Text()
            self.assertEqual(convert_small_caps_to_uppercase(Doc()), 1)
            self.assertEqual(run.value, "EXAMPLE")
            self.assertEqual(run.CharCaseMap, "NONE")
        finally:
            if previous is None:
                sys.modules.pop("uno", None)
            else:
                sys.modules["uno"] = previous


class CompactFractionParityTests(unittest.TestCase):
    class Descriptor:
        def setSearchString(self, value):
            self.search = value
        def setReplaceString(self, value):
            self.replacement = value
        def __setattr__(self, name, value):
            object.__setattr__(self, name, value)
    class Doc:
        def __init__(self):
            self.descriptors = []
        def createReplaceDescriptor(self):
            return CompactFractionParityTests.Descriptor()
        def replaceAll(self, descriptor):
            self.descriptors.append(descriptor)
            return 1

    def test_includes_all_legacy_fraction_glyphs(self):
        doc = self.Doc()
        self.assertEqual(replace_compact_fractions(doc), 18)
        mapping = {item.search: item.replacement for item in doc.descriptors}
        expected = {
            "½": "1/2", "⅓": "1/3", "⅔": "2/3", "¼": "1/4",
            "¾": "3/4", "⅕": "1/5", "⅖": "2/5", "⅗": "3/5",
            "⅘": "4/5", "⅙": "1/6", "⅚": "5/6", "⅐": "1/7",
            "⅛": "1/8", "⅜": "3/8", "⅝": "5/8", "⅞": "7/8",
            "⅑": "1/9", "⅒": "1/10",
        }
        self.assertEqual(mapping, expected)



class TableBorderWidthTierTests(unittest.TestCase):
    def test_matches_legacy_point_width_tiers_in_hundredth_mm(self):
        self.assertEqual(table_border_width_hmm(12), 18)
        self.assertEqual(table_border_width_hmm(13), 18)
        self.assertEqual(table_border_width_hmm(14), 79)
        self.assertEqual(table_border_width_hmm(20), 79)
        self.assertEqual(table_border_width_hmm(22), 106)
        self.assertEqual(table_border_width_hmm(28), 106)
        self.assertEqual(table_border_width_hmm(30), 159)
        self.assertEqual(table_border_width_hmm(36), 159)
        self.assertEqual(table_border_width_hmm(38), 212)
        self.assertEqual(table_border_width_hmm(42), 212)

    def test_accepts_numeric_font_size_inputs(self):
        self.assertEqual(table_border_width_hmm("18"), 79)



class PageStyleContentAreaTests(unittest.TestCase):
    class PageStyle:
        def __init__(self, **values):
            self.values = values
        def getPropertyValue(self, name):
            return self.values[name]

    def test_subtracts_all_four_page_margins(self):
        style = self.PageStyle(
            Width=21590, Height=27940,
            LeftMargin=2000, RightMargin=1500,
            TopMargin=1800, BottomMargin=1700,
        )
        self.assertEqual(page_style_content_area_hmm(style), (18090, 24440))

    def test_rejects_nonpositive_content_area(self):
        style = self.PageStyle(
            Width=1000, Height=2000,
            LeftMargin=600, RightMargin=500,
            TopMargin=100, BottomMargin=100,
        )
        with self.assertRaises(ValueError):
            page_style_content_area_hmm(style)


class TableCellTextCleanupTests(unittest.TestCase):
    def test_normalizes_tabs_manual_breaks_and_repeated_spaces(self):
        self.assertEqual(clean_table_cell_text("  First\t  field\nSecond\r\n"), "First field Second")

    def test_preserves_nonbreaking_spaces_and_internal_single_spaces(self):
        self.assertEqual(clean_table_cell_text("A\u00a0B C"), "A\u00a0B C")

    def test_none_and_paragraph_terminators(self):
        self.assertEqual(clean_table_cell_text(None), "")
        self.assertEqual(clean_table_cell_text("Value\r\n\n"), "Value")

    def test_is_idempotent(self):
        value = " First\t  item\nSecond "
        once = clean_table_cell_text(value)
        self.assertEqual(clean_table_cell_text(once), once)



class WriterTableTextCleanupTests(unittest.TestCase):
    class Count:
        def __init__(self, value):
            self.value = value
        def getCount(self):
            return self.value

    class Table:
        def __init__(self, values, names_count=None):
            self.rows = len(values)
            self.cols = len(values[0]) if values else 0
            self.cells = {
                (col, row): FakeCell(values[row][col])
                for row in range(self.rows)
                for col in range(self.cols)
            }
            self.Rows = WriterTableTextCleanupTests.Count(self.rows)
            self.Columns = WriterTableTextCleanupTests.Count(self.cols)
            self.names_count = (
                self.rows * self.cols if names_count is None else names_count
            )
        def getCellNames(self):
            return [str(i) for i in range(self.names_count)]
        def getCellByPosition(self, col, row):
            return self.cells[(col, row)]

    def test_normalizes_each_plain_text_cell_and_returns_change_count(self):
        table = self.Table([["  A\t B  ", "Already clean"], ["C\nD", ""]])
        self.assertEqual(clean_writer_table_text(table), 2)
        self.assertEqual(table.cells[(0, 0)].getString(), "A B")
        self.assertEqual(table.cells[(1, 0)].getString(), "Already clean")
        self.assertEqual(table.cells[(0, 1)].getString(), "C D")
        self.assertEqual(table.cells[(1, 1)].getString(), "")

    def test_second_run_is_idempotent(self):
        table = self.Table([["A\tB", "C  D"]])
        self.assertEqual(clean_writer_table_text(table), 2)
        self.assertEqual(clean_writer_table_text(table), 0)

    def test_rejects_merged_or_irregular_shape_before_writing(self):
        table = self.Table([["A", "B"], ["C", "D"]], names_count=3)
        with self.assertRaises(ValueError):
            clean_writer_table_text(table)
        self.assertEqual(
            [cell.getString() for cell in table.cells.values()],
            ["A", "B", "C", "D"],
        )



class FinalColumnGroupParagraphTests(unittest.TestCase):
    def test_removes_trailing_blank_paragraphs_and_appends_separator(self):
        self.assertEqual(
            prepare_final_column_group_paragraphs(["First", "Second", "\r", "  "]),
            ["First", "Second", ""],
        )

    def test_converts_nbsp_to_space_for_legacy_blank_test(self):
        self.assertEqual(
            prepare_final_column_group_paragraphs(["Content", "\u00a0\r"]),
            ["Content", ""],
        )

    def test_retains_one_blank_paragraph_when_cell_is_empty(self):
        self.assertEqual(prepare_final_column_group_paragraphs(["", "\r"]), [""])

    def test_tabs_are_not_blank_under_legacy_trim_semantics(self):
        self.assertEqual(prepare_final_column_group_paragraphs(["Content", "\t"]), ["Content", "\t", ""])

    def test_empty_input_produces_one_separator_paragraph(self):
        self.assertEqual(prepare_final_column_group_paragraphs([]), [""])


class LegacyTableCellEmptyPredicateTests(unittest.TestCase):
    def test_matches_raw_word_cell_marker_length_rule(self):
        self.assertTrue(legacy_table_cell_is_empty("\r\x07"))
        self.assertTrue(legacy_table_cell_is_empty("  \r\x07"))
        self.assertFalse(legacy_table_cell_is_empty("A\r\x07"))
        self.assertFalse(legacy_table_cell_is_empty("\t\r\x07"))

    def test_uses_ordinary_space_trim_not_unicode_whitespace(self):
        self.assertFalse(legacy_table_cell_is_empty("\u00a0\r\x07"))
        self.assertTrue(legacy_table_cell_is_empty(" \r\x07"))

    def test_none_is_empty(self):
        self.assertTrue(legacy_table_cell_is_empty(None))


class LegacyTableHeaderCellEmptyTests(unittest.TestCase):
    def test_removes_word_cell_and_paragraph_markers(self):
        self.assertTrue(legacy_table_header_cell_is_empty("\\r\\x07"))
        self.assertTrue(legacy_table_header_cell_is_empty("\\r\\n\\x07"))

    def test_removes_nbsp_before_testing(self):
        self.assertTrue(legacy_table_header_cell_is_empty("\\u00a0\\r\\x07"))

    def test_preserves_tabs_as_content(self):
        self.assertFalse(legacy_table_header_cell_is_empty("\\t\\r\\x07"))

    def test_nonblank_header_is_not_empty(self):
        self.assertFalse(legacy_table_header_cell_is_empty("Header\\r\\x07"))

    def test_none_is_empty(self):
        self.assertTrue(legacy_table_header_cell_is_empty(None))



if __name__ == "__main__":
    unittest.main()
