# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""LibreOffice macro entry points; UI bindings are intentionally deferred.

LibreOffice runs this file as a standalone script, not as part of a package,
so it must import ``vistatype_lp`` by absolute name. The folder that contains
the ``vistatype_lp`` package is added to ``sys.path`` first. Install the whole
``vistatype_lp`` folder under the user profile's ``Scripts/python`` directory.

Each macro is one Undo step, except that Writer discards its undo history when
styles are changed through the API: after a macro that edits styles
(the full conversion, style normalization) Ctrl+Z cannot take it back, so save a
copy first.
"""
import os
import sys


def _ensure_package_on_path():
    candidates = []
    # LibreOffice runs this file with exec() and only sets __file__ afterwards,
    # but it compiles the source with the real path as the code filename.
    here = globals().get("__file__") or sys._getframe(0).f_code.co_filename
    if here and os.path.isabs(here):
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


def _warn_if_font_missing(doc):
    """Writer substitutes another font silently, so say when ours is not installed."""
    if not L.installed_font(LARGE_PRINT_FONT):
        _show(doc, "Font not installed",
              "{0} is not installed, so another font is shown. Install it and restart "
              "LibreOffice.".format(LARGE_PRINT_FONT))


def _convert(size):
    doc = _document()
    with _undo(doc, "VistaType Large Print %d pt" % size):
        result = run_large_print_conversion(doc, base_font_size=size)
    _warn_if_font_missing(doc)
    return "VistaType Large Print conversion complete: {0}.".format(result)


def _set_styles(size):
    result = _run("VistaType Large Print: set styles %d pt" % size, set_large_print_styles, size)
    _warn_if_font_missing(_document())
    return result


def _set_selected(size):
    doc = _document()
    with _undo(doc, "VistaType Large Print: selected text %d pt" % size):
        count = set_selected_text_size(doc, size)
    return "Set selected text to {0} pt ({1} characters).".format(size, count)


def ApplyLargePrint18pt(*args):
    return _convert(18)


def ApplyLargePrint24pt(*args):
    return _convert(24)


def RunLargePrintConversion18pt(*args):
    return _convert(18)


def RunLargePrintConversion24pt(*args):
    return _convert(24)


def _run(title, function, *params):
    doc = _document()
    with _undo(doc, title):
        return str(function(doc, *params))


def CleanupLargePrintText(*args):
    return _run("VistaType Large Print: clean up text", cleanup_text_artifacts)


def NormalizeLargePrintStyles(*args):
    return _run("VistaType Large Print: normalize styles", normalize_paragraph_styles, 18)


def ResizeLargePrintGraphics(*args):
    return _run("VistaType Large Print: resize graphics", resize_images_to_page)


def SetLargePrintStyles18pt(*args):
    return _set_styles(18)


def FillEmptyLargePrintTableCells(*args):
    return _run("VistaType Large Print: fill empty cells", fill_empty_cells_in_document, "—")


def TransposeFirstLargePrintTable(*args):
    return _run("VistaType Large Print: transpose table", transpose_first_table)


def InsertCountedFillInLine(*args):
    doc = _document()
    cursor = doc.getCurrentController().getViewCursor()
    cursor.collapseToEnd()
    with _undo(doc, "VistaType Large Print: fill-in line"):
        return str(insert_counted_fill_in_line(doc, cursor, 40))


def InspectLargePrintSettings(*args):
    doc = _document()
    return _show(doc, "Large-print settings", inspect_document(doc))


def SetSelectedText18pt(*args):
    return _set_selected(18)


# --- Helpers for the commands below ---------------------------------------

from vistatype_lp import conversions as C, legacy_ports as L, large_print as P  # noqa: E402
from vistatype_lp.writer_util import LARGE_PRINT_FONT  # noqa: E402
from vistatype_lp import page_layout, palette, prepare  # noqa: E402


def _size(doc):
    """The default style's size when it is a large-print tier, otherwise 18 pt."""
    size = inspect_document(doc)["default_font_size"]
    return size if size >= 14 else 18


def _table(doc):
    table = doc.getCurrentController().getViewCursor().getPropertyValue("TextTable")
    if table is None:
        raise ValueError("Click inside a table first.")
    return table


def _paragraph(doc):
    view = doc.getCurrentController().getViewCursor()
    cursor = view.getText().createTextCursorByRange(view.getStart())
    cursor.gotoStartOfParagraph(False)
    cursor.gotoEndOfParagraph(True)
    return cursor.createEnumeration().nextElement()


def _texts(doc):
    return [paragraph.getString() for paragraph in C.iter_paragraphs(doc)]


def _show(doc, title, value):
    """Show a report in a message box and return it as text."""
    if isinstance(value, dict):
        message = "\n".join("{0}: {1}".format(key, item) for key, item in value.items())
    else:
        message = str(value)
    message = message or "Nothing found."
    window = doc.getCurrentController().getFrame().getContainerWindow()
    # 1 = INFOBOX, 1 = OK button
    window.getToolkit().createMessageBox(window, 1, 1, title, message[:3000]).execute()
    return message


def _at_cursor(title, function, *params):
    """Run a fill-in function at the text cursor."""
    doc = _document()
    cursor = doc.getCurrentController().getViewCursor()
    cursor.collapseToEnd()
    with _undo(doc, title):
        return str(function(doc, cursor, *params))


def _on_table(title, function, *params, with_doc=True):
    doc = _document()
    table = _table(doc)
    args = (doc, table) if with_doc else (table,)
    with _undo(doc, title):
        return str(function(*(args + params)))


def _on_paragraph(title, function, *params):
    doc = _document()
    paragraph = _paragraph(doc)
    with _undo(doc, title):
        return str(function(paragraph, *params))


def CleanupCollapseUnderscores(*args):
    """Collapse repeated underscores."""
    return _run("VistaType: Collapse repeated underscores", C.collapse_repeated_underscores)


def CleanupMultipleSpaces(*args):
    """Remove multiple spaces."""
    return _run("VistaType: Remove multiple spaces", C.remove_multiple_spaces)


def CleanupUnderlinedTabs(*args):
    """Replace underlined tabs with underscores."""
    return _run("VistaType: Replace underlined tabs with underscores", C.replace_underlined_tabs_with_underscores)


def CleanupTabsAtParagraphEdges(*args):
    """Remove tabs at paragraph edges."""
    return _run("VistaType: Remove tabs at paragraph edges", C.remove_tabs_before_after_paragraph_marks)


def CleanupTabsToSpaces(*args):
    """Replace tabs with a single space."""
    return _run("VistaType: Replace tabs with a single space", C.replace_tabs_with_single_space)


def CleanupTabSpaceCombinations(*args):
    """Remove tab and space combinations."""
    return _run("VistaType: Remove tab and space combinations", C.remove_tab_space_combinations)


def CleanupManualLineBreaks(*args):
    """Replace manual line breaks with spaces."""
    return _run("VistaType: Replace manual line breaks with spaces", C.replace_manual_line_breaks)


def CleanupZeroWidthSpaces(*args):
    """Delete zero-width spaces."""
    return _run("VistaType: Delete zero-width spaces", C.delete_zero_width_spaces)


def CleanupNonbreakingSpaces(*args):
    """Replace non-breaking spaces."""
    return _run("VistaType: Replace non-breaking spaces", C.replace_nonbreaking_spaces)


def CleanupSpacesBeforePunctuation(*args):
    """Remove spaces before punctuation."""
    return _run("VistaType: Remove spaces before punctuation", C.remove_spaces_before_punctuation)


def CleanupParagraphSpaceErrors(*args):
    """Remove spaces at paragraph edges."""
    return _run("VistaType: Remove spaces at paragraph edges", C.fix_paragraph_space_errors)


def CleanupHyphenSpacing(*args):
    """Fix hyphen errors."""
    return _run("VistaType: Fix hyphen errors", C.normalize_legacy_hyphens)


def CleanupDashSpacingBothSides(*args):
    """Put one space on each side of dashes."""
    return _run("VistaType: Put one space on each side of dashes", C.normalize_dash_spacing)


def CleanupSquareBullets(*args):
    """Delete square bullet characters."""
    return _run("VistaType: Delete square bullet characters", C.delete_square_bullet_characters)


def CleanupFractions(*args):
    """Expand fraction characters."""
    return _run("VistaType: Expand fraction characters", C.replace_compact_fractions)


def CleanupOrdinals(*args):
    """Take ordinals out of superscript."""
    return _run("VistaType: Take ordinals out of superscript", C.convert_superscript_ordinals_to_text)


def CleanupSmallCaps(*args):
    """Change small caps to all caps."""
    return _run("VistaType: Change small caps to all caps", C.convert_small_caps_to_uppercase)


def CleanupItalics(*args):
    """Change italics to dashed underline."""
    return _run("VistaType: Change italics to dashed underline", L.replace_italics_with_dashed_underline)


def CleanupStrongToBold(*args):
    """Change Strong Emphasis to bold."""
    return _run("VistaType: Change Strong Emphasis to bold", L.replace_strong_with_bold)


def CleanupWhiteText(*args):
    """Make white text automatic."""
    return _run("VistaType: Make white text automatic", L.replace_white_text_with_automatic)


def CleanupAbbyyStyles(*args):
    """Fix ABBYY styles."""
    return _run("VistaType: Fix ABBYY styles", C.fix_abbyy_text_and_headers)


def CleanupEmptyParagraphs(*args):
    """Remove empty paragraphs."""
    return _run("VistaType: Remove empty paragraphs", C.remove_empty_paragraphs)


def CleanupBlankParagraphRuns(*args):
    """Collapse runs of blank paragraphs."""
    return _run("VistaType: Collapse runs of blank paragraphs", C.collapse_blank_paragraphs)


def CleanupParagraphAfterImages(*args):
    """End the paragraph after inline pictures."""
    return _run("VistaType: End the paragraph after inline pictures", L.add_paragraph_after_inline_images)


def CleanupTextBoxesAndFrames(*args):
    """Remove text boxes and frames."""
    return _run("VistaType: Remove text boxes and frames", L.remove_text_boxes_and_frames)


def CleanupBulletsAndNumbering(*args):
    """Remove box bullets, bullets and numbering."""
    return _run("VistaType: Remove box bullets, bullets and numbering", L.remove_box_bullets_bullets_and_numbers)


def CleanupEnDashSpacing(*args):
    """Remove spaces around en dashes."""
    return _run("VistaType: Remove spaces around en dashes", C.normalize_legacy_dashes, "\u2013")


def CleanupEmDashSpacing(*args):
    """Remove spaces around em dashes."""
    return _run("VistaType: Remove spaces around em dashes", C.normalize_legacy_dashes, "\u2014")


def LinksShowAddressesAsText(*args):
    """Replace link labels with their addresses."""
    return _run("VistaType: Replace link labels with their addresses", C.convert_hyperlinks_to_text)


def LinksShowAddresses(*args):
    """Show every link as its address."""
    return _run("VistaType: Show every link as its address", C.convert_hyperlinks_to_addresses)


def LinksRemove(*args):
    """Remove links and their formatting."""
    return _run("VistaType: Remove links and their formatting", C.remove_hyperlink_formatting)


def ParagraphKeepWithNext(*args):
    """Toggle keep with next."""
    return _on_paragraph("VistaType: Toggle keep with next", C.toggle_paragraph_keep_with_next)


def ParagraphKeepLinesTogether(*args):
    """Toggle keep lines together."""
    return _on_paragraph("VistaType: Toggle keep lines together", L.toggle_keep_lines_together)


def ParagraphPageBreakBefore(*args):
    """Toggle page break before."""
    return _on_paragraph("VistaType: Toggle page break before", L.toggle_page_break_before)


def ParagraphSpaceAfter(*args):
    """Toggle space after."""
    doc = _document()
    return _on_paragraph("VistaType: toggle space after",
                         C.toggle_space_after_font_size, _size(doc))


def ParagraphTitleCase(*args):
    """Apply title case."""
    return _on_paragraph("VistaType: Apply title case", L.apply_title_case)


def ParagraphCompressMath(*args):
    """Compress linear math in this paragraph."""
    return _on_paragraph("VistaType: compress linear math",
                         lambda paragraph: L.compress_linear_math([paragraph]))


def ParagraphFixSpacing(*args):
    """Set paragraph spacing."""
    return _run("VistaType: Set paragraph spacing", C.fix_paragraph_spacing)


def StylesResetDirectFontSizes(*args):
    """Clear hand-applied font sizes."""
    return _run("VistaType: Clear hand-applied font sizes", lambda doc: C.reset_direct_font_sizes(doc.getText()))


def StylesRemoveUnused(*args):
    """Remove unused custom styles."""
    return _run("VistaType: Remove unused custom styles", C.remove_unused_custom_styles)


def StylesUnifiedSizes(*args):
    """Set the VistaType style sizes."""
    return _run("VistaType: Set the VistaType style sizes", C.set_legacy_unified_style_font_sizes, _size(_document()))


def StylesHeadings(*args):
    """Set the VistaType heading styles."""
    return _run("VistaType: Set the VistaType heading styles", C.set_legacy_heading_styles, _size(_document()))


def StylesCharacterSpacing(*args):
    """Set the VistaType character spacing."""
    return _run("VistaType: Set the VistaType character spacing", C.set_legacy_style_character_spacing, _size(_document()))


def StylesListIndents(*args):
    """Set the VistaType list indents."""
    return _run("VistaType: Set the VistaType list indents", C.set_legacy_list_paragraph_indents, _size(_document()))


def StylesBorders(*args):
    """Set the VistaType style borders."""
    return _run("VistaType: Set the VistaType style borders", C.set_legacy_style_borders, _size(_document()))


def PageSetup(*args):
    """Apply the large-print page setup."""
    return _run("VistaType: Apply the large-print page setup", L.apply_page_setup)


def PageBreaksFromSections(*args):
    """Replace section breaks with page breaks."""
    return _run("VistaType: Replace section breaks with page breaks", L.replace_section_breaks_with_page_breaks)


def PageRemoveHeadersAndFooters(*args):
    """Remove all headers and footers."""
    return _run("VistaType: Remove all headers and footers", C.remove_headers_and_footers)


def PageTabStops(*args):
    """Set TOC and print page number tab stops."""
    return _run("VistaType: Set TOC and print page number tab stops", L.set_toc_and_print_page_num_tab_stops)


def PageBlack(*args):
    """Black page."""
    return _run("VistaType: Black page", L.set_page_to_black)


def PageWhite(*args):
    """White page."""
    return _run("VistaType: White page", L.set_page_to_white)


def PageToggleColor(*args):
    """Toggle page color."""
    return _run("VistaType: Toggle page color", L.toggle_page_color)


def PageDisplayForLargePrint(*args):
    """Set the display for large print."""
    return _run("VistaType: Set the display for large print", L.set_display_for_large_print)


def PageRefresh(*args):
    """Update fields and indexes."""
    return _run("VistaType: Update fields and indexes", L.refresh_document)


def GraphicsInline(*args):
    """Anchor every picture as a character."""
    return _run("VistaType: Anchor every picture as a character", C.set_images_inline)


def TocCleanText(*args):
    """Clean contents text."""
    return _run("VistaType: Clean contents text", C.clean_toc_text)


def TocFormatPageNumbers(*args):
    """Format contents page numbers."""
    return _run("VistaType: Format contents page numbers", C.format_toc_page_numbers)


def RefPagesAutoTag(*args):
    """Tag reference page numbers."""
    return _run("VistaType: Tag reference page numbers", L.autotag_page_numbers)


def RefPagesTagParagraph(*args):
    """Tag this paragraph as a page number."""
    return _on_paragraph("VistaType: Tag this paragraph as a page number", L.manual_tag_with_dollar_pg)


def RefPagesRemoveTag(*args):
    """Remove this paragraph's page tag."""
    return _on_paragraph("VistaType: Remove this paragraph's page tag", L.remove_dollar_pg_for_retag)


def RefPagesTagsOnOwnParagraph(*args):
    """Start each page tag on its own paragraph."""
    return _run("VistaType: Start each page tag on its own paragraph", L.start_pg_tags_on_own_paragraph)


def RefPagesColorTags(*args):
    """Color page tags red."""
    return _run("VistaType: Color page tags red", L.color_dollar_pg_red)


def RefPagesFormatTagged(*args):
    """Format tagged page numbers."""
    return _run("VistaType: Format tagged page numbers", page_layout.format_page_number_bars)


def RefPagesFormatStyled(*args):
    """Format Print Pg Num paragraphs."""
    return _run("VistaType: Format Print Pg Num paragraphs", page_layout.format_page_number_bars)


def RefPagesHiddenNumber(*args):
    """Add hidden page numbers to the page number bar."""
    return _run("VistaType: Add hidden page numbers to the page number bar", page_layout.format_page_number_bars)


def RefPagesFixAroundTables(*args):
    """Check page numbers around tables."""
    return _run("VistaType: Check page numbers around tables", L.fix_reference_pages_around_tables)


def RefPagesValidate(*args):
    """Page tag validation."""
    doc = _document()
    return _show(doc, "Page tag validation", L.validate_dollar_pg(doc))


def RefPagesFindCandidates(*args):
    """Possible page numbers."""
    doc = _document()
    return _show(doc, "Possible page numbers", C.find_reference_page_candidates(_texts(doc)))


def RefPagesCount(*args):
    """Tagged page numbers."""
    doc = _document()
    return _show(doc, "Tagged page numbers", C.count_reference_page_tags(_texts(doc)))


def InsertFillInLine(*args):
    """Insert a fill-in line."""
    return _at_cursor("VistaType: fill-in line", C.insert_fill_in_line)


def InsertFillInToMargin(*args):
    """Fill in to the right margin."""
    return _at_cursor("VistaType: fill in to margin", C.insert_fill_in_to_margin)


def ListsToText(*args):
    """Change automatic numbering to typed text."""
    return _run("VistaType: Change automatic numbering to typed text", C.convert_writer_lists_to_text)


def ListsHorizontalToVertical(*args):
    """Change one-row tables to vertical lists."""
    return _run("VistaType: Change one-row tables to vertical lists", C.convert_horizontal_lists_to_vertical)


def TableToAccessibleList(*args):
    """Table to list."""
    return _on_table("VistaType: Table to list", C.convert_table_to_accessible_list)


def TableRowHeaderToList(*args):
    """Row header table to list."""
    return _on_table("VistaType: Row header table to list", L.convert_r_only_table_to_list)


def TableRowColumnHeaderToList(*args):
    """Row and column header table to list."""
    return _on_table("VistaType: Row and column header table to list", L.convert_rc_table_to_list)


def TableToColumnText(*args):
    """Table to one paragraph per cell."""
    return _on_table("VistaType: Table to one paragraph per cell", C.writer_table_to_column_text)


def TableTranspose(*args):
    """Transpose this table."""
    return _on_table("VistaType: Transpose this table", C.transpose_writer_table)


def TableReflowTwoColumns(*args):
    """Reflow table to 2 columns."""
    return _on_table("VistaType: Reflow table to 2 columns", C.reflow_writer_table, 2)


def TableReflowThreeColumns(*args):
    """Reflow table to 3 columns."""
    return _on_table("VistaType: Reflow table to 3 columns", C.reflow_writer_table, 3)


def TableFillEmptyCells(*args):
    """Fill empty cells in this table."""
    return _on_table("VistaType: Fill empty cells in this table", C.fill_empty_cells_in_table)


def TableCleanText(*args):
    """Clean this table's text."""
    return _on_table("VistaType: Clean this table's text", C.clean_writer_table_text, with_doc=False)


def TableRepeatHeaderRow(*args):
    """Repeat the header row."""
    return _on_table("VistaType: Repeat the header row", C.set_table_header_row, with_doc=False)


def TableHeaderSetup(*args):
    """Set up row and column headers."""
    return _on_table("VistaType: Set up row and column headers", L.table_row_column_header_setup, with_doc=False)


def TableCaseFirstRow(*args):
    """Apply capitals to the first row."""
    return _on_table("VistaType: Apply capitals to the first row", L.apply_character_case_to_row_headers, with_doc=False)


def TableCaseFirstColumn(*args):
    """Apply capitals to the first column."""
    return _on_table("VistaType: Apply capitals to the first column", L.apply_character_case_to_column_headers, with_doc=False)


def TableKeepTogether(*args):
    """Keep table rows with the next."""
    return _on_table("VistaType: Keep table rows with the next", L.table_mark_keep_with_next, with_doc=False)


def TablePicturesInline(*args):
    """Anchor this table's pictures as characters."""
    return _on_table("VistaType: Anchor this table's pictures as characters", L.make_pictures_in_table_inline)


def TableStyleCellsAndPictures(*args):
    """Style cell paragraphs and pictures."""
    return _on_table("VistaType: Style cell paragraphs and pictures", L.style_in_cell_paragraph_and_image)


def TableTranscriberNote(*args):
    """Insert a transcriber note."""
    return _on_table("VistaType: Insert a transcriber note", L.insert_table_transcriber_note)


def TableBorderWeight(*args):
    """Set this table's border weight."""
    doc = _document()
    return _on_table("VistaType: table borders", L.set_table_border_weight,
                     _size(doc), with_doc=False)


def TableAllBorderWeights(*args):
    """Set all table border weights."""
    return _run("VistaType: Set all table border weights", C.set_table_border_weights, _size(_document()))


def TableRemoveBlankLinesBefore(*args):
    """Remove blank lines before tables."""
    return _run("VistaType: Remove blank lines before tables", L.remove_empty_paragraphs_before_tables)


def TableCheckIntegrity(*args):
    """Table check."""
    doc = _document()
    return _show(doc, "Table check", L.validate_table_integrity_for_list_or_rotation(_table(doc)))


def TemplateAttach(*args):
    """Attach the large-print template."""
    doc = _document()
    with _undo(doc, "VistaType: attach template"):
        return str(L.attach_lp_template(doc, L.default_lp_template_url()))


def TemplateAttachAndConvert(*args):
    """Attach the template and convert."""
    result = _run("VistaType: Attach the template and convert", lambda doc, size: L.attach_template_and_convert(doc, base_font_size=size), _size(_document()))
    _warn_if_font_missing(_document())
    return result


def ReportCompatibility(*args):
    """File format check."""
    doc = _document()
    return _show(doc, "File format check", L.check_compatibility(doc)[1] or "This document format is fine.")


def ApplyLargePrint20pt(*args):
    return _convert(20)


def SetLargePrintStyles20pt(*args):
    return _set_styles(20)


def SetSelectedText20pt(*args):
    return _set_selected(20)


def ApplyLargePrint22pt(*args):
    return _convert(22)


def SetLargePrintStyles22pt(*args):
    return _set_styles(22)


def SetSelectedText22pt(*args):
    return _set_selected(22)


def SetLargePrintStyles24pt(*args):
    return _set_styles(24)


def SetSelectedText24pt(*args):
    return _set_selected(24)


def ApplyLargePrint26pt(*args):
    return _convert(26)


def SetLargePrintStyles26pt(*args):
    return _set_styles(26)


def SetSelectedText26pt(*args):
    return _set_selected(26)


def ApplyLargePrint28pt(*args):
    return _convert(28)


def SetLargePrintStyles28pt(*args):
    return _set_styles(28)


def SetSelectedText28pt(*args):
    return _set_selected(28)


def ApplyLargePrint30pt(*args):
    return _convert(30)


def SetLargePrintStyles30pt(*args):
    return _set_styles(30)


def SetSelectedText30pt(*args):
    return _set_selected(30)


def ApplyLargePrint32pt(*args):
    return _convert(32)


def SetLargePrintStyles32pt(*args):
    return _set_styles(32)


def SetSelectedText32pt(*args):
    return _set_selected(32)


def ApplyLargePrint34pt(*args):
    return _convert(34)


def SetLargePrintStyles34pt(*args):
    return _set_styles(34)


def SetSelectedText34pt(*args):
    return _set_selected(34)


def ApplyLargePrint36pt(*args):
    return _convert(36)


def SetLargePrintStyles36pt(*args):
    return _set_styles(36)


def SetSelectedText36pt(*args):
    return _set_selected(36)


def ApplyLargePrint38pt(*args):
    return _convert(38)


def SetLargePrintStyles38pt(*args):
    return _set_styles(38)


def SetSelectedText38pt(*args):
    return _set_selected(38)


def ApplyLargePrint40pt(*args):
    return _convert(40)


def SetLargePrintStyles40pt(*args):
    return _set_styles(40)


def SetSelectedText40pt(*args):
    return _set_selected(40)


def ApplyLargePrint42pt(*args):
    return _convert(42)


def SetLargePrintStyles42pt(*args):
    return _set_styles(42)


def SetSelectedText42pt(*args):
    return _set_selected(42)


def StylesVistaTypeColors(*args):
    """Apply the VistaType colors to styles."""
    return _run("VistaType: colors", palette.apply_palette_styles, _size(_document()))


def TableColorYellowOnWhite(*args):
    """Yellow and white bands on every table."""
    return _run("VistaType: yellow tables", palette.band_all_tables, "yellow")


def TableColorGrayScale(*args):
    """Gray bands on every table."""
    return _run("VistaType: gray tables", palette.band_all_tables, "gray")


def TableColorYellowOnBlack(*args):
    """Yellow on black bands on every table."""
    return _run("VistaType: black tables", palette.band_all_tables, "black")


def TableColorRemove(*args):
    """Remove table colors."""
    return _run("VistaType: no table colors", palette.band_all_tables, "none")


def ParagraphMarkAsCaption(*args):
    """Mark this paragraph as a caption."""
    return _on_paragraph("VistaType: caption",
                         lambda p: p.setPropertyValue("ParaStyleName", "Caption"))


def GraphicsShowDescriptions(*args):
    """Show picture descriptions as captions."""
    return _run("VistaType: picture descriptions", palette.show_image_descriptions)


def PageLetter1Inch(*args):
    """Page size: letter, 1 inch margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Letter1Inch")


def PageLetter1InchBound(*args):
    """Page size: letter, 1 inch margins, bound with mirrored margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Letter1InchBound")


def PageLetter075Inch(*args):
    """Page size: letter, 0.75 inch margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Letter075Inch")


def PageLetter075InchBound(*args):
    """Page size: letter, 0.75 inch margins, bound with mirrored margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Letter075InchBound")


def PageLetterHalfInch(*args):
    """Page size: letter, 0.5 inch margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "LetterHalfInch")


def PageLetterHalfInchBound(*args):
    """Page size: letter, 0.5 inch margins, bound with mirrored margins."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "LetterHalfInchBound")


def PageIpadMiniPortrait(*args):
    """Page size: iPad mini (A20 Pro), portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadMiniPortrait")


def PageIpadMiniLandscape(*args):
    """Page size: iPad mini (A20 Pro), landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadMiniLandscape")


def PageIpad11Portrait(*args):
    """Page size: iPad and iPad Air 11-inch, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Ipad11Portrait")


def PageIpad11Landscape(*args):
    """Page size: iPad and iPad Air 11-inch, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Ipad11Landscape")


def PageIpadPro11Portrait(*args):
    """Page size: iPad Pro 11-inch (M5), portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadPro11Portrait")


def PageIpadPro11Landscape(*args):
    """Page size: iPad Pro 11-inch (M5), landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadPro11Landscape")


def PageIpadAir13Portrait(*args):
    """Page size: iPad Air 13-inch, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadAir13Portrait")


def PageIpadAir13Landscape(*args):
    """Page size: iPad Air 13-inch, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadAir13Landscape")


def PageIpadPro13Portrait(*args):
    """Page size: iPad Pro 13-inch (M5), portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadPro13Portrait")


def PageIpadPro13Landscape(*args):
    """Page size: iPad Pro 13-inch (M5), landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "IpadPro13Landscape")


def PageTablet97Portrait(*args):
    """Page size: older 9.7-inch tablet, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet97Portrait")


def PageTablet97Landscape(*args):
    """Page size: older 9.7-inch tablet, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet97Landscape")


def PageTablet101Portrait(*args):
    """Page size: older 10.1-inch tablet, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet101Portrait")


def PageTablet101Landscape(*args):
    """Page size: older 10.1-inch tablet, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet101Landscape")


def PageTablet102Portrait(*args):
    """Page size: older 10.2-inch tablet, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet102Portrait")


def PageTablet102Landscape(*args):
    """Page size: older 10.2-inch tablet, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet102Landscape")


def PageTablet105Portrait(*args):
    """Page size: older 10.5-inch tablet, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet105Portrait")


def PageTablet105Landscape(*args):
    """Page size: older 10.5-inch tablet, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet105Landscape")


def PageTablet11Portrait(*args):
    """Page size: older 11-inch tablet, portrait."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet11Portrait")


def PageTablet11Landscape(*args):
    """Page size: older 11-inch tablet, landscape."""
    return _run("VistaType: page size", page_layout.apply_page_layout, "Tablet11Landscape")

def _prepare(size):
    doc = _document()
    with _undo(doc, "VistaType: prepare document %d pt" % size):
        result = prepare.prepare_document(doc, size)
    _warn_if_font_missing(doc)
    return _show(doc, "Document prepared. Check the page numbers tagged.", result)


def PrepareDocument18pt(*args):
    """Do everything at 18 pt (tag page numbers, style, stripe tables)."""
    return _prepare(18)


def PrepareDocument20pt(*args):
    """Do everything at 20 pt (tag page numbers, style, stripe tables)."""
    return _prepare(20)


def PrepareDocument22pt(*args):
    """Do everything at 22 pt (tag page numbers, style, stripe tables)."""
    return _prepare(22)


def PrepareDocument24pt(*args):
    """Do everything at 24 pt (tag page numbers, style, stripe tables)."""
    return _prepare(24)


def PrepareDocument26pt(*args):
    """Do everything at 26 pt (tag page numbers, style, stripe tables)."""
    return _prepare(26)


def PrepareDocument28pt(*args):
    """Do everything at 28 pt (tag page numbers, style, stripe tables)."""
    return _prepare(28)


def PrepareDocument30pt(*args):
    """Do everything at 30 pt (tag page numbers, style, stripe tables)."""
    return _prepare(30)


def PrepareDocument32pt(*args):
    """Do everything at 32 pt (tag page numbers, style, stripe tables)."""
    return _prepare(32)


def PrepareDocument34pt(*args):
    """Do everything at 34 pt (tag page numbers, style, stripe tables)."""
    return _prepare(34)


def PrepareDocument36pt(*args):
    """Do everything at 36 pt (tag page numbers, style, stripe tables)."""
    return _prepare(36)


def PrepareDocument38pt(*args):
    """Do everything at 38 pt (tag page numbers, style, stripe tables)."""
    return _prepare(38)


def PrepareDocument40pt(*args):
    """Do everything at 40 pt (tag page numbers, style, stripe tables)."""
    return _prepare(40)


def PrepareDocument42pt(*args):
    """Do everything at 42 pt (tag page numbers, style, stripe tables)."""
    return _prepare(42)


g_exportedScripts = (
    PrepareDocument18pt,
    PrepareDocument20pt,
    PrepareDocument22pt,
    PrepareDocument24pt,
    PrepareDocument26pt,
    PrepareDocument28pt,
    PrepareDocument30pt,
    PrepareDocument32pt,
    PrepareDocument34pt,
    PrepareDocument36pt,
    PrepareDocument38pt,
    PrepareDocument40pt,
    PrepareDocument42pt,
    
    ApplyLargePrint18pt, ApplyLargePrint20pt, ApplyLargePrint22pt, ApplyLargePrint24pt, ApplyLargePrint26pt, ApplyLargePrint28pt, ApplyLargePrint30pt, ApplyLargePrint32pt, ApplyLargePrint34pt, ApplyLargePrint36pt, ApplyLargePrint38pt, ApplyLargePrint40pt, ApplyLargePrint42pt,
    RunLargePrintConversion18pt, RunLargePrintConversion24pt,
    CleanupLargePrintText, NormalizeLargePrintStyles,
    ResizeLargePrintGraphics, SetLargePrintStyles18pt, SetLargePrintStyles20pt, SetLargePrintStyles22pt, SetLargePrintStyles24pt, SetLargePrintStyles26pt, SetLargePrintStyles28pt, SetLargePrintStyles30pt, SetLargePrintStyles32pt, SetLargePrintStyles34pt, SetLargePrintStyles36pt, SetLargePrintStyles38pt, SetLargePrintStyles40pt, SetLargePrintStyles42pt,
    InspectLargePrintSettings, SetSelectedText18pt, SetSelectedText20pt, SetSelectedText22pt, SetSelectedText24pt, SetSelectedText26pt, SetSelectedText28pt, SetSelectedText30pt, SetSelectedText32pt, SetSelectedText34pt, SetSelectedText36pt, SetSelectedText38pt, SetSelectedText40pt, SetSelectedText42pt,
    FillEmptyLargePrintTableCells, TransposeFirstLargePrintTable,
    InsertCountedFillInLine,
    CleanupCollapseUnderscores,
    CleanupMultipleSpaces,
    CleanupUnderlinedTabs,
    CleanupTabsAtParagraphEdges,
    CleanupTabsToSpaces,
    CleanupTabSpaceCombinations,
    CleanupManualLineBreaks,
    CleanupZeroWidthSpaces,
    CleanupNonbreakingSpaces,
    CleanupSpacesBeforePunctuation,
    CleanupParagraphSpaceErrors,
    CleanupHyphenSpacing,
    CleanupDashSpacingBothSides,
    CleanupSquareBullets,
    CleanupFractions,
    CleanupOrdinals,
    CleanupSmallCaps,
    CleanupItalics,
    CleanupStrongToBold,
    CleanupWhiteText,
    CleanupAbbyyStyles,
    CleanupEmptyParagraphs,
    CleanupBlankParagraphRuns,
    CleanupParagraphAfterImages,
    CleanupTextBoxesAndFrames,
    CleanupBulletsAndNumbering,
    CleanupEnDashSpacing,
    CleanupEmDashSpacing,
    LinksShowAddressesAsText,
    LinksShowAddresses,
    LinksRemove,
    ParagraphKeepWithNext,
    ParagraphKeepLinesTogether,
    ParagraphPageBreakBefore,
    ParagraphSpaceAfter,
    ParagraphTitleCase,
    ParagraphCompressMath,
    ParagraphFixSpacing,
    StylesResetDirectFontSizes,
    StylesRemoveUnused,
    StylesUnifiedSizes,
    StylesHeadings,
    StylesCharacterSpacing,
    StylesListIndents,
    StylesBorders,
    PageSetup,
    PageBreaksFromSections,
    PageRemoveHeadersAndFooters,
    PageTabStops,
    PageBlack,
    PageWhite,
    PageToggleColor,
    PageDisplayForLargePrint,
    PageRefresh,
    GraphicsInline,
    TocCleanText,
    TocFormatPageNumbers,
    RefPagesAutoTag,
    RefPagesTagParagraph,
    RefPagesRemoveTag,
    RefPagesTagsOnOwnParagraph,
    RefPagesColorTags,
    RefPagesFormatTagged,
    RefPagesFormatStyled,
    RefPagesHiddenNumber,
    RefPagesFixAroundTables,
    RefPagesValidate,
    RefPagesFindCandidates,
    RefPagesCount,
    InsertFillInLine,
    InsertFillInToMargin,
    ListsToText,
    ListsHorizontalToVertical,
    TableToAccessibleList,
    TableRowHeaderToList,
    TableRowColumnHeaderToList,
    TableToColumnText,
    TableTranspose,
    TableReflowTwoColumns,
    TableReflowThreeColumns,
    TableFillEmptyCells,
    TableCleanText,
    TableRepeatHeaderRow,
    TableHeaderSetup,
    TableCaseFirstRow,
    TableCaseFirstColumn,
    TableKeepTogether,
    TablePicturesInline,
    TableStyleCellsAndPictures,
    TableTranscriberNote,
    TableBorderWeight,
    TableAllBorderWeights,
    TableRemoveBlankLinesBefore,
    TableCheckIntegrity,
    TemplateAttach,
    TemplateAttachAndConvert,
    ReportCompatibility,
    StylesVistaTypeColors,
    TableColorYellowOnWhite,
    TableColorGrayScale,
    TableColorYellowOnBlack,
    TableColorRemove,
    ParagraphMarkAsCaption,
    GraphicsShowDescriptions,
    PageLetter1Inch,
    PageLetter1InchBound,
    PageLetter075Inch,
    PageLetter075InchBound,
    PageLetterHalfInch,
    PageLetterHalfInchBound,
    PageIpadMiniPortrait,
    PageIpadMiniLandscape,
    PageIpad11Portrait,
    PageIpad11Landscape,
    PageIpadPro11Portrait,
    PageIpadPro11Landscape,
    PageIpadAir13Portrait,
    PageIpadAir13Landscape,
    PageIpadPro13Portrait,
    PageIpadPro13Landscape,
    PageTablet97Portrait,
    PageTablet97Landscape,
    PageTablet101Portrait,
    PageTablet101Landscape,
    PageTablet102Portrait,
    PageTablet102Landscape,
    PageTablet105Portrait,
    PageTablet105Landscape,
    PageTablet11Portrait,
    PageTablet11Landscape,
)
