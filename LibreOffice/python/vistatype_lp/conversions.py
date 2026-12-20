# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""Large-print document conversion and cleanup operations for Writer.

All public functions accept a Writer document (or, where stated, a selection).
They are intentionally independent of menus and dialogs so they can be tested
and wired to UI entry points later. Destructive transformations are explicit.
"""
from __future__ import annotations

import re
from typing import Any, Callable


LP_STYLE_NAMES = {
    "Box Black", "Box Blue", "Box Orange", "Box Red", "Box Violet", "Box White",
    "Words Aqua", "Words Black", "Words Blue", "Words Green", "Words Pink",
    "Words Tan", "Words Yellow", "Para Aqua", "Para Black", "Para Blue",
    "Para Green", "Para Tan", "Para Yellow", "Print Pg Num",
    "Words Black Inverted", "Para Black Inverted", "Prodnote",
}


def _text(doc: Any) -> Any:
    return doc.getText()


def _cursor(doc: Any) -> Any:
    c = _text(doc).createTextCursor()
    c.gotoStart(False)
    c.gotoEnd(True)
    return c


def _replace_all(doc: Any, pattern: str, replacement: str,
                 regex: bool = False, case_sensitive: bool = True) -> int:
    """Replace text through Writer's find/replace service; return replacement count."""
    descriptor = doc.createReplaceDescriptor()
    descriptor.setSearchString(pattern)
    descriptor.setReplaceString(replacement)
    descriptor.SearchRegularExpression = bool(regex)
    descriptor.SearchCaseSensitive = bool(case_sensitive)
    descriptor.SearchWords = False
    return int(doc.replaceAll(descriptor))


def clean_toc_text(doc: Any) -> dict[str, int]:
    """Apply the text-normalization stage of the large-print TOC cleanup.

    This ports the content cleanup rules, not Word's temporary-document,
    selection, bold-map, or style-transfer workflow. Page-number paragraphs
    are intentionally excluded from global NBSP replacement when their
    paragraph style can be identified.
    """
    counts: dict[str, int] = {}
    literal_rules = (
        ("\u2666", ""),       # diamond marker
        ("*", ""),
        ("\u2026", ""),       # ellipsis
        ("\u00ad", ""),       # soft hyphen
        ("\u200b", ""),       # zero-width space
        ("\u200c", ""),       # zero-width non-joiner
        ("\u200d", ""),       # zero-width joiner
        ("\u2013", "-"),      # en dash
        ("\u2014", "-"),      # em dash
        ("\u00b7", ""),       # middle dot
        ("\ufb01", "fi"),     # fi ligature
        ("\ufb02", "fl"),     # fl ligature
    )
    total = 0
    for source, target in literal_rules:
        total += _replace_all(doc, source, target, regex=False)
    counts["special_characters"] = total
    counts["tabs"] = _replace_all(doc, "\t+", " ", regex=True)
    counts["multiple_spaces"] = _replace_all(doc, " {2,}", " ", regex=True)
    counts["space_after_paragraph"] = _replace_all(doc, "^ +", "", regex=True)
    counts["space_before_paragraph"] = _replace_all(doc, " +$", "", regex=True)
    counts["bullet_markers"] = _replace_all(
        doc, "[\u2022\u2023\u25aa\u25e6\u25cf\u25cb\uf0b7]", "",
        regex=True)
    # NBSP is replaced paragraph-by-paragraph to preserve page-number styling.
    nb_count = 0
    enum = doc.getText().createEnumeration()
    paragraphs = []
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    for paragraph in paragraphs:
        try:
            if paragraph.getPropertyValue("ParaStyleName") == "Print Pg Num":
                continue
            value = paragraph.getString()
            occurrences = value.count("\u00a0")
            if occurrences:
                paragraph.setString(value.replace("\u00a0", " "))
                nb_count += occurrences
        except Exception:
            continue
    counts["nonbreaking_spaces"] = nb_count
    return counts


_TOC_TRAILING_NUMBER = re.compile(
    r" (?P<number>(?:[A-Za-z]?\d+|"
    r"(?=[MDCLXVI])M{0,4}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})"
    r"(?:IX|IV|V?I{0,3})))(?:[\r\n]{1,2})?$",
    re.IGNORECASE,
)


def find_toc_page_number(text: str) -> tuple[int, int] | None:
    """Return the start/end offsets of a trailing TOC page-number token."""
    match = _TOC_TRAILING_NUMBER.search(text)
    return (match.start("number"), match.end("number")) if match else None


def normalize_print_page_number_text(value: str) -> str:
    """Return legacy-compatible reference-page text with a leading NBSP and tabbed pn."""
    if "pn" not in value:
        return "\u00a0" + value
    index = value.find("pn")
    return "\u00a0" + value[:index] + "\tpn" + value[index + 2:]


def format_print_page_number_paragraphs(doc: Any,
                                        style_name: str = "Print Pg Num") -> int:
    """Apply the legacy reference-page marker layout to styled paragraphs.

    Inserts a leading NBSP and replaces the first ``pn`` marker with a tab
    followed by ``pn``. Other paragraph content is retained.
    """
    text = doc.getText()
    enum = text.createEnumeration()
    paragraphs = []
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    changed = 0
    for paragraph in paragraphs:
        try:
            if paragraph.getPropertyValue("ParaStyleName") != style_name:
                continue
            value = paragraph.getString()
            start_cursor = text.createTextCursorByRange(paragraph.getStart())
            start_cursor.collapseToStart()
            text.insertString(start_cursor, "\u00a0", False)
            marker_index = value.find("pn")
            if marker_index >= 0:
                marker_cursor = text.createTextCursorByRange(paragraph.getStart())
                marker_cursor.goRight(marker_index + 1, False)
                marker_cursor.goRight(2, True)
                marker_cursor.setString("\tpn")
            changed += 1
        except Exception:
            continue
    return changed

def format_toc_page_numbers(doc: Any, toc_style: str = "TOC 1") -> int:
    """Tab-align trailing page numbers and apply the TOC paragraph style.

    Only paragraphs with a recognized trailing page-number token are changed.
    Paragraphs beginning with $pg and Print Pg Num paragraphs are skipped.
    """
    text = doc.getText()
    enum = text.createEnumeration()
    paragraphs = []
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    changed = 0
    for paragraph in paragraphs:
        value = paragraph.getString()
        try:
            if value.startswith("$pg") or paragraph.getPropertyValue("ParaStyleName") == "Print Pg Num":
                continue
        except Exception:
            if value.startswith("$pg"):
                continue
        number_span = find_toc_page_number(value)
        if number_span is None:
            continue
        number_start, number_end = number_span
        start = number_start - 1
        try:
            tab_cursor = text.createTextCursorByRange(paragraph.getStart())
            tab_cursor.goRight(start, False)
            tab_cursor.goRight(1, True)
            tab_cursor.setString("\t")
            number_cursor = text.createTextCursorByRange(paragraph.getStart())
            number_cursor.goRight(number_start, False)
            number_cursor.goRight(number_end - number_start, True)
            number_cursor.setPropertyValue("CharWeight", 100.0)
            paragraph.setPropertyValue("ParaStyleName", toc_style)
            changed += 1
        except Exception:
            continue
    return changed


def collapse_repeated_underscores(doc: Any) -> int:
    """Collapse every run of two or more underscores to one underscore.

    The legacy routine is selection-scoped in Word; this Writer adapter applies
    the same text rule to the full document. It does not restrict matches to
    underlined runs because the VBA routine clears formatting before searching.
    """
    return _replace_all(doc, r"_{2,}", "_", regex=True)


def remove_multiple_spaces(doc: Any) -> int:
    """Collapse runs of ordinary spaces, preserving tabs and paragraph boundaries."""
    return _replace_all(doc, " {2,}", " ", regex=True)



def replace_underlined_tabs_with_underscores(doc: Any) -> int:
    """Replace tab characters in underlined text portions with underlined underscores.

    This ports the ABBYY cleanup operation without changing ordinary tabs or
    paragraph-level tab stops. Runs are collected before mutation because
    replacing a run can invalidate its enumeration cursor.
    """
    changed = 0
    paragraphs = []
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    for paragraph in paragraphs:
        try:
            portions = paragraph.createEnumeration()
        except Exception:
            continue
        runs = []
        while portions.hasMoreElements():
            run = portions.nextElement()
            try:
                value = run.getString()
                underline = run.getPropertyValue("CharUnderline")
                if "\t" in value and underline not in (0, None):
                    runs.append((run, value))
            except Exception:
                continue
        for run, value in runs:
            try:
                replacement = value.replace("\t", "_")
                if replacement != value:
                    run.setString(replacement)
                    changed += value.count("\t")
            except Exception:
                continue
    return changed




def set_paragraph_keep_with_next(paragraph: Any, enabled: bool) -> bool:
    """Set Writer's KeepWithNext flag on one paragraph."""
    paragraph.setPropertyValue("ParaKeepWithNext", bool(enabled))
    return bool(paragraph.getPropertyValue("ParaKeepWithNext"))


def toggle_paragraph_keep_with_next(paragraph: Any) -> bool:
    """Toggle KeepWithNext and return its new value."""
    current = bool(paragraph.getPropertyValue("ParaKeepWithNext"))
    return set_paragraph_keep_with_next(paragraph, not current)


def toggle_paragraph_space_after(paragraph: Any,
                                 normal_space_after: int) -> bool:
    """Toggle paragraph glue behavior used by the legacy Remove Space After command.

    Writer spacing values are in 1/100 mm. When current spacing is positive,
    set it to zero and keep the paragraph with the next one. Otherwise restore
    the supplied Normal-style spacing and clear KeepWithNext. Returns True
    when spacing was removed, False when it was restored.
    """
    current = int(paragraph.getPropertyValue("ParaBottomMargin"))
    if current > 0:
        paragraph.setPropertyValue("ParaBottomMargin", 0)
        paragraph.setPropertyValue("ParaKeepWithNext", True)
        return True
    paragraph.setPropertyValue("ParaBottomMargin", int(normal_space_after))
    paragraph.setPropertyValue("ParaKeepWithNext", False)
    return False




def is_blank_paragraph_mark_text(value: str) -> bool:
    """Match the legacy VBA blank-paragraph test: remove CR and trim spaces only."""
    return value.replace("\r", "").strip(" ") == ""


def collapse_multiple_blank_paragraphs(paragraphs: Any) -> tuple[list[str], int]:
    """Collapse each consecutive run of 2+ blank paragraphs to one.

    A paragraph containing tabs or NBSPs is intentionally not considered blank,
    matching the legacy VBA Lp_IsBlankParaMark routine.
    """
    result: list[str] = []
    removed = 0
    previous_was_blank = False
    for value in paragraphs:
        blank = is_blank_paragraph_mark_text(value)
        if blank and previous_was_blank:
            removed += 1
            continue
        result.append(value)
        previous_was_blank = blank
    return result, removed


def remove_tabs_before_after_paragraph_marks(doc: Any) -> int:
    count = _replace_all(doc, "\t+$", "", regex=True)
    count += _replace_all(doc, "^\t+", "", regex=True)
    return count


def replace_tabs_with_single_space(doc: Any) -> int:
    return _replace_all(doc, "\t+", " ", regex=True)


def replace_manual_line_breaks(doc: Any, replacement: str = " ") -> int:
    """Replace soft line breaks with a space (or caller-supplied separator)."""
    return _replace_all(doc, "\n", replacement, regex=True)


def delete_zero_width_spaces(doc: Any) -> int:
    return _replace_all(doc, "\u200b", "", regex=False)


def replace_nonbreaking_spaces(doc: Any) -> int:
    """Replace NBSPs with ordinary spaces; does not alter table structure."""
    return _replace_all(doc, "\u00a0", " ", regex=False)


def convert_hyperlinks_to_text(doc: Any) -> int:
    """Replace external link labels with addresses; preserve internal link labels.

    This follows the legacy Word routine: internal links are unlinked without
    changing their displayed text, external links display their address, and
    the mailto: scheme is removed from the resulting document text.
    """
    changed = 0
    enum = doc.getTextFields().createEnumeration()
    fields = []
    while enum.hasMoreElements():
        field = enum.nextElement()
        try:
            if field.supportsService("com.sun.star.text.TextField.URL"):
                fields.append(field)
        except Exception:
            continue
    for field in fields:
        try:
            anchor = field.getAnchor()
            info = field.getPropertySetInfo()
            # SubURL distinguishes an internal document target. Fail closed if
            # this Writer URL field does not expose the property.
            if not info.hasPropertyByName("SubURL"):
                continue
            sub_url = field.getPropertyValue("SubURL")
            replacement = anchor.getString() if sub_url else field.getPropertyValue("URL")
            anchor.setString(replacement)
            changed += 1
        except Exception:
            continue
    # The legacy macro performs this as a document-wide, case-insensitive replace.
    _replace_all(doc, "mailto:", "", regex=False, case_sensitive=False)
    return changed


def strip_mailto_prefix(value: str) -> str:
    """Remove a leading mailto: scheme from a displayed email address."""
    return re.sub(r"^mailto:", "", value, count=1, flags=re.IGNORECASE)


def convert_hyperlinks_to_addresses(doc: Any) -> int:
    """Replace URL field labels with their target address when the target is exposed."""
    changed = 0
    enum = doc.getTextFields().createEnumeration()
    fields = []
    while enum.hasMoreElements():
        field = enum.nextElement()
        try:
            if field.supportsService("com.sun.star.text.TextField.URL"):
                fields.append(field)
        except Exception:
            continue
    for field in fields:
        try:
            target = strip_mailto_prefix(field.getPropertyValue("URL"))
            anchor = field.getAnchor()
            anchor.setString(target)
            changed += 1
        except Exception:
            continue
    return changed


def remove_hyperlink_formatting(doc: Any) -> int:
    """Remove underline and hyperlink color from hyperlink character styles."""
    styles = doc.getStyleFamilies().getByName("CharacterStyles")
    changed = 0
    for name in ("Internet link", "Visited Internet Link"):
        if styles.hasByName(name):
            style = styles.getByName(name)
            try:
                style.setPropertyValue("CharUnderline", 0)
                style.setPropertyValue("CharColor", -1)
                changed += 1
            except Exception:
                pass
    return changed


def convert_small_caps_to_uppercase(doc: Any) -> int:
    """Convert small-cap runs to literal uppercase text and clear small-cap mapping.

    Word's legacy replacement disables SmallCaps and enables AllCaps. Writer
    stores this as a character CaseMap property, so changing only the text
    leaves the source small-caps formatting active and is not equivalent.
    """
    changed = 0
    enum = doc.getText().createEnumeration()
    paragraphs = []
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    for para in paragraphs:
        try:
            portions = para.createEnumeration()
        except Exception:
            continue
        runs = []
        while portions.hasMoreElements():
            run = portions.nextElement()
            try:
                if run.CharCaseMap ==  small_caps_case_map():
                    runs.append(run)
            except Exception:
                continue
        for run in runs:
            old = run.getString()
            new = old.upper()
            if old != new:
                run.setString(new)
            try:
                run.CharCaseMap = no_case_map()
            except Exception:
                try:
                    run.setPropertyValue("CharCaseMap", no_case_map())
                except Exception:
                    continue
            if old != new:
                changed += 1
    return changed


def small_caps_case_map() -> Any:
    import uno
    return uno.Enum("com.sun.star.style.CaseMap", "SMALLCAPS")


def no_case_map() -> Any:
    import uno
    return uno.Enum("com.sun.star.style.CaseMap", "NONE")


def fix_paragraph_spacing(doc: Any, space_after_pt: float | None = None,
                          space_before_pt: float | None = None) -> int:
    """Set paragraph spacing across the body, excluding empty paragraphs."""
    changed = 0
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        para = enum.nextElement()
        if not hasattr(para, "ParaBottomMargin"):
            continue
        if not para.getString().strip():
            continue
        if space_after_pt is not None:
            para.ParaBottomMargin = round(float(space_after_pt) * 100)
        if space_before_pt is not None:
            para.ParaTopMargin = round(float(space_before_pt) * 100)
        changed += 1
    return changed


def normalize_paragraph_styles(doc: Any, base_font_size: float = 18,
                               font_name: str = "Liberation Sans") -> dict[str, int]:
    """Normalize common imported body styles to Writer's default paragraph style.

    Only paragraph styles with the listed legacy names are reassigned. Headings,
    lists, tables, character styles and custom VistaType styles are preserved.
    """
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    aliases = (
        "Body Text", "Body Text 2", "Body Text 3",
        "Body Text First Indent", "Body Text First Indent 2",
        "Body Text Indent", "Body Text Indent 2", "Body Text Indent 3",
        "Normal (Web)", "Plain Text", "HTML Address",
        "Normal Indent", "Normal Indent 2",
    )
    reassigned = 0
    for name in aliases:
        if not styles.hasByName(name):
            continue
        source = styles.getByName(name)
        try:
            source_name = source.Name
            search = doc.createSearchDescriptor()
            search.SearchString = ""
            search.SearchStyles = True
            search.SearchStyleFamily = "ParagraphStyles"
            search.SearchStyle = source
            found = doc.findFirst(search)
            while found:
                found.ParaStyleName = "Default Paragraph Style"
                reassigned += 1
                found = doc.findNext(found.End, search)
        except Exception:
            # Preserve a style if Writer cannot safely enumerate its usage.
            continue
    default = styles.getByName("Default Paragraph Style")
    default.CharHeight = float(base_font_size)
    default.CharFontName = font_name
    return {"paragraphs_reassigned": reassigned}


def remove_unused_custom_styles(doc: Any, keep: set[str] | None = None) -> int:
    """Delete unused non-built-in paragraph/character styles; never delete used styles."""
    keep_names = set(LP_STYLE_NAMES)
    if keep:
        keep_names.update(keep)
    families = doc.getStyleFamilies()
    deleted = 0
    for family_name in ("ParagraphStyles", "CharacterStyles"):
        family = families.getByName(family_name)
        names = list(family.getElementNames())
        for name in names:
            if name in keep_names or name == "Default Paragraph Style":
                continue
            try:
                style = family.getByName(name)
                # Never delete built-in or document-used styles.
                if not bool(getattr(style, "IsUserDefined", False)):
                    continue
                if name in _used_style_names(doc):
                    continue
                family.removeByName(name)
                deleted += 1
            except Exception:
                continue
    return deleted


def _used_style_names(doc: Any) -> set[str]:
    used: set[str] = set()
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        obj = enum.nextElement()
        try:
            used.add(obj.ParaStyleName)
        except Exception:
            pass
        try:
            portions = obj.createEnumeration()
            while portions.hasMoreElements():
                portion = portions.nextElement()
                try:
                    used.add(portion.CharStyleName)
                except Exception:
                    pass
        except Exception:
            pass
    return used


def set_large_print_styles(doc: Any, base_font_size: float = 18,
                           font_name: str = "Liberation Sans",
                           line_spacing_percent: int = 120,
                           paragraph_spacing_pt: float | None = None) -> dict[str, int]:
    """Set core paragraph and heading styles for a large-print document."""
    if not 12 <= float(base_font_size) <= 72:
        raise ValueError("Base font size must be between 12 and 72 points.")
    if not 100 <= int(line_spacing_percent) <= 200:
        raise ValueError("Line spacing must be between 100 and 200 percent.")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    changed = 0
    names = ("Default Paragraph Style", "Text Body", "List", "List 1")
    for name in names:
        if not styles.hasByName(name):
            continue
        style = styles.getByName(name)
        style.CharFontName = font_name
        style.CharHeight = float(base_font_size)
        if paragraph_spacing_pt is not None:
            style.ParaBottomMargin = round(float(paragraph_spacing_pt) * 100)
        changed += 1
    for name, factor in (("Heading 1", 1.45), ("Heading 2", 1.25), ("Heading 3", 1.12),
                         ("Heading 4", 1.05), ("Heading 5", 1.0)):
        if styles.hasByName(name):
            style = styles.getByName(name)
            style.CharFontName = font_name
            style.CharHeight = min(72, round(float(base_font_size) * factor, 1))
            changed += 1
    return {"styles_updated": changed}


def table_border_width_hmm(base_font_size: float) -> int:
    """Return the legacy VistaType table-border tier in 1/100 mm.

    Word's 2.25, 3, 4.5, and 6 pt tiers are converted using
    1 pt = 25.4 / 72 mm. The 14–42 pt bands match the legacy tiers; sizes below 14 pt use the 0.5 pt fallback in the broader style-normalization macro.
    """
    size = float(base_font_size)
    if size < 14:
        points = 0.5
    elif size < 22:
        points = 2.25
    elif size < 30:
        points = 3.0
    elif size < 38:
        points = 4.5
    else:
        points = 6.0
    return round(points * 2540 / 72)


def legacy_box_paragraph_border_spec(base_font_size: float) -> dict[str, Any]:
    """Describe the legacy box paragraph border geometry in Writer units.

    This is a pure specification, not a UNO style mutator. Distances are
    converted from Word's point values; line width uses the shared legacy tier.
    """
    return {
        "sides": ("Top", "Bottom", "Left", "Right"),
        "line_style": "single",
        "line_width_hmm": table_border_width_hmm(base_font_size),
        "distance_top_hmm": round(2 * 2540 / 72),
        "distance_bottom_hmm": round(4 * 2540 / 72),
        "distance_left_hmm": round(4 * 2540 / 72),
        "distance_right_hmm": round(4 * 2540 / 72),
    }


def legacy_print_page_border_spec(base_font_size: float) -> dict[str, Any]:
    """Describe the legacy Print Pg Num top/bottom-only border treatment."""
    return {
        "enabled_sides": ("Top", "Bottom"),
        "disabled_sides": ("Left", "Right"),
        "line_style": "single",
        "line_width_hmm": table_border_width_hmm(base_font_size),
    }


def set_table_border_weights(doc: Any, base_font_size: float = 18) -> int:
    """Set table borders using the legacy VistaType base-font-size tiers.

    Widths are expressed in UNO's 1/100 mm units. This updates the six
    perimeter/inside lines exposed by TableBorder; diagonal-border and shadow
    parity remains runtime-dependent and is not claimed here.
    """
    width = table_border_width_hmm(base_font_size)
    changed = 0
    tables = doc.getTextTables()
    for name in tables.getElementNames():
        table = tables.getByName(name)
        try:
            borders = table.TableBorder
            line = _border_line(width)
            borders.TopLine = line
            borders.BottomLine = line
            borders.LeftLine = line
            borders.RightLine = line
            borders.HorizontalLine = line
            borders.VerticalLine = line
            borders.IsTopLineValid = True
            borders.IsBottomLineValid = True
            borders.IsLeftLineValid = True
            borders.IsRightLineValid = True
            borders.IsHorizontalLineValid = True
            borders.IsVerticalLineValid = True
            table.TableBorder = borders
            changed += 1
        except Exception:
            continue
    return changed


def _border_line(width: int) -> Any:
    import uno
    line = uno.createUnoStruct("com.sun.star.table.BorderLine2")
    line.LineWidth = width
    line.Color = 0x000000
    line.LineStyle = 0
    return line


def resize_images_to_page(doc: Any, max_width_in: float = 6.9,
                          max_height_in: float = 9.5) -> int:
    """Scale graphic objects down to fit the supplied bounds; never enlarge them."""
    max_w = round(float(max_width_in) * 2540)
    max_h = round(float(max_height_in) * 2540)
    changed = 0
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        obj = enum.nextElement()
        try:
            if not obj.supportsService("com.sun.star.text.TextGraphicObject"):
                continue
            width, height = obj.Width, obj.Height
            if width <= 0 or height <= 0:
                continue
            scale = min(1.0, max_w / width, max_h / height)
            if scale < 1:
                obj.Width = round(width * scale)
                obj.Height = round(height * scale)
                changed += 1
        except Exception:
            continue
    return changed


def page_style_content_area_hmm(page_style: Any) -> tuple[int, int]:
    """Return usable page width and height in Writer 1/100 mm units.

    The calculation uses the page style's physical dimensions and four margins.
    Gutter, mirrored-margin semantics, headers/footers, and section-specific
    exceptions are intentionally not inferred.
    """
    width = int(page_style.getPropertyValue("Width"))
    height = int(page_style.getPropertyValue("Height"))
    left = int(page_style.getPropertyValue("LeftMargin"))
    right = int(page_style.getPropertyValue("RightMargin"))
    top = int(page_style.getPropertyValue("TopMargin"))
    bottom = int(page_style.getPropertyValue("BottomMargin"))
    usable_width = width - left - right
    usable_height = height - top - bottom
    if min(width, height, usable_width, usable_height) <= 0:
        raise ValueError("Page style dimensions and margins leave no usable content area.")
    return usable_width, usable_height


def resize_images_to_page_style(doc: Any, page_style_name: str) -> int:
    """Reduce body-text graphics to fit one explicitly named Writer page style.

    Graphics are scaled proportionally and never enlarged. The caller must
    choose the page style; this function does not infer a graphic's page style
    from its anchor. Enumeration is limited to the document's main text and
    does not establish coverage of headers, footers, frames, or text boxes.
    """
    if not page_style_name:
        raise ValueError("page_style_name is required to avoid ambiguous layout inference.")
    styles = doc.getStyleFamilies().getByName("PageStyles")
    if not styles.hasByName(page_style_name):
        raise KeyError("Unknown Writer page style: " + str(page_style_name))
    max_width, max_height = page_style_content_area_hmm(styles.getByName(page_style_name))
    changed = 0
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        obj = enum.nextElement()
        try:
            if not obj.supportsService("com.sun.star.text.TextGraphicObject"):
                continue
            width, height = int(obj.Width), int(obj.Height)
            if width <= 0 or height <= 0:
                continue
            scale = min(1.0, max_width / width, max_height / height)
            if scale < 1:
                obj.Width = round(width * scale)
                obj.Height = round(height * scale)
                changed += 1
        except Exception:
            continue
    return changed


def set_images_inline(doc: Any) -> int:
    """Set anchored Writer graphics to as-character anchoring."""
    changed = 0
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        obj = enum.nextElement()
        try:
            if obj.supportsService("com.sun.star.text.TextGraphicObject"):
                import uno
                obj.AnchorType = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
                obj.SizeProtect = True
                changed += 1
        except Exception:
            continue
    return changed


def convert_horizontal_lists_to_vertical(doc: Any) -> int:
    """Convert one-row, unmerged tables to paragraphs in-place.

    Cell contents are retained as plain text. Tables with more than one row,
    merged cells, or nested/complex content are skipped.
    """
    changed = 0
    tables = doc.getTextTables()
    for name in list(tables.getElementNames()):
        try:
            table = tables.getByName(name)
            rows = int(table.Rows.getCount())
            cols = int(table.Columns.getCount())
            if rows != 1 or cols < 2 or len(table.getCellNames()) != cols:
                continue
            values = [_cell_text(table.getCellByPosition(i, 0)).strip()
                      for i in range(cols)]
            values = [value for value in values if value]
            if not values:
                continue
            anchor = table.getAnchor()
            text = anchor.getText()
            cursor = text.createTextCursorByRange(anchor.getStart())
            cursor.gotoRange(anchor.getEnd(), True)
            cursor.setString("\n".join(values))
            changed += 1
        except Exception:
            continue
    return changed


def fill_empty_cells_in_table(doc: Any, table: Any, replacement: str = "—") -> int:
    """Fill empty cells in one selected Writer table."""
    return fill_empty_table_cells(table, replacement)


def reflow_table_cells(values: Sequence[Any], requested_columns: int,
                      empty_value: Any = "") -> list[list[Any]]:
    """Arrange cell values in row-major order across a new column count.

    Models the cell ordering used by the legacy pseudo-column conversion;
    it does not copy Writer formatting or embedded objects.
    """
    if isinstance(requested_columns, bool) or not isinstance(requested_columns, int):
        raise ValueError("requested_columns must be a positive integer.")
    if requested_columns <= 0:
        raise ValueError("requested_columns must be a positive integer.")
    items = list(values)
    if not items:
        return []
    rows = (len(items) + requested_columns - 1) // requested_columns
    padded = items + [empty_value] * (rows * requested_columns - len(items))
    return [padded[index:index + requested_columns]
            for index in range(0, len(padded), requested_columns)]


def convert_table_to_accessible_list(doc: Any, table: Any,
                                     separator: str = " — ") -> int:
    """Replace a simple table with one paragraph per nonempty source row.

    Args:
        doc: Writer document containing ``table``.
        table: Rectangular, unmerged Writer table.
        separator: One of the explicitly supported cell separators.

    Returns:
        Number of paragraphs inserted (zero when every row is empty).

    Raises:
        ValueError: For unsupported separators or merged/irregular tables.

    Limitations:
        Cell text only. Empty cells are omitted from each row; rich formatting,
        images, nested tables, and cell-level paragraph structure are not kept.
    """
    if separator not in (" — ", "; ", " | "):
        raise ValueError("Unsupported cell separator.")
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    if rows < 1 or cols < 1 or len(table.getCellNames()) != rows * cols:
        raise ValueError("Merged or irregular tables cannot be converted.")
    values = []
    for row in range(rows):
        parts = [_cell_text(table.getCellByPosition(col, row)).strip()
                 for col in range(cols)]
        parts = [part for part in parts if part]
        if parts:
            values.append(separator.join(parts))
    if not values:
        return 0
    anchor = table.getAnchor()
    text = anchor.getText()
    cursor = text.createTextCursorByRange(anchor.getStart())
    cursor.gotoRange(anchor.getEnd(), True)
    cursor.setString("\n".join(values))
    return len(values)


def set_table_header_row(table: Any, row_index: int = 0,
                         repeat_header: bool = True) -> bool:
    """Set Writer's repeating-header configuration for a table.

    Args:
        table: Writer TextTable-like UNO object.
        row_index: Row index to validate. Repeating headers currently require 0.
        repeat_header: Enable or disable the first-row header setting.

    Returns:
        True after the UNO properties have been assigned.

    Raises:
        ValueError: If row_index is out of range or a non-first repeating row
            is requested.

    Runtime note:
        RepeatHeadline and HeaderRowCount property semantics still require
        integration testing against supported LibreOffice versions.
    """
    rows = int(table.Rows.getCount())
    if row_index < 0 or row_index >= rows:
        raise ValueError("row_index is outside the table.")
    if row_index != 0 and repeat_header:
        raise ValueError("Writer repeating headers must begin at the first row.")
    table.RepeatHeadline = bool(repeat_header)
    table.HeaderRowCount = 1 if repeat_header else 0
    return True




def abbyy_style_replacement(style_name: str) -> str | None:
    """Map known ABBYY FineReader paragraph styles to standard Writer styles."""
    name = str(style_name).strip()
    heading = re.fullmatch(r"Heading #(\d+)", name, flags=re.IGNORECASE)
    if heading:
        level = int(heading.group(1))
        if 1 <= level <= 9:
            return "Heading " + str(min(level, 5))
    body = re.fullmatch(r"Body text \(([1-9])\)", name, flags=re.IGNORECASE)
    if body or name.casefold() == "other":
        return "Normal"
    return None


def fix_abbyy_text_and_headers(doc: Any) -> int:
    """Normalize ABBYY paragraph styles using the legacy VistaType mapping.

    Only paragraph styles are changed. Direct character formatting is retained;
    this matches the legacy macro's active behavior, which does not reset fonts.
    """
    enum = doc.getText().createEnumeration()
    changed = 0
    while enum.hasMoreElements():
        paragraph = enum.nextElement()
        try:
            current = paragraph.getPropertyValue("ParaStyleName")
            replacement = abbyy_style_replacement(current)
            if replacement and replacement != current:
                paragraph.setPropertyValue("ParaStyleName", replacement)
                changed += 1
        except Exception:
            continue
    return changed


def remove_headers_and_footers(doc: Any) -> int:
    """Disable headers and footers on all page styles."""
    changed = 0
    pages = doc.getStyleFamilies().getByName("PageStyles")
    for name in pages.getElementNames():
        style = pages.getByName(name)
        for prop in ("HeaderIsOn", "FooterIsOn"):
            try:
                if style.getPropertyValue(prop):
                    style.setPropertyValue(prop, False)
                    changed += 1
            except Exception:
                pass
    return changed


def remove_empty_paragraphs(doc: Any, preserve_multiple: bool = False) -> int:
    """Remove empty paragraphs using Writer's native regular-expression engine.

    When preserve_multiple is true this operation is intentionally a no-op:
    retaining one blank paragraph between blocks requires layout-aware handling.
    """
    if preserve_multiple:
        return 0
    return _replace_all(doc, "^$", "", regex=True)


def remove_spaces_before_punctuation(doc: Any) -> int:
    """Remove whitespace immediately before common punctuation marks."""
    count = 0
    for mark in (",", ".", ";", ":", "!", "?", ")", "]", "}"):
        count += _replace_all(doc, r" +" + re.escape(mark), mark, regex=True)
    return count




def normalize_legacy_hyphen_text(value: str) -> str:
    """Apply the legacy hyphen cleanup to text without changing paragraph breaks."""
    value = value.replace("\u00ad", "")
    value = re.sub(r" *-{2,} *", "-", value)
    return re.sub(r" *- *", "-", value)


def normalize_legacy_dash_text(value: str, dash: str) -> str:
    """Collapse repeated legacy dash glyphs and remove surrounding ASCII spaces."""
    if dash not in ("–", "—"):
        raise ValueError("dash must be an en dash or em dash")
    value = re.sub(r"(?: *" + re.escape(dash) + r" *){2,}", dash, value)
    return re.sub(r" *" + re.escape(dash) + r" *", dash, value)


def normalize_legacy_hyphens(doc: Any) -> int:
    """Apply the original Word macro's no-space hyphen cleanup in Writer.

    Soft hyphens are removed first, then repeated hyphens and ASCII spaces
    around hyphens are normalized. This is distinct from the accessibility
    spacing normalizer below.
    """
    count = _replace_all(doc, "\u00ad", "", regex=False)
    count += _replace_all(doc, r" *-{2,} *", "-", regex=True)
    return count + _replace_all(doc, r" *- *", "-", regex=True)


def normalize_legacy_dashes(doc: Any, dash: str) -> int:
    """Apply the legacy no-space rule to en or em dashes in Writer."""
    if dash not in ("–", "—"):
        raise ValueError("dash must be an en dash or em dash")
    count = _replace_all(doc, r" *" + dash + r"{2,} *", dash, regex=True)
    return count + _replace_all(doc, r" *" + dash + r" *", dash, regex=True)


def normalize_dash_spacing(doc: Any) -> int:
    """Normalize spaces around en/em dashes while retaining the dash character."""
    count = 0
    for dash in ("–", "—"):
        count += _replace_all(doc, r" *" + dash + r" *", " " + dash + " ", regex=True)
    return count


def normalize_hyphen_spacing(doc: Any) -> int:
    """Remove spaces around intra-word hyphens and collapse repeated hyphens."""
    count = _replace_all(doc, r" *- *", "-", regex=True)
    count += _replace_all(doc, r"-{2,}", "-", regex=True)
    return count


def remove_tab_space_combinations(doc: Any) -> int:
    """Remove adjacent runs of tabs and ordinary spaces in either order.

    The legacy Word wildcard macro deletes both space+tab and tab+space
    combinations rather than replacing them with a space.
    """
    count = _replace_all(doc, r" +\t+", "", regex=True)
    count += _replace_all(doc, r"\t+ +", "", regex=True)
    return count


def delete_square_bullet_characters(doc: Any) -> int:
    count = 0
    for char in ("▪", "▫", "■", "□", "◾", "◽", "\uf0b7"):
        count += _replace_all(doc, char, "", regex=False)
    return count


def replace_compact_fractions(doc: Any) -> int:
    """Expand common Unicode fraction glyphs into readable numerator/denominator text."""
    fractions = {
        "½": "1/2", "⅓": "1/3", "⅔": "2/3", "¼": "1/4", "¾": "3/4",
        "⅕": "1/5", "⅖": "2/5", "⅗": "3/5", "⅘": "4/5",
        "⅙": "1/6", "⅚": "5/6", "⅛": "1/8", "⅜": "3/8",
        "⅝": "5/8", "⅞": "7/8", "⅐": "1/7", "⅑": "1/9",
        "⅒": "1/10",
    }
    count = 0
    for glyph, value in fractions.items():
        count += _replace_all(doc, glyph, value, regex=False)
    return count


def convert_superscript_ordinals_to_text(doc: Any) -> int:
    """Normalize common ordinal suffix runs while preserving their text."""
    changed = 0
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        para = enum.nextElement()
        try:
            portions = para.createEnumeration()
        except Exception:
            continue
        runs = []
        while portions.hasMoreElements():
            run = portions.nextElement()
            try:
                if int(run.CharEscapement) > 0 and run.getString().lower() in ("st", "nd", "rd", "th"):
                    runs.append(run)
            except Exception:
                continue
        for run in runs:
            try:
                run.CharEscapement = 0
                changed += 1
            except Exception:
                continue
    return changed


def cleanup_text_artifacts(doc: Any) -> dict[str, int]:
    """Run safe, common OCR/import cleanup operations."""
    return {
        "square_bullets": delete_square_bullet_characters(doc),
        "punctuation_spacing": remove_spaces_before_punctuation(doc),
        "hyphen_spacing": normalize_hyphen_spacing(doc),
        "dash_spacing": normalize_dash_spacing(doc),
        "tab_space_combinations": remove_tab_space_combinations(doc),
        "fractions_expanded": replace_compact_fractions(doc),
        "tabs_trimmed": remove_tabs_before_after_paragraph_marks(doc),
        "tabs_replaced": replace_tabs_with_single_space(doc),
        "multiple_spaces": remove_multiple_spaces(doc),
        "zero_width_spaces": delete_zero_width_spaces(doc),
        "nonbreaking_spaces": replace_nonbreaking_spaces(doc),
    }


def run_large_print_conversion(doc: Any, base_font_size: float = 18,
                               page_preset: str = "letter",
                               font_name: str = "Liberation Sans",
                               line_spacing_percent: int = 120,
                               paragraph_spacing_pt: float | None = None,
                               clean_text: bool = True,
                               resize_graphics: bool = True,
                               inline_graphics: bool = False,
                               adjust_table_borders: bool = True) -> dict[str, Any]:
    """Apply the supported large-print conversion pipeline.

    The pipeline does not delete headers/footers, convert tables, flatten lists,
    remove styles, or rewrite hyperlinks automatically. Those operations can
    destroy semantic structure and remain individually callable.
    """
    from .large_print import apply_large_print
    result: dict[str, Any] = {"layout": apply_large_print(
        doc, font_size=base_font_size, page_preset=page_preset,
        font_name=font_name, line_spacing_percent=line_spacing_percent,
        paragraph_spacing_pt=paragraph_spacing_pt)}
    result["styles"] = set_large_print_styles(doc, base_font_size, font_name,
                                               line_spacing_percent, paragraph_spacing_pt)
    if clean_text:
        result["cleanup"] = cleanup_text_artifacts(doc)
    if adjust_table_borders:
        result["tables_bordered"] = set_table_border_weights(doc, base_font_size)
    if resize_graphics:
        result["graphics_resized"] = resize_images_to_page(doc)
    if inline_graphics:
        result["graphics_inlined"] = set_images_inline(doc)
    return result


def insert_fill_in_line(doc: Any, cursor: Any, character_count: int = 40,
                        line_count: int = 1, separator: str = "\n") -> dict[str, int]:
    """Insert accessible, literal fill-in lines at a Writer cursor.

    Lines use underscore characters rather than underline formatting, matching
    the legacy VistaType output while avoiding dependence on inherited run style.
    The cursor must be a writable XTextCursor belonging to doc.
    """
    if int(character_count) < 1 or int(character_count) > 500:
        raise ValueError("character_count must be between 1 and 500.")
    if int(line_count) < 1 or int(line_count) > 100:
        raise ValueError("line_count must be between 1 and 100.")
    if separator not in ("\n", "\u000b"):
        raise ValueError("separator must be a paragraph or manual line break.")
    text = separator.join("_" * int(character_count) for _ in range(int(line_count)))
    # Collapse any selection rather than replacing selected document content.
    cursor.collapseToEnd()
    _text(doc).insertString(cursor, text, False)
    return {"lines_inserted": int(line_count), "characters_inserted": len(text)}


def insert_fill_in_to_margin(doc: Any, cursor: Any, line_count: int = 1,
                             character_count: int = 60) -> dict[str, int]:
    """Insert one or more fixed-width fill-in lines at the current cursor."""
    return insert_fill_in_line(doc, cursor, character_count, line_count, "\n")


def insert_counted_fill_in_line(doc: Any, cursor: Any,
                                character_count: int) -> dict[str, int]:
    """Insert a fill-in line containing exactly the requested underscore count."""
    return insert_fill_in_line(doc, cursor, character_count, 1, "\n")


def _cell_text(cell: Any) -> str:
    value = cell.getString()
    return value.rstrip("\r\n")


def legacy_table_cell_is_empty(value: Any) -> bool:
    """Apply the legacy Word raw-cell-length predicate to cell-range text.

    The caller supplies the raw range string, including paragraph and
    end-of-cell markers. VBA applies Trim (ordinary spaces only) and treats
    lengths below three as empty. Embedded objects are not inspected.
    """
    return len(("" if value is None else str(value)).strip(" ")) < 3


def legacy_table_header_cell_is_empty(value: Any) -> bool:
    """Model the legacy first-cell header validation on raw Word cell text.

    The VBA routine removes the end-of-cell marker, CR, LF, and NBSP, then
    applies ordinary-space Trim and tests whether any text remains. The input
    must be the raw Word-style range string; this helper does not inspect
    embedded objects or Writer cell contents.
    """
    text = "" if value is None else str(value)
    for character in ("\\x07", "\\r", "\\n", "\\u00a0"):
        text = text.replace(character, "")
    return not text.strip(" ")

def fill_empty_table_cells(table: Any, replacement: str = "—") -> int:
    """Fill blank cells in a Writer table and return the number changed.

    Args:
        table: A rectangular Writer TextTable-like UNO object.
        replacement: Either an em dash or ``N/A``.

    Returns:
        Number of cells whose trimmed text was empty.

    Raises:
        ValueError: If replacement is not one of the supported values.

    Notes:
        Unlike the Word macro's raw cell-length test, this checks trimmed cell
        text. It does not inspect image-only or embedded-object-only cells.
    """
    if replacement not in ("—", "N/A"):
        raise ValueError("replacement must be an em dash or 'N/A'.")
    changed = 0
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    for row in range(rows):
        for col in range(cols):
            cell = table.getCellByPosition(col, row)
            if not _cell_text(cell).strip():
                cell.setString(replacement)
                changed += 1
    return changed



def prepare_final_column_group_paragraphs(paragraphs: Any) -> list[str]:
    """Prepare one cell's final-column paragraphs for legacy list grouping.

    Trailing paragraphs are blank when their text becomes empty after CR
    removal, NBSP-to-space conversion, and trimming ordinary spaces only.
    At least one paragraph is retained. If the final retained paragraph has
    content, one empty paragraph is appended as the group separator.

    This pure helper models paragraph text only; it does not apply Writer
    paragraph styles, distinguish cell-end markers, or mutate a document.
    """
    result = [str(value) for value in paragraphs]
    if not result:
        result = [""]
    while len(result) > 1 and is_blank_paragraph_mark_text(
        result[-1].replace("\u00a0", " ")
    ):
        result.pop()
    if not is_blank_paragraph_mark_text(result[-1].replace("\u00a0", " ")):
        result.append("")
    return result


def clean_table_cell_text(value: Any) -> str:
    """Normalize plain table-cell text for legacy table-to-list workflows.

    Converts tabs and manual line feeds to spaces, collapses repeated ordinary
    spaces, and removes trailing paragraph terminators. Nonbreaking spaces and
    other Unicode whitespace are preserved. This helper does not modify
    character formatting, embedded objects, or nested tables.
    """
    if value is None:
        return ""
    text = str(value).rstrip("\r\n")
    text = text.replace("\t", " ").replace("\n", " ")
    return re.sub(r" {2,}", " ", text).strip(" ")



def clean_writer_table_text(table: Any) -> int:
    """Normalize plain text in every cell of a simple Writer table.

    Applies :func:`clean_table_cell_text` to each cell's string value and
    writes back only cells whose normalized text differs. The operation is
    intentionally limited to rectangular, unmerged tables whose cells contain
    ordinary text only. It does not inspect or preserve inline graphics,
    embedded objects, nested tables, or mixed rich content.

    Returns the number of cells changed. Shape validation is completed before
    the first cell is modified; a runtime failure during a later cell write
    may still leave earlier cells normalized.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    if rows < 1 or cols < 1 or len(table.getCellNames()) != rows * cols:
        raise ValueError("Merged or irregular tables cannot be cleaned.")
    cells = [
        table.getCellByPosition(col, row)
        for row in range(rows)
        for col in range(cols)
    ]
    changes: list[tuple[Any, str]] = []
    for cell in cells:
        current = _cell_text(cell)
        normalized = clean_table_cell_text(current)
        if normalized != current:
            changes.append((cell, normalized))
    for cell, normalized in changes:
        cell.setString(normalized)
    return len(changes)

def build_table_transcriber_note(conversion: str, empty_cell_replacement: str | None = None) -> str:
    """Build the legacy table-conversion transcriber note text.

    ``conversion`` is ``'list'`` or ``'transpose'``. When empty cells were
    actually replaced, ``empty_cell_replacement`` may be ``'—'`` or ``'N/A'``
    and the matching legacy disclosure is appended. This pure helper returns
    text only; it does not insert a paragraph, apply Box Blue, bold the label,
    or set Keep With Next.
    """
    if conversion not in ("list", "transpose"):
        raise ValueError("conversion must be 'list' or 'transpose'.")
    if empty_cell_replacement not in (None, "—", "N/A"):
        raise ValueError("empty_cell_replacement must be None, an em dash, or 'N/A'.")
    if conversion == "list":
        note = "Note: The original table has been changed into a list."
    else:
        note = "Note: The original table has been rotated (transposed)."
    if empty_cell_replacement is not None:
        note += f' Empty table cells are shown as "{empty_cell_replacement}".'
    return note

def prepare_header_prefixed_table_list(rows: Sequence[Sequence[Any]],
                                            separator: str = " ") -> list[list[str]]:
    """Build row-major list records using row 1 as field labels.

    Mirrors the legacy RC-table conversion's text transformation: every data
    cell is prefixed by its column header, and the first data-column value
    receives a trailing colon before prefixing. Formatting and image content
    are outside this pure text helper.
    """
    if not rows or len(rows) < 2:
        raise ValueError("A header row and at least one data row are required.")
    width = len(rows[0])
    if width < 1 or any(len(row) != width for row in rows):
        raise ValueError("The source table must be rectangular.")
    headers = ["" if value is None else str(value).rstrip("\r\n")
               for value in rows[0]]
    result: list[list[str]] = []
    for source_row in rows[1:]:
        record: list[str] = []
        for column, value in enumerate(source_row):
            cell = "" if value is None else str(value).rstrip("\r\n")
            if column == 0:
                cell += ":"
            header = headers[column]
            record.append((header + separator if header else "") + cell)
        result.append(record)
    return result


def table_cells_to_column_text(values: Sequence[Any]) -> str:
    """Flatten row-major table cell values into one paragraph per cell.

    Empty cells are retained as empty paragraphs to preserve cell positions.
    The caller is responsible for applying page-column layout.
    """
    return "\n".join("" if value is None else str(value).rstrip("\r\n")
                      for value in values)


def writer_table_to_column_text(doc: Any, table: Any) -> int:
    """Replace a simple unmerged table with one paragraph per cell.

    This performs the content conversion only. It deliberately does not insert
    section breaks or set page columns; those operations require a validated
    Writer TextSection/TextColumns implementation and page-style policy.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    if rows < 1 or cols < 1 or len(table.getCellNames()) != rows * cols:
        raise ValueError("Merged or irregular tables cannot be converted to columns.")
    values = [_cell_text(table.getCellByPosition(col, row))
              for row in range(rows) for col in range(cols)]
    converted = table_cells_to_column_text(values)
    anchor = table.getAnchor()
    text = anchor.getText()
    cursor = text.createTextCursorByRange(anchor.getStart())
    cursor.gotoRange(anchor.getEnd(), True)
    cursor.setString(converted)
    return len(values)


def reflow_writer_table(doc: Any, table: Any, requested_columns: int) -> Any:
    """Replace a simple unmerged Writer table with a row-major reflowed table.

    The source remains in place until the destination is populated. Cell
    contents are copied as plain text; formatting, nested tables, and embedded
    objects are not preserved. Use on a document copy when fidelity matters.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    if rows < 1 or cols < 1:
        raise ValueError("Cannot reflow an empty table.")
    if len(table.getCellNames()) != rows * cols:
        raise ValueError("Merged or irregular tables cannot be reflowed.")
    values = [_cell_text(table.getCellByPosition(col, row))
              for row in range(rows) for col in range(cols)]
    matrix = reflow_table_cells(values, requested_columns)
    if not matrix:
        return table
    destination_rows = len(matrix)
    text = doc.getText()
    anchor = table.getAnchor()
    cursor = text.createTextCursorByRange(anchor.getStart())
    cursor.collapseToStart()
    destination = doc.createInstance("com.sun.star.text.TextTable")
    destination.initialize(requested_columns, destination_rows)
    try:
        text.insertTextContent(cursor, destination, False)
        for row_index, row_values in enumerate(matrix):
            for col_index, value in enumerate(row_values):
                destination.getCellByPosition(col_index, row_index).setString(
                    "" if value is None else str(value))
    except Exception:
        try:
            destination.dispose()
        except Exception:
            pass
        raise
    try:
        table.dispose()
    except Exception:
        try:
            destination.dispose()
        except Exception:
            pass
        raise
    return destination


def transpose_writer_table(doc: Any, table: Any) -> Any:
    """Replace a rectangular unmerged table with its text-only transpose.

    Args:
        doc: Writer document containing the source table.
        table: Rectangular Writer table with no merged cells.

    Returns:
        Newly inserted Writer TextTable object.

    Raises:
        ValueError: If the table is empty, merged, or irregular.

    Failure behavior:
        The destination is disposed on population failure where possible. The
        source is retained until the destination has been populated.

    Limitations:
        Copies cell strings only; formatting, images, nested tables, table
        style, and embedded objects are not guaranteed to survive.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    if rows < 1 or cols < 1:
        raise ValueError("Cannot transpose an empty table.")
    expected = rows * cols
    cells = table.getCellNames()
    if len(cells) != expected:
        raise ValueError("Merged or irregular tables cannot be transposed.")
    values = [[_cell_text(table.getCellByPosition(c, r))
               for c in range(cols)] for r in range(rows)]
    text = doc.getText()
    anchor = table.getAnchor()
    # Keep the source intact until the replacement is fully populated.
    cursor = text.createTextCursorByRange(anchor.getStart())
    cursor.collapseToStart()
    dest = doc.createInstance("com.sun.star.text.TextTable")
    dest.initialize(cols, rows)
    try:
        text.insertTextContent(cursor, dest, False)
        for r in range(rows):
            for c in range(cols):
                dest.getCellByPosition(r, c).setString(values[r][c])
    except Exception:
        try:
            dest.dispose()
        except Exception:
            pass
        raise
    # The destination is present and populated; only now remove the source.
    table.dispose()
    return dest


def transpose_first_table(doc: Any) -> int:
    """Transpose the first table in the document; return 0 when none exists."""
    tables = doc.getTextTables()
    names = list(tables.getElementNames())
    if not names:
        return 0
    transpose_writer_table(doc, tables.getByName(names[0]))
    return 1


def fill_empty_cells_in_document(doc: Any, replacement: str = "—") -> int:
    """Fill empty cells in every Writer table."""
    tables = doc.getTextTables()
    changed = 0
    for name in tables.getElementNames():
        changed += fill_empty_table_cells(tables.getByName(name), replacement)
    return changed

# Reference-page tagging -----------------------------------------------------
# Automatic tagging in the Word macro relies on Word wildcard semantics,
# temporary paragraph insertion around graphics/tables, and manual review.
# These pure helpers intentionally expose candidates rather than silently
# modifying a document: false-positive tags can corrupt reference-page layout.

_REFERENCE_PAGE_PATTERNS = (
    re.compile(r"^[0-9]+(?:-[0-9]+)?$"),
    re.compile(r"^[A-Za-z]+[0-9]+(?:-[A-Za-z]*[0-9]+)?$"),
    re.compile(r"^[0-9]+[A-Za-z]+$"),
    re.compile(r"^[A-Za-z]+[0-9]+[A-Za-z]+$"),
    re.compile(r"^(?=[MDCLXVI]+$)M{0,4}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})$", re.IGNORECASE),
)


def normalize_reference_page_candidate(value: str) -> str:
    """Return trimmed candidate text with a leading existing $pg tag removed."""
    text = str(value).strip().rstrip("\r\n")
    if text.startswith("$pg"):
        text = text[3:].strip()
    return text


def is_reference_page_candidate(value: str) -> bool:
    """Recognize conservative standalone reference-page number shapes.

    This is a candidate detector, not a semantic validator. A short alphabetic
    token may be ordinary text; callers must present candidates for review.
    """
    candidate = normalize_reference_page_candidate(value)
    if not candidate or len(candidate) > 32:
        return False
    if candidate.startswith("$pg"):
        return False
    return any(pattern.fullmatch(candidate) for pattern in _REFERENCE_PAGE_PATTERNS)


def tag_reference_page_text(value: str) -> str:
    """Manually prefix a single reference-page token with $pg, idempotently."""
    raw = str(value)
    leading = raw[:len(raw) - len(raw.lstrip())]
    trailing = raw[len(raw.rstrip()):]
    core = raw.strip()
    if not core:
        raise ValueError("Reference page number cannot be empty")
    if core.startswith("$pg"):
        return raw
    if not is_reference_page_candidate(core):
        raise ValueError("Text is not a recognized reference-page number token")
    return leading + "$pg" + core + trailing


def count_reference_page_tags(paragraph_texts: Any) -> int:
    """Count paragraphs containing the literal $pg reference-page marker."""
    return sum(1 for value in paragraph_texts if "$pg" in str(value))

def normalize_publisher_page_markers(value: str) -> str:
    """Normalize known publisher page-number spellings to the $pg marker."""
    text = str(value)
    for marker in ("$ppn", "$pn", "ppn"):
        text = text.replace(marker, "$pg")
    return text


def find_reference_page_candidates(paragraph_texts: Any) -> list[dict[str, Any]]:
    """Find conservative paragraph-level reference-page candidates for review.

    This deliberately does not tag or rewrite document content. The Word macro
    uses boundary-aware wildcard patterns and special graphics/table handling;
    a false-positive-safe review list is preferable to an unsafe bulk rewrite.
    """
    candidates = []
    for index, raw in enumerate(paragraph_texts):
        original = str(raw).rstrip("\r\n")
        normalized = normalize_publisher_page_markers(original)
        if normalized.startswith("$pg"):
            candidates.append({
                "index": index, "text": original, "candidate": normalized[3:].strip(),
                "reason": "existing-or-publisher-marker", "already_tagged": True,
            })
            continue
        candidate = normalized.strip()
        if len(candidate) <= 10 and is_reference_page_candidate(candidate):
            candidates.append({
                "index": index, "text": original, "candidate": candidate,
                "reason": "standalone-token", "already_tagged": False,
            })
    return candidates


def remove_empty_reference_page_tags(paragraph_texts: Any) -> tuple[list[str], int]:
    """Remove $pg markers whose paragraph has no page-number payload.

    This is a pure, paragraph-level transformation. Nonempty and nonleading
    markers are preserved for manual review; paragraph order and text are kept.
    """
    cleaned = []
    removed = 0
    for value in paragraph_texts:
        text = str(value)
        if text.startswith("$pg") and not text[3:].strip():
            cleaned.append(text[3:])
            removed += 1
        else:
            cleaned.append(text)
    return cleaned, removed


def format_tagged_reference_page_text(value: str) -> str | None:
    """Build the legacy duplicated page-number line from one leading $pg tag."""
    raw = str(value).rstrip("\r\n")
    if not raw.startswith("$pg"):
        return None
    payload = raw[3:]
    if not payload.strip():
        return None
    return "\u00a0" + payload + "\tpn" + payload + "\u00a0"


def inspect_reference_page_tags(paragraph_texts: Any) -> dict[str, Any]:
    """Return a non-destructive validation report for $pg marker paragraphs."""
    tagged = []
    malformed = []
    empty = []
    for index, value in enumerate(paragraph_texts):
        text = str(value)
        if "$pg" not in text:
            continue
        if text.startswith("$pg"):
            if not text[3:].strip():
                empty.append(index)
            else:
                tagged.append({"index": index, "text": text})
        else:
            malformed.append({"index": index, "text": text})
    return {
        "tag_count": len(tagged) + len(empty) + len(malformed),
        "formatted_candidates": tagged,
        "empty_tags": empty,
        "nonleading_tags": malformed,
    }


def format_tagged_reference_page_paragraphs(
    doc: Any, style_name: str = "Print Pg Num"
) -> int:
    """Format leading $pg paragraphs using the legacy duplicated pn layout.

    Character colors and exact tab-stop geometry remain separate presentation work.
    """
    text = doc.getText()
    enum = text.createEnumeration()
    paragraphs = []
    while enum.hasMoreElements():
        paragraphs.append(enum.nextElement())
    changed = 0
    for paragraph in paragraphs:
        formatted = format_tagged_reference_page_text(paragraph.getString())
        if formatted is None:
            continue
        try:
            paragraph.setPropertyValue("ParaStyleName", style_name)
            cursor = text.createTextCursorByRange(paragraph.getStart())
            cursor.gotoEnd(True)
            cursor.setString(formatted)
            changed += 1
        except Exception:
            continue
    return changed

def normalize_legacy_list_item_text(value: str) -> str:
    """Normalize list labels already materialized as text, without changing list structure.

    Translates legacy Symbol/Wingdings bullet glyphs, removes label-to-body
    tabs for recognized labels, and collapses repeated ASCII spaces. It does
    not synthesize automatic numbering; callers must supply a rendered label.
    """
    if not isinstance(value, str):
        raise TypeError("List item text must be a string.")
    value = value.replace("\uf0b7", "•").replace("\uf0fc", "•")
    value = re.sub(r"^([•])\t+", r"\1 ", value)
    value = re.sub(r"^((?:[A-Za-z]+\)|[0-9]+[.)]|[A-Za-z]\.))\t+", r"\1 ", value)
    return re.sub(r" {2,}", " ", value)


def normalize_materialized_list_items(values: Any) -> tuple[list[str], int]:
    """Normalize materialized list item strings and return changed-item count."""
    result: list[str] = []
    changed = 0
    for value in values:
        normalized = normalize_legacy_list_item_text(value)
        result.append(normalized)
        if normalized != value:
            changed += 1
    return result, changed

def materialize_list_label(label: str, item_text: str,
                            separator: str = " ") -> str:
    """Combine a Writer-rendered list label and paragraph text as literal text.

    The label must be supplied by the caller from Writer's rendered numbering
    representation. No numbering scheme is inferred here, avoiding incorrect
    reconstruction of nested, restarted, or locale-specific lists.
    """
    if not isinstance(label, str) or not isinstance(item_text, str):
        raise TypeError("List label and item text must be strings.")
    if not isinstance(separator, str):
        raise TypeError("Separator must be a string.")
    label = label.rstrip()
    if not label:
        return item_text
    combined = label + (separator if item_text else "") + item_text
    return normalize_legacy_list_item_text(combined)


def materialize_list_items(items: Any, separator: str = " ") -> list[str]:
    """Materialize (rendered_label, paragraph_text) pairs as plain text lines."""
    result: list[str] = []
    for item in items:
        try:
            label, item_text = item
        except Exception as exc:
            raise ValueError("Each list item must be a (label, text) pair.") from exc
        result.append(materialize_list_label(label, item_text, separator))
    return result


def _writer_paragraph_is_list_item(paragraph: Any) -> bool:
    """Return True only when Writer explicitly reports a numbered paragraph."""
    try:
        return bool(paragraph.NumberingIsNumber)
    except Exception:
        return False


def _writer_rendered_list_label(paragraph: Any) -> str:
    """Read Writer's rendered numbering label when exposed by the paragraph API."""
    for property_name in ("ListLabelString", "NumberingLabelString"):
        try:
            value = paragraph.getPropertyValue(property_name)
            if isinstance(value, str) and value:
                return value
        except Exception:
            continue
    raise RuntimeError(
        "Writer did not expose a rendered list label for this paragraph; "
        "numbering was left unchanged."
    )


_LEGACY_LIST_FIRST_LINE_INCHES = {
    14: -0.26, 16: -0.30, 18: -0.34, 20: -0.38,
    22: -0.41, 24: -0.44, 26: -0.47, 28: -0.50,
    30: -0.53, 32: -0.57, 34: -0.61, 36: -0.64,
    38: -0.68, 40: -0.72, 42: -0.77,
}


def legacy_list_first_line_indent_hmm(base_font_size: Any) -> int:
    """Return the legacy List Paragraph first-line indent in Writer 1/100 mm.

    Values are exact conversions of the discrete inch values in
    Lp_Normalize_Styles. Unsupported base sizes are rejected rather than
    interpolated.
    """
    try:
        size = int(base_font_size)
    except (TypeError, ValueError) as exc:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.") from exc
    if str(base_font_size).strip() not in (str(size), f"{size}.0") or size not in _LEGACY_LIST_FIRST_LINE_INCHES:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.")
    return round(_LEGACY_LIST_FIRST_LINE_INCHES[size] * 2540)


_LEGACY_CHARACTER_SPACING_PT = {
    14: 0.8, 16: 1.05, 18: 1.3, 20: 1.55, 22: 1.8,
    24: 2.05, 26: 2.3, 28: 2.55, 30: 2.8, 32: 3.05,
    34: 3.3, 36: 3.55, 38: 3.65, 40: 4.05, 42: 4.3,
}


def legacy_character_spacing_hmm(base_font_size: Any) -> int:
    """Convert the Word character-spacing tier (points) to Writer 1/100 mm."""
    try:
        size = int(base_font_size)
    except (TypeError, ValueError) as exc:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.") from exc
    if str(base_font_size).strip() not in (str(size), f"{size}.0") or size not in _LEGACY_CHARACTER_SPACING_PT:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.")
    return round(_LEGACY_CHARACTER_SPACING_PT[size] * 2540 / 72)


_LEGACY_HEADING_SPACING_PT = {
    14: 1.8, 16: 1.9, 18: 2.0, 20: 2.1, 22: 2.2,
    24: 2.3, 26: 2.4, 28: 2.5, 30: 2.6, 32: 2.7,
    34: 2.8, 36: 2.9, 38: 3.0, 40: 3.1, 42: 3.2,
}


_LEGACY_UNIFIED_STYLE_NAMES = (
    "Text Blue", "Text Green", "Text Orange", "Text Red", "Text Violet",
    "Box Blue", "Box Orange", "Box Red", "Box Violet", "Box White",
    "Words Aqua", "Words Black", "Words Blue", "Words Green",
    "Words Pink", "Words Tan", "Words Yellow",
    "Para Aqua", "Para Black", "Para Black Inverted",
    "Para Blue", "Para Green", "Para Tan", "Para Yellow",
    "TOC 1", "TOC 2", "TOC 3", "TOC 4", "TOC 5",
    "Print Pg Num", "Normal", "List Paragraph",
)


def set_legacy_unified_style_font_sizes(doc: Any, base_font_size: Any) -> dict[str, int]:
    """Set base font size on the legacy unified custom style family.

    Word's Normal maps to Writer's Default Paragraph Style. Missing optional
    custom styles are skipped, allowing documents without the full template.
    """
    try:
        base = float(base_font_size)
    except (TypeError, ValueError) as exc:
        raise ValueError("Base font size must be numeric.") from exc
    if not 12 <= base <= 72:
        raise ValueError("Base font size must be between 12 and 72 points.")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    names = tuple("Default Paragraph Style" if name == "Normal" else name
                  for name in _LEGACY_UNIFIED_STYLE_NAMES)
    targets = []
    for name in names:
        if not styles.hasByName(name):
            continue
        style = styles.getByName(name)
        info = style.getPropertySetInfo()
        if not info.hasPropertyByName("CharHeight"):
            raise RuntimeError(f"CharHeight is unavailable on paragraph style {name}.")
        targets.append(style)
    for style in targets:
        style.setPropertyValue("CharHeight", base)
    return {"styles_updated": len(targets), "base_font_size": int(base) if base.is_integer() else base}


def legacy_heading_character_spacing_hmm(base_font_size: Any) -> int:
    """Convert the legacy heading character-spacing tier to Writer units."""
    try:
        size = int(base_font_size)
    except (TypeError, ValueError) as exc:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.") from exc
    if str(base_font_size).strip() not in (str(size), f"{size}.0") or size not in _LEGACY_HEADING_SPACING_PT:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.")
    return round(_LEGACY_HEADING_SPACING_PT[size] * 2540 / 72)


def set_legacy_heading_styles(doc: Any, base_font_size: Any) -> dict[str, int]:
    """Apply the five legacy heading sizes, bold, baseline, and spacing rules."""
    try:
        base = int(base_font_size)
    except (TypeError, ValueError) as exc:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.") from exc
    if str(base_font_size).strip() not in (str(base), f"{base}.0") or base not in _LEGACY_HEADING_SPACING_PT:
        raise ValueError("Base font size must be one of 14, 16, ..., 42.")
    spacing = legacy_heading_character_spacing_hmm(base)
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    offsets = (10, 8, 6, 4, 2)
    targets = []
    for level, offset in enumerate(offsets, 1):
        name = f"Heading {level}"
        if not styles.hasByName(name):
            continue
        style = styles.getByName(name)
        info = style.getPropertySetInfo()
        required = ("CharHeight", "CharWeight", "CharEscapement", "CharKerning")
        missing = [prop for prop in required if not info.hasPropertyByName(prop)]
        if missing:
            raise RuntimeError(f"{name} lacks Writer properties: {', '.join(missing)}")
        targets.append((style, base + offset))
    for style, size in targets:
        style.setPropertyValue("CharHeight", float(size))
        style.setPropertyValue("CharWeight", 150.0)
        style.setPropertyValue("CharEscapement", 0)
        style.setPropertyValue("CharKerning", spacing)
    return {"heading_styles_updated": len(targets), "heading_character_spacing_hmm": spacing}


def set_legacy_style_character_spacing(doc: Any, base_font_size: Any) -> dict[str, int]:
    """Apply legacy expanded character spacing to Normal and List Paragraph styles.

    Writer CharKerning is expressed in 1/100 mm. Normal maps to Writer's
    Default Paragraph Style; List Paragraph retains its imported style name.
    """
    spacing = legacy_character_spacing_hmm(base_font_size)
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    targets = []
    for name in ("Default Paragraph Style", "List Paragraph"):
        if not styles.hasByName(name):
            continue
        style = styles.getByName(name)
        try:
            info = style.getPropertySetInfo()
            if not info.hasPropertyByName("CharKerning"):
                raise RuntimeError(f"CharKerning is unavailable on paragraph style {name}.")
        except RuntimeError:
            raise
        except Exception as exc:
            raise RuntimeError(f"Could not inspect paragraph style {name}.") from exc
        targets.append(style)
    for style in targets:
        style.setPropertyValue("CharKerning", spacing)
    return {"styles_updated": len(targets), "character_spacing_hmm": spacing}


def set_legacy_list_paragraph_indents(doc: Any, base_font_size: Any) -> dict[str, int]:
    """Apply the legacy first-line indent to paragraphs styled List Paragraph.

    Writer stores ParaFirstLineIndent in 1/100 mm. Paragraphs are collected
    before mutation; a missing property on any target aborts before writes.
    """
    indent = legacy_list_first_line_indent_hmm(base_font_size)
    enum = _text(doc).createEnumeration()
    targets = []
    while enum.hasMoreElements():
        paragraph = enum.nextElement()
        try:
            if (paragraph.supportsService("com.sun.star.text.Paragraph")
                    and paragraph.getPropertyValue("ParaStyleName") == "List Paragraph"):
                info = paragraph.getPropertySetInfo()
                if not info.hasPropertyByName("ParaFirstLineIndent"):
                    raise RuntimeError("ParaFirstLineIndent is unavailable on a List Paragraph.")
                targets.append(paragraph)
        except RuntimeError:
            raise
        except Exception:
            continue
    for paragraph in targets:
        paragraph.setPropertyValue("ParaFirstLineIndent", indent)
    return {"list_paragraphs_updated": len(targets), "first_line_indent_hmm": indent}


def convert_writer_lists_to_text(doc: Any) -> dict[str, int]:
    """Convert Writer list paragraphs to literal labels, then remove numbering.

    This adapter is intentionally fail-closed. It first snapshots all candidate
    paragraph objects, their rendered labels, and text. If any list label cannot
    be read, no paragraph is modified. After successful capture it prefixes
    labels to paragraph text and clears numbering via NumberingStyleName.
    Live UNO behavior of label properties and numbering reset must be verified
    against supported LibreOffice versions before relying on this adapter.
    """
    enum = _text(doc).createEnumeration()
    paragraphs: list[Any] = []
    while enum.hasMoreElements():
        paragraph = enum.nextElement()
        try:
            if paragraph.supportsService("com.sun.star.text.Paragraph"):
                paragraphs.append(paragraph)
        except Exception:
            continue

    captured: list[tuple[Any, str, str, Any]] = []
    for paragraph in paragraphs:
        if not _writer_paragraph_is_list_item(paragraph):
            continue
        label = _writer_rendered_list_label(paragraph)
        original_text = paragraph.getString()
        try:
            original_style = paragraph.getPropertyValue("NumberingStyleName")
        except Exception as exc:
            raise RuntimeError(
                "Writer does not expose NumberingStyleName; no list paragraphs "
                "were modified."
            ) from exc
        captured.append((paragraph, label, original_text, original_style))

    # Preflight the numbering property on every target before the first write.
    for paragraph, _label, _original_text, _original_style in captured:
        try:
            info = paragraph.getPropertySetInfo()
            if not info.hasPropertyByName("NumberingStyleName"):
                raise RuntimeError("NumberingStyleName is not writable on a list paragraph.")
        except RuntimeError:
            raise
        except Exception as exc:
            raise RuntimeError(
                "Could not verify Writer numbering properties; no list paragraphs "
                "were modified."
            ) from exc

    changed: list[tuple[Any, str, Any]] = []
    try:
        for paragraph, label, original_text, original_style in captured:
            paragraph.setString(materialize_list_label(label, original_text))
            # Record immediately so rollback includes a failed numbering reset.
            changed.append((paragraph, original_text, original_style))
            paragraph.setPropertyValue("NumberingStyleName", "")
    except Exception as exc:
        rollback_errors = []
        for paragraph, original_text, original_style in reversed(changed):
            try:
                paragraph.setString(original_text)
                paragraph.setPropertyValue("NumberingStyleName", original_style)
            except Exception as rollback_exc:
                rollback_errors.append(str(rollback_exc))
        detail = (" Rollback also reported: " + "; ".join(rollback_errors)
                  if rollback_errors else " Original text and numbering were restored.")
        raise RuntimeError(
            "List materialization failed; conversion was rolled back where possible."
            + detail
        ) from exc
    return {"list_items_converted": len(changed)}

