# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""Ports of VBA routines that had no Python counterpart (gap list).

Each function names the VBA routine it ports. Word's modal dialogs and
selection/temp-document plumbing are replaced by explicit parameters: pass the
paragraphs or table you want to work on (``selected_paragraphs(doc)`` gives the
current selection), or call with just ``doc`` for whole-document behavior.
"""
from __future__ import annotations

import re
from typing import Any, Iterable

from .palette import band_all_tables
from .writer_util import line_width, table_border_name
from .writer_util import (
    LARGE_PRINT_FONT,
    PARAGRAPH_BREAK, body_paragraphs, iter_paragraphs, resolve_paragraph_style,
    selected_paragraphs, uno_constant,
)

# Not a macro file: an empty tuple keeps these functions out of Tools > Macros. Run macros.py.
g_exportedScripts = ()

RED = 0xFF0000
BLACK = 0x000000
WHITE = 0xFFFFFF
YELLOW = 0xFFFF00
FRAME_BELOW = "<CONTENT FROM A TEXT BOX OR FRAME IS BELOW>"
FRAME_ABOVE = "<CONTENT FROM A TEXT BOX OR FRAME IS ABOVE>"


# ---------------------------------------------------------------- helpers --
def _runs(paragraph: Any) -> list[Any]:
    out = []
    try:
        enumeration = paragraph.createEnumeration()
    except Exception:
        return out
    while enumeration.hasMoreElements():
        out.append(enumeration.nextElement())
    return out


def _prop(obj: Any, name: str, default: Any = None) -> Any:
    try:
        return obj.getPropertyValue(name)
    except Exception:
        return default


def _clear_char_style(obj: Any) -> bool:
    """Remove a character style (Writer wants the default character style's name, not "")."""
    for candidate in ("Default Character Style", "Standard", ""):
        if _set(obj, "CharStyleName", candidate):
            return True
    return False


def _set(obj: Any, name: str, value: Any) -> bool:
    try:
        obj.setPropertyValue(name, value)
        return True
    except Exception:
        return False


def _find_all(doc: Any, text: str, regex: bool = False) -> list[Any]:
    descriptor = doc.createSearchDescriptor()
    descriptor.SearchString = text
    descriptor.SearchRegularExpression = regex
    descriptor.SearchCaseSensitive = True
    found = doc.findAll(descriptor)
    return [found.getByIndex(i) for i in range(found.getCount())]


def is_empty_paragraph_text(value: str) -> bool:
    """Port of Lp_IsEmptyPara on a string: CR, NBSP and tabs are ignored."""
    return value.rstrip("\r").replace("\u00a0", "").replace("\t", "").strip(" ") == ""


def is_empty_paragraph(paragraph: Any) -> bool:
    """Port of Lp_IsEmptyPara."""
    return is_empty_paragraph_text(paragraph.getString())


# ------------------------------------------- common-cleanup steps (VBA) --
def replace_strong_with_bold(doc: Any) -> int:
    """Port of Lp_Replace_Strong_With_Bold: runs in the Strong style become bold.

    Word's ``Strong`` imports as Writer's ``Strong Emphasis`` character style.
    The follow-up style purge of the Word macro is the separate
    ``remove_unused_custom_styles``.
    """
    styles = doc.getStyleFamilies().getByName("CharacterStyles")
    names = {n for n in ("Strong", "Strong Emphasis") if styles.hasByName(n)}
    changed = 0
    if not names:
        return 0
    for paragraph in list(iter_paragraphs(doc)):
        for run in _runs(paragraph):
            if _prop(run, "CharStyleName") in names:
                if _clear_char_style(run) and _set(run, "CharWeight", 150.0):
                    changed += 1
    return changed


def replace_white_text_with_automatic(doc: Any) -> int:
    """Port of Sh_Replace_White_Text_With_Automatic (white font color -> automatic)."""
    changed = 0
    for paragraph in list(iter_paragraphs(doc)):
        for run in _runs(paragraph):
            if _prop(run, "CharColor") == WHITE and run.getString():
                if _set(run, "CharColor", -1):
                    changed += 1
    return changed


def add_paragraph_after_inline_images(doc: Any) -> int:
    """Port of Lp_Add_Para_After_Image: end the paragraph after every as-character image."""
    changed = 0
    graphics = doc.getGraphicObjects()
    for name in reversed(list(graphics.getElementNames())):
        try:
            graphic = graphics.getByName(name)
            if graphic.AnchorType.value != "AS_CHARACTER":
                continue
            anchor = graphic.getAnchor()
            text = anchor.getText()
            cursor = text.createTextCursorByRange(anchor.getEnd())
            cursor.goRight(1, False)  # the anchor sits before the image character
            if not cursor.isEndOfParagraph():
                text.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
                changed += 1
        except Exception:
            continue
    return changed


def color_dollar_pg_red(doc: Any) -> int:
    """Port of Sh_Color_Dollar_PG_Red: every ``$pg`` tag is colored red."""
    count = 0
    for found in _find_all(doc, "$pg"):
        if _set(found, "CharColor", RED):
            count += 1
    return count


_GAP = " \t\u00a0"
# "$pg", an optional "pn", then the page number (one word such as 12, iv or A-3)
_PAGE_TAG = re.compile(r"\$pg[ \t\u00a0]*(?:pn[ \t\u00a0]*)?(?!\$pg)[^\s\u00a0]+")


def start_pg_tags_on_own_paragraph(doc: Any) -> int:
    """Port of Sh_Para_Before_Dollar.

    Every ``$pg`` tag and its page number get a paragraph of their own: text
    before the tag and text after the number move to separate paragraphs. The
    page number is the first word after ``$pg``. Blank paragraphs directly
    before a tag are removed (the macro inserts a paragraph mark before each tag
    and then collapses two or more marks to one).
    """
    changed = 0
    text = doc.getText()
    for paragraph in reversed(list(iter_paragraphs(doc))):  # table cells too
        value = paragraph.getString()
        breaks = set()
        for match in _PAGE_TAG.finditer(value):
            if match.start() > 0:
                breaks.add(match.start())
            if value[match.end():].strip():
                breaks.add(match.end())
        owner = paragraph.getText()
        # A fixed anchor: after a split the paragraph object means the second half.
        origin = owner.createTextCursorByRange(paragraph.getStart())
        for index in sorted(breaks, reverse=True):  # right to left keeps earlier offsets valid
            first, last = index, index  # drop the spaces around the new break
            while first > 0 and value[first - 1] in _GAP:
                first -= 1
            while last < len(value) and value[last] in _GAP:
                last += 1
            cursor = owner.createTextCursorByRange(origin)
            cursor.goRight(first, False)
            cursor.goRight(last - first, True)
            cursor.setString("")
            owner.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
            changed += 1
    elements = []
    enumeration = text.createEnumeration()
    while enumeration.hasMoreElements():
        elements.append(enumeration.nextElement())
    doomed = []
    for position, element in enumerate(elements):
        if not element.supportsService("com.sun.star.text.Paragraph"):
            continue
        if not element.getString().startswith("$pg"):
            continue
        back = position - 1
        while back >= 0 and elements[back].supportsService("com.sun.star.text.Paragraph") \
                and elements[back].getString() == "":
            doomed.append(elements[back])
            back -= 1
    for paragraph in doomed:
        cursor = text.createTextCursorByRange(paragraph.getStart())
        cursor.goRight(1, True)
        cursor.setString("")
        changed += 1
    return changed


def replace_italics_with_dashed_underline(doc: Any) -> int:
    """Port of Lp_Italics_To_Dashed_Underline.

    Italic text becomes upright with a dashed underline (bold+italic loses the
    bold first; italic+single underline loses that underline first). Spaces and
    the punctuation ``. ! ? , : ; \u00bf \u00a1`` inside the dashed run are not underlined.
    """
    import uno

    italic_names = ("ITALIC", "OBLIQUE")
    upright = uno.Enum("com.sun.star.awt.FontSlant", "NONE")
    dash = uno_constant("com.sun.star.awt.FontUnderline.DASH")
    not_underlined = set(" .!?,:;\u00bf\u00a1")
    changed = 0
    for paragraph in list(iter_paragraphs(doc)):
        targets = []
        for run in _runs(paragraph):
            posture = _prop(run, "CharPosture")
            if posture is not None and posture.value in italic_names and run.getString():
                targets.append(run)
        for run in targets:
            value = run.getString()
            _set(run, "CharWeight", 100.0)
            _set(run, "CharPosture", upright)
            _set(run, "CharUnderline", dash)
            text = paragraph.getText()
            for index, char in enumerate(value):
                if char in not_underlined:
                    cursor = text.createTextCursorByRange(run.getStart())
                    cursor.goRight(index, False)
                    cursor.goRight(1, True)
                    _set(cursor, "CharUnderline", 0)
            changed += 1
    return changed


def text_frame_warning_to_red(doc: Any) -> int:
    """Port of Sh_Text_Frame_Warning_To_Red: color the two frame markers red."""
    count = 0
    for marker in (FRAME_BELOW, FRAME_ABOVE):
        for found in _find_all(doc, marker):
            if _set(found, "CharColor", RED):
                count += 1
    return count


def remove_text_boxes_and_frames(doc: Any) -> int:
    """Port of Lp_Remove_Txt_Bxs_And_Frames.

    The text of every text frame and text-box shape is copied into the body
    above its anchor paragraph, between a red BELOW and ABOVE marker, and the
    frame or shape is deleted. DESTRUCTIVE for layout, so it is opt-in in the
    cleanup pipeline.
    """
    removed = 0
    frames = doc.getTextFrames()
    for name in list(frames.getElementNames()):
        try:
            frame = frames.getByName(name)
            content = frame.getText().getString()
            anchor = frame.getAnchor()
            if content:
                _insert_lines_above(anchor, [FRAME_BELOW, content, FRAME_ABOVE])
            frame.dispose()
            removed += 1
        except Exception:
            continue
    page = doc.getDrawPage()
    for index in reversed(range(page.getCount())):
        try:
            shape = page.getByIndex(index)
            kind = shape.getShapeType()
            if kind not in ("com.sun.star.drawing.TextShape", "com.sun.star.drawing.CustomShape"):
                continue
            content = shape.getString()
            anchor = shape.getAnchor()
            if content:
                _insert_lines_above(anchor, [FRAME_BELOW, content, FRAME_ABOVE])
            page.remove(shape)
            removed += 1
        except Exception:
            continue
    text_frame_warning_to_red(doc)
    return removed


def _insert_lines_above(anchor: Any, lines: list[str]) -> None:
    text = anchor.getText()
    cursor = text.createTextCursorByRange(anchor.getStart())
    cursor.gotoStartOfParagraph(False)
    for line in lines:
        text.insertString(cursor, line, False)
        text.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)


def replace_section_breaks_with_page_breaks(doc: Any) -> int:
    """Port of Lp_Replace_Section_Break_With_Page_Break.

    Writer has no section breaks in the Word sense; the equivalent is a
    paragraph that switches page style. Each such switch becomes a plain page
    break before the paragraph (the page style stays as is).
    """
    import uno

    page_before = uno.Enum("com.sun.star.style.BreakType", "PAGE_BEFORE")
    changed = 0
    for paragraph in list(body_paragraphs(doc)):
        if _prop(paragraph, "PageDescName"):
            if _set(paragraph, "PageDescName", "") and _set(paragraph, "BreakType", page_before):
                changed += 1
    return changed


# ---------------------------------------------------- reference page tags --
def remove_dollar_pg_for_retag(paragraph: Any) -> str:
    """Port of Sh_Remove_DollarPG_For_Retag; returns the removed tag text ("" if none).

    A leading ``$pg`` (or the braille ``$pg[[*ii*]]``) is deleted so the
    paragraph can be tagged again.
    """
    value = paragraph.getString()
    if value.startswith("$pg[[*ii*]]"):
        length = 11
    elif value.startswith("$pg"):
        length = 3
    else:
        return ""
    cursor = paragraph.getText().createTextCursorByRange(paragraph.getStart())
    cursor.goRight(length, True)
    removed = cursor.getString()
    cursor.setString("")
    return removed


def manual_tag_with_dollar_pg(paragraph: Any) -> str:
    """Port of Lp_Manual_Tag_with_Dollar_pg: put a red ``$pg`` at the start of the paragraph."""
    remove_dollar_pg_for_retag(paragraph)
    text = paragraph.getText()
    whole = text.createTextCursorByRange(paragraph.getStart())
    whole.gotoEndOfParagraph(True)
    _set(whole, "CharColor", -1)
    text.insertString(text.createTextCursorByRange(paragraph.getStart()), "$pg", False)
    tag = text.createTextCursorByRange(paragraph.getStart())
    tag.goRight(3, True)
    _set(tag, "CharColor", RED)
    return paragraph.getString()


def validate_dollar_pg(doc: Any) -> dict[str, Any]:
    """Port of Lp_Validate_Dollar_PG without the dialog.

    Counts paragraphs containing ``$pg`` and colors every tag red; the report
    also lists empty tags and tags that are not at the start of a paragraph.
    """
    from .conversions import inspect_reference_page_tags

    texts = [p.getString() for p in iter_paragraphs(doc)]
    report = dict(inspect_reference_page_tags(texts))
    report["tag_paragraphs"] = sum(1 for t in texts if "$pg" in t)
    if report["tag_paragraphs"]:
        color_dollar_pg_red(doc)
    return report


# Whole-paragraph shapes of a reference page number, in the order of the
# wildcard replacements in Lp_AutoTag_Page_Numbers. The macro's patterns for
# "number-number" style ranges are written with ^045 (hyphen); four of its
# patterns (digits, letters+digits, letters, letters+digits+letters pairs) lack
# the hyphen their comments describe, which would tag any single word, so they
# are ported in their documented hyphenated form (see legacy_vba_defects).
_PAGE_TOKEN_PATTERNS = tuple(re.compile(pattern + r"\Z") for pattern in (
    r"[0-9]+",
    r"[0-9]+-[0-9]+",
    r"[A-Za-z]+[0-9]+",
    r"[A-Za-z]+[0-9]+-[A-Za-z]+[0-9]+",
    r"[A-Za-z]+-[A-Za-z]+",
    r"[A-Za-z]+[0-9]+[A-Za-z]+",
    r"[0-9]+[A-Za-z]+",
    r"[0-9]+[A-Za-z]+-[0-9]+[A-Za-z]+",
    r"[A-Za-z]+[0-9]+[A-Za-z]+-[A-Za-z]+[0-9]+[A-Za-z]+",
))


def is_autotag_page_token(value: str) -> bool:
    """Is the whole paragraph a reference-page token the AutoTag macro recognizes?"""
    return any(pattern.match(value) for pattern in _PAGE_TOKEN_PATTERNS)


def is_roman_page_paragraph(value: str) -> bool:
    """Roman-numeral paragraph test of the macro (<= 10 characters, trimmed, case-insensitive)."""
    from .conversions import _is_plausible_roman_page

    trimmed = value.strip()
    if not trimmed or len(value) > 10:
        return False
    return _is_plausible_roman_page(trimmed.upper())


def autotag_page_numbers(doc: Any, validate: bool = False) -> dict[str, Any]:
    """Port of Lp_AutoTag_Page_Numbers.

    In the macro's order: spaces at paragraph edges and hyphen errors are fixed,
    publisher codes ``$pn``, ``$ppn``, ``ppn`` become ``$pg`` and a paragraph
    starting ``pn<digits>`` becomes ``$pg<digits>``. Then every body paragraph
    that is entirely a Roman numeral, or entirely one of the arabic/letter page
    shapes in ``_PAGE_TOKEN_PATTERNS``, gets ``$pg`` in front, and all tags are
    colored red. Paragraphs already starting ``$pg`` are skipped. Returns the
    counts, and with ``validate`` also the ``validate_dollar_pg`` report. The
    macro's temporary paragraphs around inline images are not needed (they
    prevent matches next to images and are removed again by the macro).
    """
    from .conversions import (
        _replace_all, fix_paragraph_space_errors, normalize_legacy_hyphens,
    )

    fix_paragraph_space_errors(doc)
    normalize_legacy_hyphens(doc)
    normalized = _replace_all(doc, "$pn", "$pg", regex=False)
    normalized += _replace_all(doc, "$ppn", "$pg", regex=False)
    normalized += _replace_all(doc, "ppn", "$pg", regex=False)
    text = doc.getText()
    tagged = 0
    for paragraph in list(body_paragraphs(doc)):
        value = paragraph.getString()
        if re.match(r"pn[0-9]+", value):
            cursor = text.createTextCursorByRange(paragraph.getStart())
            cursor.goRight(2, True)
            cursor.setString("$pg")
            normalized += 1
            continue
        if value.startswith("$pg") or not value:
            continue
        if is_roman_page_paragraph(value) or is_autotag_page_token(value):
            text.insertString(text.createTextCursorByRange(paragraph.getStart()), "$pg", False)
            tagged += 1
    color_dollar_pg_red(doc)
    result: dict[str, Any] = {
        "tagged": tagged, "normalized": normalized,
        "tag_paragraphs": sum(1 for p in body_paragraphs(doc) if "$pg" in p.getString()),
    }
    if validate:
        result["validation"] = validate_dollar_pg(doc)
    return result


def remove_empty_paragraphs_before_tables(doc: Any) -> int:
    """Port of Sh_Remove_Empty_Para_Before_Tables: delete blank paragraphs just above each table."""
    text = doc.getText()
    elements = []
    enumeration = text.createEnumeration()
    while enumeration.hasMoreElements():
        elements.append(enumeration.nextElement())
    doomed = []
    for position, element in enumerate(elements):
        if not element.supportsService("com.sun.star.text.TextTable"):
            continue
        back = position - 1
        while back >= 0 and elements[back].supportsService("com.sun.star.text.Paragraph") \
                and not elements[back].getString().replace("\r", "").strip():
            doomed.append(elements[back])
            back -= 1
    removed = 0
    for paragraph in doomed:
        cursor = text.createTextCursorByRange(paragraph.getStart())
        cursor.gotoEndOfParagraph(True)
        cursor.goRight(1, True)
        cursor.setString("")
        removed += 1
    return removed


def fix_reference_pages_around_tables(doc: Any) -> dict[str, Any]:
    """Port of Sh_Fix_Ref_Pages_Before_and_After_Tables (report form).

    The macro guarantees a paragraph above and below every table. Writer always
    keeps a paragraph after a table, and a table between two paragraphs already
    has one above. The one case Writer's API cannot repair is a table that is
    the very first thing in the document (no paragraph can be inserted above
    it); those tables are listed in ``needs_paragraph_above`` so the user can
    press Alt+Enter in the first cell.
    """
    text = doc.getText()
    enumeration = text.createEnumeration()
    first = enumeration.nextElement() if enumeration.hasMoreElements() else None
    needs = []
    if first is not None and first.supportsService("com.sun.star.text.TextTable"):
        needs.append(first.getName())
    return {"tables": doc.getTextTables().getCount(), "needs_paragraph_above": needs}


def set_toc_and_print_page_num_tab_stops(doc: Any, page_style: str = "Standard") -> dict[str, int]:
    """Port of Lp_Set_TOC_and_Print_Page_Num_Tab_Stops.

    Contents 1-5 get a right tab with a dot leader, ``Print Pg Num`` a right
    tab with no leader, both at the printable width of ``page_style``
    (page width minus left and right margins; the VBA's TOCTabSetting).
    """
    import uno

    page = doc.getStyleFamilies().getByName("PageStyles").getByName(page_style)
    position = int(page.getPropertyValue("Width")) - int(page.getPropertyValue("LeftMargin")) \
        - int(page.getPropertyValue("RightMargin"))
    right = uno.Enum("com.sun.star.style.TabAlign", "RIGHT")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    updated = 0
    for word_name, fill in (("TOC 1", "."), ("TOC 2", "."), ("TOC 3", "."), ("TOC 4", "."),
                            ("TOC 5", "."), ("Print Pg Num", " ")):
        name = resolve_paragraph_style(doc, word_name)
        if name is None:
            continue
        stop = uno.createUnoStruct("com.sun.star.style.TabStop")
        stop.Position = position
        stop.Alignment = right
        stop.FillChar = fill
        stop.DecimalChar = "."
        setattr(styles.getByName(name), "ParaTabStops", (stop,))  # setPropertyValue rejects the tuple
        updated += 1
    return {"styles_updated": updated, "tab_position_hmm": position}


# ------------------------------------------------- page / display helpers --
def _page_color(doc: Any, color: int) -> int:
    styles = doc.getStyleFamilies().getByName("PageStyles")
    count = 0
    for name in styles.getElementNames():
        style = styles.getByName(name)
        if _set(style, "BackColor", color) and _set(style, "BackTransparent", False):
            count += 1
    return count


def _swap_styles(doc: Any, pairs: dict[str, str]) -> int:
    changed = 0
    for paragraph in list(iter_paragraphs(doc)):
        name = _prop(paragraph, "ParaStyleName")
        for source, target in pairs.items():
            if name == source and resolve_paragraph_style(doc, target):
                if _set(paragraph, "ParaStyleName", target):
                    changed += 1
        for run in _runs(paragraph):
            char = _prop(run, "CharStyleName")
            for source, target in pairs.items():
                if char == source and doc.getStyleFamilies().getByName("CharacterStyles").hasByName(target):
                    if _set(run, "CharStyleName", target):
                        changed += 1
    return changed


def set_page_to_black(doc: Any) -> dict[str, int]:
    """Port of Lp_Set_Page_To_Black: black page, inverted LP styles, yellow-on-black tables."""
    pages = _page_color(doc, BLACK)
    swapped = _swap_styles(doc, {"Box Black": "Box White", "Para Black": "Para Black Inverted",
                                 "Words Black": "Words Black Inverted"})
    band_all_tables(doc, "black")
    return {"page_styles": pages, "styles_swapped": swapped}


def set_page_to_white(doc: Any) -> dict[str, int]:
    """Port of Lp_Set_Page_To_White: white page, LP styles back to normal, tables back to paper."""
    pages = _page_color(doc, WHITE)
    swapped = _swap_styles(doc, {"Box White": "Box Black", "Para Black Inverted": "Para Black",
                                 "Words Black Inverted": "Words Black"})
    band_all_tables(doc, "yellow")
    return {"page_styles": pages, "styles_swapped": swapped}


def toggle_page_color(doc: Any) -> str:
    """Port of Lp_Toggle_Page_Color (black <-> white). Returns the new color name."""
    styles = doc.getStyleFamilies().getByName("PageStyles")
    current = styles.getByName(styles.getElementNames()[0])
    is_black = _prop(current, "BackColor") == BLACK and not _prop(current, "BackTransparent", True)
    (set_page_to_white if is_black else set_page_to_black)(doc)
    return "white" if is_black else "black"


def iter_cell_paragraphs(cell: Any) -> list[Any]:
    from .writer_util import walk_text
    return list(walk_text(cell))


def set_display_for_large_print(doc: Any) -> dict[str, bool]:
    """Port of Lp_Set_Display_For_Large_Print: show formatting marks and rulers when the view allows."""
    applied: dict[str, bool] = {}
    try:
        controller = doc.getCurrentController()
        settings = controller.getViewSettings()
    except Exception:
        return applied
    for name in ("ShowParaBreaks", "ShowSpaces", "ShowTabstops", "ShowBreaks", "ShowRulers",
                 "ShowVertRuler", "ShowHoriRuler"):
        applied[name] = _set(settings, name, True)
    return applied


def toggle_page_break_before(paragraph: Any) -> bool:
    """Port of Lp_Para_To_Next_Page / Sh_Move_Paragraph_To_Next_Page; returns the new state."""
    import uno

    current = _prop(paragraph, "BreakType")
    on = current is not None and current.value == "PAGE_BEFORE"
    kind = "NONE" if on else "PAGE_BEFORE"
    paragraph.setPropertyValue("BreakType", uno.Enum("com.sun.star.style.BreakType", kind))
    return not on


def toggle_keep_lines_together(paragraph: Any) -> bool:
    """Port of Sh_Keep_Lines_Of_Para_Together (``ParaSplit`` false keeps the lines together)."""
    keep = bool(paragraph.getPropertyValue("ParaSplit"))  # currently splittable -> will keep
    paragraph.setPropertyValue("ParaSplit", not keep)
    return keep


def range_has_toc_style(paragraphs: Iterable[Any]) -> bool:
    """Port of Lp_DoesRangeHaveATOCStyle: any paragraph in a TOC (Contents n / TOC n) style."""
    for paragraph in paragraphs:
        name = str(_prop(paragraph, "ParaStyleName", ""))
        if name.startswith(("Contents", "TOC", "Table of Contents")):
            return True
    return False


_TITLE_LOWER = {
    "a", "above", "after", "an", "and", "as", "at", "below", "but", "by", "down", "for", "from",
    "in", "into", "of", "off", "on", "onto", "or", "yet", "out", "over", "the", "to", "nor",
    "under", "up", "with", "is",
}


def title_case_text(value: str) -> str:
    """Port of Sh_Apply_Title_Case_Capitalization on a string.

    The first and last words are title-cased; the small words of the macro's
    list are lower-cased; every other word is title-cased.
    """
    parts = re.split(r"(\s+)", value)
    word_indexes = [i for i, p in enumerate(parts) if p and not p.isspace()]
    for position, index in enumerate(word_indexes):
        word = parts[index]
        edge = position in (0, len(word_indexes) - 1)
        if not edge and word.lower() in _TITLE_LOWER:
            parts[index] = word.lower()
        else:
            parts[index] = word[:1].upper() + word[1:].lower()
    return "".join(parts)


def apply_title_case(paragraph: Any) -> bool:
    """Port of Sh_Apply_Title_Case_Capitalization on one paragraph; True if it changed."""
    value = paragraph.getString()
    new = title_case_text(value)
    if new == value:
        return False
    paragraph.setString(new)
    return True


# ---------------------------------------------- document variables / info --
def write_document_variable(doc: Any, name: str, value: str) -> None:
    """Port of Sh_Write_Document_Variables (stored as a user-defined document property)."""
    props = doc.getDocumentProperties().getUserDefinedProperties()
    if props.getPropertySetInfo().hasPropertyByName(name):
        props.setPropertyValue(name, value)
    else:
        props.addProperty(name, 128, value)  # 128 = REMOVABLE


def read_document_variable(doc: Any, name: str, default: str = "") -> str:
    """Port of Sh_Read_Document_Variables."""
    props = doc.getDocumentProperties().getUserDefinedProperties()
    if props.getPropertySetInfo().hasPropertyByName(name):
        return str(props.getPropertyValue(name))
    return default


def check_compatibility(doc: Any) -> tuple[bool, str]:
    """Port of Lp_Check_Compatibility.

    Word insists on .docx. For Writer the formats that keep the large-print
    formatting are ODF text (.odt/.ott) and .docx/.dotx; PDF, HTML or plain text
    files cannot carry it. An unsaved document is fine.
    """
    url = doc.getURL() or ""
    if not url:
        return True, ""
    if url.lower().endswith((".odt", ".ott", ".docx", ".dotx", ".fodt")):
        return True, ""
    return False, ("This document is a PDF, HTML, text or other non-ODF/DOCX file. "
                   "Save it as .odt or .docx before continuing.")


def is_lp_template_attached(doc: Any) -> bool:
    """Port of Lp_Is_The_Attached_Template_LP / Lp_Is_Lp_Template_Attached ('Box Black' exists)."""
    return bool(doc.getStyleFamilies().getByName("ParagraphStyles").hasByName("Box Black"))


def attach_lp_template(doc: Any, template_url: str, overwrite: bool = True) -> bool:
    """Port of Lp_Attach_Lp_Template / Lp_Attach_The_Template.

    Loads the paragraph, character, page and numbering styles from a VistaType
    template (``.ott``/``.dotx`` URL) into the document and records its path
    (Lp_Write_Lp_Template_Path_Into_Document_Header). Returns True when the
    VistaType styles are present afterwards. The Word macro's font-installed
    prompt (Tahoma) is ``installed_font()``.
    """
    ok, message = check_compatibility(doc)
    if not ok:
        raise ValueError(message)
    from com.sun.star.beans import PropertyValue

    def prop(name: str, value: Any) -> Any:
        p = PropertyValue()
        p.Name, p.Value = name, value
        return p

    doc.getStyleFamilies().loadStylesFromURL(template_url, (
        prop("LoadTextStyles", True), prop("LoadFrameStyles", True), prop("LoadPageStyles", True),
        prop("LoadNumberingStyles", True), prop("OverwriteStyles", bool(overwrite))))
    write_lp_template_path(doc, template_url)
    return is_lp_template_attached(doc)


def write_lp_template_path(doc: Any, path: str) -> None:
    """Port of Lp_Write_Lp_Template_Path_Into_Document_Header (kept in a document variable)."""
    write_document_variable(doc, "LpTemplatePath", path)


def installed_font(font_name: str = "Tahoma") -> bool:
    """The font check of Lp_Attach_Lp_Template: is ``font_name`` available to this document?"""
    from com.sun.star.awt import FontDescriptor  # noqa: F401  (import check)
    import uno

    ctx = uno.getComponentContext()
    toolkit = ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx)
    device = toolkit.createScreenCompatibleDevice(1, 1)
    return any(f.Name.lower() == font_name.lower() for f in device.getFontDescriptors())


# ------------------------------------------------------------------ tables --
def _cell_paragraphs(cell: Any) -> list[Any]:
    return iter_cell_paragraphs(cell)


def _first_row_cells(table: Any) -> list[Any]:
    cols = int(table.Columns.getCount())
    return [table.getCellByPosition(c, 0) for c in range(cols)]


def _first_column_cells(table: Any) -> list[Any]:
    rows = int(table.Rows.getCount())
    return [table.getCellByPosition(0, r) for r in range(rows)]


def _apply_case(cells: list[Any], mode: str) -> int:
    changed = 0
    for cell in cells:
        for paragraph in _cell_paragraphs(cell):
            value = paragraph.getString()
            if "P" in mode:
                new = title_case_text(value)
            elif "U" in mode:
                new = re.sub(r"[a-z]", lambda m: m.group(0).upper(), value)
            else:
                continue
            if new != value:
                paragraph.setString(new)
                changed += 1
    return changed


def apply_character_case_to_row_headers(table: Any, mode: str = "P") -> int:
    """Port of Lp_Table_Apply_Character_Case_To_Row_Headers.

    ``mode`` is ``"P"`` (title/proper case) or ``"U"`` (upper case: only a-z
    are changed, as in the macro). Applies to the cells of the first row.
    """
    return _apply_case(_first_row_cells(table), mode)


def apply_character_case_to_column_headers(table: Any, mode: str = "P") -> int:
    """Port of Lp_Table_Apply_Character_Case_To_Column_Headers (first column cells)."""
    return _apply_case(_first_column_cells(table), mode)


def table_first_cell_is_empty(table: Any) -> bool:
    """Port of Lp_Table_Is_R1C1_Empty: is the top-left (header) cell blank?"""
    from .conversions import legacy_table_header_cell_is_empty
    return legacy_table_header_cell_is_empty(table.getCellByPosition(0, 0).getString())


def validate_table_integrity_for_list_or_rotation(table: Any) -> dict[str, bool]:
    """Port of Lp_ValidateTableIntegrityForListOrRotation.

    Reports ``has_merge`` (merged or split cells: the cell count differs from
    rows x columns) and ``non_uniform`` (a row whose cell count differs). The
    table is fit for list conversion or rotation only when both are false.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    names = list(table.getCellNames())
    has_merge = len(names) != rows * cols
    per_row: dict[str, int] = {}
    for name in names:
        match = re.search(r"\d+$", name)
        if match:
            per_row[match.group(0)] = per_row.get(match.group(0), 0) + 1
    non_uniform = any(count != cols for count in per_row.values())
    return {"has_merge": has_merge, "non_uniform": non_uniform,
            "ok": not (has_merge or non_uniform)}


def table_mark_keep_with_next(table: Any, mode: str = "S") -> int:
    """Port of Lp_Table_Mark_Keep_With_Next.

    ``"S"``: every paragraph in every column except the last keeps with the
    next one. ``"E"``: the last column's cells end with exactly one empty
    paragraph (trailing blanks removed, one added after non-empty text) after
    the last text paragraph. Returns the number of paragraphs/cells changed.
    """
    rows = int(table.Rows.getCount())
    cols = int(table.Columns.getCount())
    changed = 0
    if "S" in mode:
        for r in range(rows):
            for c in range(cols - 1):
                for paragraph in _cell_paragraphs(table.getCellByPosition(c, r)):
                    if _set(paragraph, "ParaKeepTogether", True):
                        changed += 1
    if "E" in mode:
        for r in range(rows):
            cell = table.getCellByPosition(cols - 1, r)
            paragraphs = _cell_paragraphs(cell)
            while len(paragraphs) > 1 and is_empty_paragraph_text(
                    paragraphs[-1].getString().replace("\u00a0", " ")):
                paragraphs[-1].getText()  # keep reference alive
                cursor = cell.createTextCursor()
                cursor.gotoEnd(False)
                cursor.goLeft(1, True)
                cursor.setString("")
                paragraphs = _cell_paragraphs(cell)
            last = paragraphs[-1].getString()
            if last.replace("\u00a0", " ").strip():
                cursor = cell.createTextCursor()
                cursor.gotoEnd(False)
                cell.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
                changed += 1
    return changed


def make_pictures_in_table_inline(doc: Any, table: Any) -> int:
    """Port of Lp_Make_All_Pictures_In_Selected_Table_Inline.

    Every graphic anchored in a cell of ``table`` becomes as-character (the
    macro also resizes the cell and column to the picture; Writer sizes table
    columns itself, so that part is not reproduced).
    """
    import uno

    inline = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
    cells = [table.getCellByName(n) for n in table.getCellNames()]
    graphics = doc.getGraphicObjects()
    changed = 0
    for name in list(graphics.getElementNames()):
        graphic = graphics.getByName(name)
        try:
            owner = graphic.getAnchor().getText()
            if any(owner == cell for cell in cells):
                graphic.AnchorType = inline
                changed += 1
        except Exception:
            continue
    return changed


def insert_table_transcriber_note(doc: Any, table: Any, conversion: str = "list",
                                  empty_cell_replacement: str | None = None) -> str:
    """Port of Lp_Table_Insert_Transcriber_Note.

    Inserts the legacy note paragraph ("Note: The original table has been
    changed into a list." ...) with the word "Note" bold, in the ``Box Blue``
    style and kept with the next paragraph, at the start of the paragraph that
    follows ``table``. Returns the note text.
    """
    from .conversions import build_table_transcriber_note
    from .writer_util import cursor_after_table, paragraph_after_table

    note = build_table_transcriber_note(conversion, empty_cell_replacement)
    text = doc.getText()
    following = paragraph_after_table(doc, table)
    cursor = cursor_after_table(doc, table)
    text.insertString(cursor, note, False)
    text.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
    note_para = following
    # The inserted note is the paragraph immediately before ``following``.
    enumeration = text.createEnumeration()
    previous = None
    while enumeration.hasMoreElements():
        element = enumeration.nextElement()
        if element == following:
            note_para = previous
            break
        previous = element
    bold = text.createTextCursorByRange(note_para.getStart())
    bold.goRight(4, True)
    _set(bold, "CharWeight", 150.0)
    style = resolve_paragraph_style(doc, "Box Blue")
    if style:
        _set(note_para, "ParaStyleName", style)
    _set(note_para, "ParaKeepTogether", True)
    return note


def set_table_border_weight(table: Any, base_font_size: float = 18) -> bool:
    """Border weights for ONE table (the selected-table form of Lp_Set_Table_Border_Weights)."""
    from .conversions import _border_line, table_border_width_hmm

    width = table_border_width_hmm(base_font_size)
    prop = table_border_name(table)
    borders = getattr(table, prop)
    for side in ("TopLine", "BottomLine", "LeftLine", "RightLine", "HorizontalLine", "VerticalLine"):
        setattr(borders, side, _border_line(width))
    for flag in ("IsTopLineValid", "IsBottomLineValid", "IsLeftLineValid", "IsRightLineValid",
                 "IsHorizontalLineValid", "IsVerticalLineValid"):
        setattr(borders, flag, True)
    setattr(table, prop, borders)
    return line_width(getattr(table, prop).TopLine) == width


def set_selected_table_border_weight(doc: Any, base_font_size: float = 18) -> bool:
    """Port of Lp_SetSelectedTableBorderWeight: the table containing the cursor or selection."""
    cursor = doc.getCurrentController().getViewCursor()
    table = _prop(cursor, "TextTable")
    if table is None:
        raise ValueError("Place the cursor in a table first.")
    return set_table_border_weight(table, base_font_size)


def remove_box_bullets_bullets_and_numbers(doc: Any) -> dict[str, int]:
    """Port of Lp_Remove_Box_Bullets_Bullets_and_Numbers (whole document).

    Numbered paragraphs become literal text, tabs are removed, hyperlinks are
    removed, bullet glyphs (U+F0B7) are deleted with a following space, single
    underline and font color are cleared, and paragraph space errors are fixed.
    The Word selection form (temporary document) is not reproduced.
    """
    from .conversions import (
        _replace_all, convert_writer_lists_to_text, fix_paragraph_space_errors,
        remove_hyperlink_formatting,
    )

    result = {"lists": 0, "underlines": 0}
    try:
        result["lists"] = convert_writer_lists_to_text(doc)["list_items_converted"]
    except RuntimeError:
        pass
    result["tabs"] = _replace_all(doc, "\t", "", regex=False)
    result["links"] = remove_hyperlink_formatting(doc)
    for paragraph in list(iter_paragraphs(doc)):
        _set(paragraph, "NumberingStyleName", "")
    result["bullets"] = _replace_all(doc, "\uf0b7 ", "", regex=False) + \
        _replace_all(doc, "\uf0b7", "", regex=False)
    for paragraph in list(iter_paragraphs(doc)):
        for run in _runs(paragraph):
            if _prop(run, "CharUnderline") == 1 and _set(run, "CharUnderline", 0):
                result["underlines"] += 1
            _set(run, "CharColor", -1)
    result["space_errors"] = sum(fix_paragraph_space_errors(doc).values())
    return result


# ------------------------------------------------------------ doc events --
class DocumentEventRecorder:
    """Port of Sh_HandleDocumentNew/Opened/Closing and Sh_GetLastDocEvent.

    Register with ``install_document_event_listener``. ``last_event`` holds the
    name of the most recent Writer document event (OnNew, OnLoad, OnSave,
    OnUnload ...). Callbacks passed in ``handlers`` are called with the
    document; use them for the Word macros' per-document setup (for example
    ``set_display_for_large_print`` on open).
    """

    def __init__(self, handlers: dict[str, Any] | None = None) -> None:
        self.last_event = ""
        self.events: list[str] = []
        self.handlers = handlers or {}

    def record(self, event_name: str, source: Any) -> None:
        self.last_event = event_name
        self.events.append(event_name)
        handler = self.handlers.get(event_name)
        if handler:
            handler(source)


def install_document_event_listener(doc: Any, handlers: dict[str, Any] | None = None) -> DocumentEventRecorder:
    """Attach a document-event listener to ``doc`` and return its recorder."""
    import unohelper
    from com.sun.star.document import XDocumentEventListener

    recorder = DocumentEventRecorder(handlers)

    class _Listener(unohelper.Base, XDocumentEventListener):
        def documentEventOccured(self, event):
            recorder.record(event.EventName, event.Source)

        def disposing(self, source):
            pass

    listener = _Listener()
    doc.addDocumentEventListener(listener)
    recorder._listener = listener  # keep a reference so it is not garbage collected
    return recorder


# ---------------------------------------------------- more table / math ports --
_HEADER_COLORS = {"red": 0xFF0000, "orange": (228 << 16) | (90 << 8) | 45,
                  "blue": (74 << 16) | (93 << 8) | 255, "violet": (192 << 16) | (0 << 8) | 249,
                  "green": (0 << 16) | (128 << 8) | 0}


def table_row_column_header_setup(table: Any, rotated_columns_only: bool = False,
                                  rotated_both: bool = False, case: str | None = None,
                                  color: str | None = None, bold: bool = False) -> dict[str, int]:
    """Port of Lp_Table_Row_Column_Header_Setup (the dialog's choices become parameters).

    ``rotated_columns_only`` (macro flag Y): the whole table gets the ``List 2``
    style and column 1 ``List``. ``rotated_both`` (flag X) means row and column
    headers. ``case`` is ``"P"``/``"U"`` for header capitalization. ``color`` is
    one of red, orange, blue, violet, green (``None`` = automatic) and ``bold``
    makes headers bold: column 1 is automatic-color (and bold) when both
    headers exist, row 1 takes the color.
    """
    changed = [0]  # a list, so the helper below can count (Python 2 has no nonlocal)
    doc_cells = [table.getCellByName(n) for n in table.getCellNames()]
    if rotated_columns_only:
        for cell in doc_cells:
            for paragraph in _cell_paragraphs(cell):
                changed[0] += _set(paragraph, "ParaStyleName", "List 2")
        for cell in _first_column_cells(table):
            for paragraph in _cell_paragraphs(cell):
                _set(paragraph, "ParaStyleName", "List")
    if case and (rotated_both or rotated_columns_only):
        _apply_case(_first_column_cells(table), case)
    if case and rotated_both:
        _apply_case(_first_row_cells(table), case)
    rgb = _HEADER_COLORS.get(color or "", -1)

    def style_cells(cells: list[Any], value: int) -> None:
        for cell in cells:
            for paragraph in _cell_paragraphs(cell):
                cursor = paragraph.getText().createTextCursorByRange(paragraph.getStart())
                cursor.gotoEndOfParagraph(True)
                _set(cursor, "CharColor", value)
                if bold:
                    _set(cursor, "CharWeight", 150.0)
                changed[0] += 1

    if rotated_both:
        style_cells(_first_column_cells(table), -1)
        style_cells(_first_row_cells(table), rgb)
    elif rotated_columns_only:
        style_cells(_first_column_cells(table), rgb)
    else:
        style_cells(_first_row_cells(table), rgb)
    return {"paragraphs_styled": changed[0]}


def style_in_cell_paragraph_and_image(doc: Any, table: Any) -> int:
    """Port of Lp_Table_Style_InCell_Para_And_Image.

    In each cell the paragraph above an image is styled ``List 2`` and the
    image paragraph and everything after it ``List 4``; list numbering is
    cleared. An image that is not at the start of its paragraph is first moved
    onto its own paragraph.
    """
    styled = 0
    graphics = doc.getGraphicObjects()
    for name in list(table.getCellNames()):
        cell = table.getCellByName(name)
        for gname in list(graphics.getElementNames()):
            graphic = graphics.getByName(gname)
            try:
                anchor = graphic.getAnchor()
                if anchor.getText() != cell:
                    continue
                if not cell.createTextCursorByRange(anchor.getStart()).isStartOfParagraph():
                    cursor = cell.createTextCursorByRange(anchor.getStart())
                    cell.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
                    anchor = graphic.getAnchor()
                paragraphs = _cell_paragraphs(cell)
                index = 0
                for i, paragraph in enumerate(paragraphs):
                    if cell.compareRegionStarts(paragraph.getStart(), anchor.getStart()) >= 0:
                        index = i
                if index > 0:
                    _set(paragraphs[index - 1], "NumberingStyleName", "")
                    if resolve_paragraph_style(doc, "List 2"):
                        styled += _set(paragraphs[index - 1], "ParaStyleName", "List 2")
                for paragraph in paragraphs[index:]:
                    _set(paragraph, "NumberingStyleName", "")
                    if resolve_paragraph_style(doc, "List 4"):
                        styled += _set(paragraph, "ParaStyleName", "List 4")
            except Exception:
                continue
    return styled


HAIR_SPACE = "\u200a"


def compress_linear_math_text(value: str) -> str:
    """Port of Lp_Compress_Linear_Math on a string.

    All spaces are removed, then each comparison/equality operator
    (``= < > <> \u2265 \u2264 \u2260 \u2248``) is surrounded by a hair space (U+200A).
    """
    value = value.replace(" ", "")
    return re.sub("<>|[=<>\u2265\u2264\u2260\u2248]",
                  lambda m: HAIR_SPACE + m.group(0) + HAIR_SPACE, value)


def compress_linear_math(paragraphs: Iterable[Any]) -> int:
    """Apply ``compress_linear_math_text`` to the given paragraphs (the macro uses the selection).

    Scope is required because spaces are deleted. Characters beyond the macro's
    50-character warning are not checked here. Paragraph formatting runs are
    replaced by the formatting of the first character.
    """
    changed = 0
    for paragraph in paragraphs:
        value = paragraph.getString()
        new = compress_linear_math_text(value)
        if new != value:
            paragraph.setString(new)
            changed += 1
    return changed


def add_hidden_pn_to_page_number_bar(doc: Any, style_name: str = "Print Pg Num") -> int:
    """Port of Lp_Add_Hidden_PN_to_Page_Number_Bar.

    In every ``Print Pg Num`` paragraph NBSPs after tabs are removed, existing
    ``pn`` markers dropped, and each tab is followed by a ``pn`` in the light
    hidden color (0xD4A3F4) and the paragraph is made non-bold.
    """
    changed = 0
    for paragraph in list(iter_paragraphs(doc)):
        if _prop(paragraph, "ParaStyleName") != style_name:
            continue
        value = paragraph.getString()
        new = re.sub("\t\u00a0+", "\t", value).replace("pn", "")
        new = new.replace("\t", "\tpn")
        if new != value:
            paragraph.setString(new)
        text = paragraph.getText()
        for match in re.finditer("pn", new):
            cursor = text.createTextCursorByRange(paragraph.getStart())
            cursor.goRight(match.start(), False)
            cursor.goRight(2, True)
            _set(cursor, "CharColor", 0xD4A3F4)
        whole = text.createTextCursorByRange(paragraph.getStart())
        whole.gotoEndOfParagraph(True)
        _set(whole, "CharWeight", 100.0)
        changed += 1
    return changed


# ------------------------------------------------ table -> list conversions --
_COPIED_CHAR_PROPS = ("CharWeight", "CharPosture", "CharUnderline", "CharColor")


def _graphics_by_paragraph(doc: Any, cell: Any, paragraphs: list[Any]) -> dict[int, list[Any]]:
    found: dict[int, list[Any]] = {}
    graphics = doc.getGraphicObjects()
    for name in graphics.getElementNames():
        graphic = graphics.getByName(name)
        try:
            anchor = graphic.getAnchor()
            if anchor.getText() != cell:
                continue
            index = 0
            for i, paragraph in enumerate(paragraphs):
                if cell.compareRegionStarts(paragraph.getStart(), anchor.getStart()) >= 0:
                    index = i
            found.setdefault(index, []).append(graphic)
        except Exception:
            continue
    return found


def _collect_cell_records(doc: Any, table: Any, first_row: int = 0,
                          prefixes: dict[int, str] | None = None) -> list[dict[str, Any]]:
    """Row-major copy of every cell paragraph: runs, style, keep flag, images.

    ``prefixes`` maps a column index to text inserted before the first
    paragraph of each cell in that column (the RC header prefix).
    """
    records: list[dict[str, Any]] = []
    rows, cols = int(table.Rows.getCount()), int(table.Columns.getCount())
    for r in range(first_row, rows):
        for c in range(cols):
            cell = table.getCellByPosition(c, r)
            paragraphs = _cell_paragraphs(cell)
            images = _graphics_by_paragraph(doc, cell, paragraphs)
            for index, paragraph in enumerate(paragraphs):
                runs = []
                for run in _runs(paragraph):
                    value = run.getString()
                    if value:
                        runs.append((value, {n: _prop(run, n) for n in _COPIED_CHAR_PROPS}))
                if index == 0 and prefixes and prefixes.get(c):
                    runs.insert(0, (prefixes[c], {}))
                records.append({
                    "runs": runs,
                    "style": _prop(paragraph, "ParaStyleName"),
                    "keep": _prop(paragraph, "ParaKeepTogether", False),
                    "images": [(g.Graphic, int(g.Width), int(g.Height)) for g in images.get(index, [])],
                })
    return records


def _emit_records(doc: Any, cursor: Any, records: list[dict[str, Any]]) -> int:
    import uno

    inline = uno.Enum("com.sun.star.text.TextContentAnchorType", "AS_CHARACTER")
    text = doc.getText()
    for record in records:
        # Style first: applying a paragraph style afterwards would reset the
        # direct character formatting that covers the whole paragraph.
        if record["style"]:
            _set(cursor, "ParaStyleName", record["style"])
        _set(cursor, "ParaKeepTogether", bool(record["keep"]))
        for graphic, width, height in record["images"]:
            image = doc.createInstance("com.sun.star.text.TextGraphicObject")
            image.Graphic = graphic
            image.Width, image.Height = width, height
            image.AnchorType = inline
            text.insertTextContent(cursor, image, False)
        for value, props in record["runs"]:
            text.insertString(cursor, value, False)
            if props:
                selection = text.createTextCursorByRange(cursor.getEnd())
                selection.goLeft(len(value), True)
                for name, prop_value in props.items():
                    if prop_value is not None:
                        _set(selection, name, prop_value)
        text.insertControlCharacter(cursor, PARAGRAPH_BREAK, False)
    return len(records)


def _table_to_paragraphs(doc: Any, table: Any, records: list[dict[str, Any]],
                         note_conversion: str | None) -> int:
    """Replace ``table`` with ``records`` (and an optional transcriber note above them)."""
    from .writer_util import cursor_after_table

    cursor = cursor_after_table(doc, table)
    note_text = None
    if note_conversion:
        from .conversions import build_table_transcriber_note

        note_text = build_table_transcriber_note(note_conversion)
        box = resolve_paragraph_style(doc, "Box Blue")
        records = [{"runs": [(note_text, {})], "style": box or "", "keep": True, "images": []}] + records
    count = _emit_records(doc, cursor, records)
    if note_text:
        note = doc.getText().createTextCursorByRange(table_following_note_start(doc, table, note_text))
        note.goRight(4, True)
        _set(note, "CharWeight", 150.0)
    table.dispose()
    return count


def table_following_note_start(doc: Any, table: Any, note_text: str) -> Any:
    """Start of the first paragraph (after ``table``) whose text is the transcriber note."""
    enumeration = doc.getText().createEnumeration()
    seen = False
    name = table.getName()
    while enumeration.hasMoreElements():
        element = enumeration.nextElement()
        if element.supportsService("com.sun.star.text.TextTable") and element.getName() == name:
            seen = True
        elif seen and element.supportsService("com.sun.star.text.Paragraph") \
                and element.getString() == note_text:
            return element.getStart()
    raise ValueError("Transcriber note paragraph not found.")


def convert_r_only_table_to_list(doc: Any, table: Any, keep_with_next: bool = False,
                                 transcriber_note: bool = True) -> int:
    """Port of Lp_Table_Convert_R_Only_Table_To_List.

    Styles the paragraph above each in-cell image ``List 2`` and the image
    paragraph onward ``List 4``, optionally marks columns keep-with-next, then
    replaces the table with its cell paragraphs in row order (images copied)
    preceded by the transcriber note. Returns the number of paragraphs created.
    """
    style_in_cell_paragraph_and_image(doc, table)
    if keep_with_next:
        table_mark_keep_with_next(table, "S")
    records = _collect_cell_records(doc, table)
    return _table_to_paragraphs(doc, table, records, "list" if transcriber_note else None)


def convert_rc_table_to_list(doc: Any, table: Any, delimiter: str = " ",
                             transcriber_note: bool = True) -> int:
    """Port of Lp_Table_Convert_RC_Table_To_List (row-and-column header table).

    Column-1 data cells get the ``List`` style (and bold) and the other data
    cells ``List 2``. Every data cell is prefixed with its column header text
    and ``delimiter`` (column 1 first gets a trailing colon). The header row
    is dropped and the table becomes one paragraph per cell, row by row, with
    the transcriber note on top.
    """
    rows, cols = int(table.Rows.getCount()), int(table.Columns.getCount())
    if rows < 2:
        raise ValueError("A header row and at least one data row are required.")
    headers = [table.getCellByPosition(c, 0).getString().rstrip("\r\n") for c in range(cols)]
    for r in range(1, rows):
        for c in range(cols):
            cell = table.getCellByPosition(c, r)
            for paragraph in _cell_paragraphs(cell):
                _set(paragraph, "ParaStyleName", resolve_paragraph_style(doc, "List" if c == 0 else "List 2")
                     or _prop(paragraph, "ParaStyleName"))
            if c == 0:
                paragraphs = _cell_paragraphs(cell)
                last = paragraphs[0]
                cursor = last.getText().createTextCursorByRange(last.getStart())
                cursor.gotoEndOfParagraph(False)
                last.getText().insertString(cursor, ":", False)
                whole = last.getText().createTextCursorByRange(last.getStart())
                whole.gotoEndOfParagraph(True)
                _set(whole, "CharWeight", 150.0)
    style_in_cell_paragraph_and_image(doc, table)
    table_mark_keep_with_next(table, "S")
    prefixes = {c: headers[c] + delimiter for c in range(cols) if headers[c]}
    records = _collect_cell_records(doc, table, first_row=1, prefixes=prefixes)
    return _table_to_paragraphs(doc, table, records, "list" if transcriber_note else None)


# --------------------------------------------- template attach workflow --
def user_lp_template_url() -> str:
    """Where Word looks for ``LargePrintTemplate.dotx``: the user's template folder.

    Writer's equivalent is ``LargePrintTemplate.ott`` in the user template
    directory (``Tools > Options > Paths > Templates``, writable entry).
    """
    import uno

    ctx = uno.getComponentContext()
    settings = ctx.ServiceManager.createInstanceWithContext("com.sun.star.util.PathSettings", ctx)
    writable = settings.getPropertyValue("Template_writable")
    return writable.rstrip("/") + "/LargePrintTemplate.ott"


def default_lp_template_url() -> str:
    """The person's own template when they saved one, else the one shipped with the port."""
    import os
    import uno

    url = user_lp_template_url()
    if os.path.exists(uno.fileUrlToSystemPath(url)):
        return url
    return uno.systemPathToFileUrl(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                                "LargePrintTemplate.ott"))


def set_document_font(doc: Any, font_name: str = LARGE_PRINT_FONT, size: float | None = None) -> int:
    """Set the whole document's font (the "Converting document font to Tahoma" step).

    The name is applied directly to all text. The size is applied to everything
    except headings, title and TOC paragraphs, so the heading sizes of the
    legacy tiers are not flattened to the body size (the Word macro sets the
    size on the whole story). Returns the number of paragraphs changed.
    """
    changed = 0
    for paragraph in list(iter_paragraphs(doc)):
        whole = paragraph.getText().createTextCursorByRange(paragraph.getStart())
        whole.gotoEndOfParagraph(True)
        if not _set(whole, "CharFontName", font_name):
            continue
        style = str(_prop(paragraph, "ParaStyleName", ""))
        keeps_size = style.startswith(("Heading", "Title", "Contents", "Subtitle"))
        if size is not None and not keeps_size:
            _set(whole, "CharHeight", float(size))
        changed += 1
    return changed


def apply_page_setup(doc: Any, top: float = 1.0, bottom: float = 1.0, left: float = 1.0,
                     right: float = 1.0, page_width: float = 8.5, page_height: float = 11.0,
                     landscape: bool = False, mirror_margins: bool = False,
                     gutter: float = 0.0, media: str | None = None) -> dict[str, int]:
    """Page setup of Lp_Attach_The_Template (all dimensions in inches).

    Every page style gets the margins, orientation (landscape swaps width and
    height, orientation is set before size as in the macro), size, optional
    mirrored margins with gutter, and no page background fill. ``media`` and the
    gutter size are written as document variables ``Media`` and ``GutterSize``.
    The macro's zero header/footer distance has no direct Writer counterpart
    and is not applied.
    """
    import uno

    def hmm(inches: float) -> int:
        return round(float(inches) * 2540)

    width, height = (page_height, page_width) if landscape and page_width < page_height else (page_width, page_height)
    styles = doc.getStyleFamilies().getByName("PageStyles")
    changed = 0
    for name in styles.getElementNames():
        style = styles.getByName(name)
        _set(style, "IsLandscape", bool(landscape))
        _set(style, "Width", hmm(width))
        _set(style, "Height", hmm(height))
        _set(style, "TopMargin", hmm(top))
        _set(style, "BottomMargin", hmm(bottom))
        _set(style, "LeftMargin", hmm(left))
        _set(style, "RightMargin", hmm(right))
        layout = "MIRRORED" if mirror_margins else "ALL"
        _set(style, "PageStyleLayout", uno.Enum("com.sun.star.style.PageStyleLayout", layout))
        _set(style, "GutterMargin", hmm(gutter) if mirror_margins else 0)
        _set(style, "BackTransparent", True)
        changed += 1
    if media is not None:
        write_document_variable(doc, "Media", str(media))
    if mirror_margins:
        write_document_variable(doc, "GutterSize", str(gutter))
    return {"page_styles": changed}


def refresh_document(doc: Any) -> dict[str, int]:
    """Repaginate and update fields and indexes (the macro's last stabilizing steps)."""
    result = {"fields": 0, "indexes": 0}
    try:
        doc.getTextFields().refresh()
        result["fields"] = 1
    except Exception:
        pass
    try:
        indexes = doc.getDocumentIndexes()
        for i in range(indexes.getCount()):
            indexes.getByIndex(i).update()
            result["indexes"] += 1
    except Exception:
        pass
    return result


def attach_template_and_convert(doc: Any, template_url: str | None = None,
                                base_font_size: float = 18, already_lp: bool = False,
                                font_name: str = LARGE_PRINT_FONT, **page: Any) -> dict[str, Any]:
    """Port of Lp_Attach_The_Template: the whole template-attach conversion workflow.

    In the macro's order: (unless ``already_lp``) fix common file errors; load
    the VistaType template's styles (raises ``FileNotFoundError`` when the
    template file does not exist, as the macro stops with a message), then
    remove every custom style that is not a VistaType style; set the document
    font; page setup from ``**page`` (see ``apply_page_setup``); (unless
    ``already_lp``) table borders, collapse blank paragraphs, ABBYY style fix;
    images inline and fitted to the page; legacy style tiers (headings, spacing,
    indents, borders); TOC and Print Pg Num tab stops; large-print display; field
    and index refresh. Word-only steps are not reproduced: the "Yellow on White
    Paper Table" table style (tables get the border weights instead), the
    Prodnote style visibility, Save As and undo clearing (Writer drops undo
    history itself when styles change).
    """
    import os
    import uno
    from . import conversions as C

    url = template_url or default_lp_template_url()
    path = uno.fileUrlToSystemPath(url)
    if not os.path.exists(path):
        raise FileNotFoundError("Cannot continue: the template file %s does not exist." % path)
    steps: dict[str, Any] = {}
    if not already_lp:
        steps["cleanup"] = C.cleanup_text_artifacts(doc)
    attach_lp_template(doc, url)
    steps["styles_removed"] = C.remove_unused_custom_styles(doc)
    steps["font"] = set_document_font(doc, font_name, base_font_size)
    C.apply_large_print_font(doc, font_name, reset_direct=False)
    steps["page"] = apply_page_setup(doc, **page)
    if not already_lp:
        steps["table_borders"] = C.set_table_border_weights(doc, base_font_size)
        steps["blank_paragraphs"] = collapse_blank_paragraphs_for_attach(doc)
        steps["abbyy"] = C.fix_abbyy_text_and_headers(doc)
    steps["images_inline"] = C.set_images_inline(doc)
    steps["images_resized"] = C.resize_images_to_page(
        doc, max(1.0, page.get("page_width", 8.5) - page.get("left", 1.0) - page.get("right", 1.0)),
        max(1.0, page.get("page_height", 11.0) - page.get("top", 1.0) - page.get("bottom", 1.0)))
    if float(base_font_size) in C._LEGACY_TIERS:
        steps["legacy_styles"] = {
            "unified_sizes": C.set_legacy_unified_style_font_sizes(doc, base_font_size),
            "headings": C.set_legacy_heading_styles(doc, base_font_size),
            "character_spacing": C.set_legacy_style_character_spacing(doc, base_font_size),
            "list_indents": C.set_legacy_list_paragraph_indents(doc, base_font_size),
            "borders": C.set_legacy_style_borders(doc, base_font_size),
        }
    steps["tab_stops"] = set_toc_and_print_page_num_tab_stops(doc, _first_page_style(doc))
    steps["display"] = set_display_for_large_print(doc)
    steps["refresh"] = refresh_document(doc)
    return steps


def collapse_blank_paragraphs_for_attach(doc: Any) -> int:
    from .conversions import collapse_blank_paragraphs
    return collapse_blank_paragraphs(doc)


def _first_page_style(doc: Any) -> str:
    styles = doc.getStyleFamilies().getByName("PageStyles")
    return "Standard" if styles.hasByName("Standard") else styles.getElementNames()[0]
