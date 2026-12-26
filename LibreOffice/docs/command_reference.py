# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Write docs/macros.md and the command reference in docs/user-guide.md from the code.

Run from LibreOffice/: python3 docs/command_reference.py
Every command needs an entry here, or in one of the series below.
"""
import os
import re
import sys

DOCS = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(DOCS)
sys.path[:0] = [os.path.join(ROOT, "python"), os.path.join(ROOT, "extension", "Scripts", "python")]

import toolbar  # noqa: E402
from vistatype_lp import page_layout  # noqa: E402

START, END = "<!-- commands:start -->", "<!-- commands:end -->"

# name prefix -> text for each size; {0} is the size in points
SIZE_SERIES = {
    "PrepareDocument": "Everything at {0} pt: tags page numbers, converts, stripes tables, shows picture "
                       "descriptions, repeats table headers. Page size is not changed.",
    "ApplyLargePrint": "Full conversion at {0} pt.",
    "SetLargePrintStyles": "Sets the styles to {0} pt (headings larger) in the large-print font. "
                           "Hand-applied formatting stays.",
    "SetSelectedText": "Makes the selected text {0} pt. Select text first.",
}

NOTES = {
    'RunLargePrintConversion18pt': 'Same as Apply Large Print 18 pt.',
    'RunLargePrintConversion24pt': 'Same as Apply Large Print 24 pt.',
    'CleanupLargePrintText': 'Runs the whole common-error cleanup: tabs, spaces, dashes, hyphens, bullets, fractions, ordinals, small caps, italics (to dashed underline, headings included), white text, ABBYY styles and page tags.',
    'CleanupCollapseUnderscores': 'Turns every run of underscores into one. This also shortens fill-in lines.',
    'CleanupMultipleSpaces': 'Turns repeated spaces into one.',
    'CleanupUnderlinedTabs': 'Underlined tabs become underlined underscores.',
    'CleanupTabsAtParagraphEdges': 'Removes tabs at the start and end of paragraphs.',
    'CleanupTabsToSpaces': 'Every run of tabs becomes one space, including tabs before page numbers.',
    'CleanupTabSpaceCombinations': 'Deletes places where tabs and spaces sit together. No space is left behind.',
    'CleanupManualLineBreaks': 'Line breaks become spaces.',
    'CleanupZeroWidthSpaces': 'Deletes invisible zero-width spaces.',
    'CleanupNonbreakingSpaces': 'Non-breaking spaces become normal spaces.',
    'CleanupSpacesBeforePunctuation': 'Removes spaces before ? . ! ; : and inside quotes and brackets. Commas are left alone.',
    'CleanupParagraphSpaceErrors': 'Removes spaces at the start and end of paragraphs.',
    'CleanupHyphenSpacing': 'Removes soft hyphens, doubled hyphens and all spaces around hyphens.',
    'CleanupDashSpacingBothSides': 'One space each side of en and em dashes.',
    'CleanupSquareBullets': 'Deletes square bullet characters.',
    'CleanupFractions': 'Characters such as ½ become 1/2.',
    'CleanupOrdinals': 'Superscript st, nd, rd and th become normal text.',
    'CleanupSmallCaps': 'Small capitals become full capitals. The typed text is unchanged.',
    'CleanupItalics': 'Italic becomes a dashed underline, headings included.',
    'CleanupStrongToBold': 'The Strong Emphasis character style becomes bold.',
    'CleanupWhiteText': 'White text becomes the automatic color.',
    'CleanupAbbyyStyles': 'Renames ABBYY FineReader paragraph styles to standard ones.',
    'CleanupEmptyParagraphs': 'Removes all empty paragraphs.',
    'CleanupBlankParagraphRuns': 'Reduces several blank paragraphs in a row to one. Table cells are not touched.',
    'CleanupParagraphAfterImages': 'Starts a new paragraph after each inline picture.',
    'CleanupTextBoxesAndFrames': 'Moves text out of boxes and frames, between red BELOW and ABOVE markers, then deletes the boxes. Changes layout.',
    'CleanupBulletsAndNumbering': 'Whole document: removes bullets, turns numbers into typed text, removes tabs, links, single underline and font color.',
    'CleanupEnDashSpacing': 'Removes spaces around en dashes.',
    'CleanupEmDashSpacing': 'Removes spaces around em dashes.',
    'NormalizeLargePrintStyles': 'Imported Body Text styles become the default style, set to 18 pt in the large-print font.',
    'ParagraphKeepWithNext': 'On/off: keep this paragraph on the same page as the next.',
    'ParagraphKeepLinesTogether': 'On/off: do not split this paragraph across pages.',
    'ParagraphPageBreakBefore': 'On/off: start this paragraph on a new page.',
    'ParagraphSpaceAfter': 'On/off: space after the paragraph equal to the large-print size.',
    'ParagraphTitleCase': 'Capitalizes this paragraph as a title. Hand formatting inside it may be lost.',
    'ParagraphCompressMath': 'Removes the spaces from a line of math. Use only on math.',
    'ParagraphFixSpacing': 'Intended to set paragraph spacing, but passes no values, so nothing visibly changes.',
    'StylesResetDirectFontSizes': 'Clears sizes applied by hand in body text and tables.',
    'StylesRemoveUnused': 'Deletes custom styles that are not VistaType styles. Text using them falls back to the default style.',
    'StylesUnifiedSizes': 'Sets VistaType template styles to one size.',
    'StylesHeadings': 'Sets heading size, weight and spacing.',
    'StylesCharacterSpacing': 'Widens letter spacing in body styles.',
    'StylesListIndents': 'Sets the indent of List Paragraph text.',
    'StylesBorders': 'Sets borders on the VistaType box styles.',
    'PageSetup': 'US Letter portrait with 1 inch margins on every page style. It is not remembered; use a “Page size” command instead.',
    'PageBreaksFromSections': 'Turns page-style changes into plain page breaks.',
    'PageRemoveHeadersAndFooters': 'Deletes all headers and footers and their content.',
    'PageTabStops': 'Sets right tab stops for contents and print page numbers.',
    'PageBlack': 'Black page with inverted VistaType styles and tables.',
    'PageWhite': 'White page, normal styles and tables.',
    'PageToggleColor': 'Switches between black and white.',
    'PageDisplayForLargePrint': 'Shows formatting marks and rulers.',
    'PageRefresh': 'Updates fields and indexes.',
    'ResizeLargePrintGraphics': 'Shrinks pictures larger than 6.9 by 9.5 inches. Never enlarges.',
    'GraphicsInline': 'Anchors every picture as a character.',
    'TocCleanText': 'Tidies the selected contents lines. Select them first.',
    'TocFormatPageNumbers': 'WARNING: applies to every paragraph that ends in a number, not only contents lines. Headings such as “Unit 3” are changed too.',
    'RefPagesAutoTag': 'Finds lines that are only a page number and tags them with $pg. Review the result.',
    'RefPagesTagParagraph': 'Puts a red $pg in front of this paragraph.',
    'RefPagesRemoveTag': 'Removes this paragraph’s $pg tag.',
    'RefPagesTagsOnOwnParagraph': 'Starts a new paragraph at each $pg tag.',
    'RefPagesColorTags': 'Colors every $pg red.',
    'RefPagesFormatTagged': 'Turns every $pg line into a pink bar with the page number at both margins.',
    'RefPagesFormatStyled': 'Same as formatting tagged page numbers; also rebuilds existing bars.',
    'RefPagesHiddenNumber': 'Same as formatting tagged page numbers; repairs a visible “pn”.',
    'RefPagesFixAroundTables': 'Checks page numbers around tables and reports a table at the very top.',
    'RefPagesValidate': 'Reports tag problems and colors tags red.',
    'RefPagesFindCandidates': 'Lists paragraphs that look like page numbers. Changes nothing.',
    'RefPagesCount': 'Counts tagged paragraphs.',
    'ListsToText': 'Turns automatic numbering into typed text. Refuses, changing nothing, if there are bulleted items.',
    'ListsHorizontalToVertical': 'Every one-row table becomes a vertical list.',
    'FillEmptyLargePrintTableCells': 'Puts an em dash in empty cells of every table.',
    'TransposeFirstLargePrintTable': 'Swaps rows and columns of the first table. Cell formatting is lost.',
    'TableToAccessibleList': 'One paragraph per row, cells separated by dashes. Plain text only.',
    'TableRowHeaderToList': 'For tables with a header row: converts to a list with a transcriber note, keeping pictures.',
    'TableRowColumnHeaderToList': 'For row and column headers: each value is prefixed with its column heading.',
    'TableToColumnText': 'One paragraph per cell. Plain text only.',
    'TableTranspose': 'Swaps rows and columns. Plain text only.',
    'TableReflowTwoColumns': 'Rearranges the cells into 2 columns. Plain text only.',
    'TableReflowThreeColumns': 'Rearranges the cells into 3 columns. Plain text only.',
    'TableFillEmptyCells': 'Puts an em dash in this table’s empty cells.',
    'TableCleanText': 'Tidies the text in each cell.',
    'TableRepeatHeaderRow': 'Repeats the first row on each new page.',
    'TableHeaderSetup': 'Applies VistaType list styles for header setup.',
    'TableCaseFirstRow': 'Title case for the first row.',
    'TableCaseFirstColumn': 'Title case for the first column.',
    'TableKeepTogether': 'Keeps cell paragraphs with the next column’s text.',
    'TablePicturesInline': 'Anchors pictures in this table as characters.',
    'TableStyleCellsAndPictures': 'Applies list styles to cell text and pictures.',
    'TableTranscriberNote': 'Adds a note after the table saying it was changed into a list.',
    'TableBorderWeight': 'Thicker borders on this table, matched to the text size.',
    'TableAllBorderWeights': 'Thicker borders on every table.',
    'TableRemoveBlankLinesBefore': 'Removes blank lines above each table.',
    'TableCheckIntegrity': 'Reports merged or uneven cells.',
    'InsertCountedFillInLine': 'Inserts a 40-character fill-in line at the cursor.',
    'InsertFillInLine': 'Inserts a fill-in line at the cursor.',
    'InsertFillInToMargin': 'Draws a fill-in line to the right margin.',
    'LinksShowAddressesAsText': 'Web links become their address as plain text.',
    'LinksShowAddresses': 'Links show their address and stay clickable.',
    'LinksRemove': 'Removes links and their blue underline. The words stay.',
    'TemplateAttach': 'Loads styles from LargePrintTemplate.ott in your template folder.',
    'TemplateAttachAndConvert': 'Attaches that template, then converts at the current large size (or 18 pt).',
    'ReportCompatibility': 'Says whether the file format can keep the formatting.',
    'InspectLargePrintSettings': 'Shows the default font, size and page size.',
    'StylesVistaTypeColors': 'Creates or recolors the VistaType heading, box, highlight and caption styles.',
    'ParagraphMarkAsCaption': 'Gives this paragraph the Caption style (yellow background).',
    'GraphicsShowDescriptions': 'Types each picture’s description under it as a yellow caption. Running it again adds nothing.',
    'TableColorYellowOnWhite': 'Yellow and white bands on every table.',
    'TableColorGrayScale': 'Gray bands on every table.',
    'TableColorYellowOnBlack': 'Yellow and black bands, white borders, on every table.',
    'TableColorRemove': 'Removes cell colors. Borders stay.',
}


def describe(name):
    match = re.fullmatch(r"([A-Za-z]+?)(\d+)pt", name)
    if match and match[1] in SIZE_SERIES:
        return SIZE_SERIES[match[1]].format(match[2])
    key = name[4:] if name.startswith("Page") else ""
    if key in page_layout.layouts():
        spec = page_layout.layouts()[key]
        text = "Page %.2f x %.2f in, %g in margins" % (spec["width"], spec["height"], spec["margin"])
        if spec["binding"]:
            text += ", mirrored, plus a %g in binding margin on the inside" % spec["binding"]
        return text + ". Saved with the document."
    return NOTES[name]


def commands():
    """(dialog title, [(label, macro name, description)]) in toolbar order."""
    return [(toolbar.GROUPS[group][0],
             [(toolbar.label(name), name, describe(name)) for name in toolbar.group_macros(group)])
            for group in toolbar.GROUPS]


def tables(level):
    out = []
    for title, rows in commands():
        out += ["%s %s" % (level, title), "", "| Command | Macro name | What it does |", "|---|---|---|"]
        out += ["| %s | `%s` | %s |" % row for row in rows]
        out.append("")
    return "\n".join(out)


def render():
    """The generated text of both files."""
    macros = ("# Command reference\n\n<!-- Generated by docs/command_reference.py. Do not edit. -->\n\n"
              "Each command is in the toolbar dialog named in its heading, and under Tools > Macros > "
              "Run Macro > My Macros > vistatype_lp > macros when the folder is copied by hand.\n\n"
              "Paragraph commands act at the cursor. Table commands act on the table holding the cursor "
              "unless they say every or first.\n\n" + tables("##"))
    with open(os.path.join(DOCS, "user-guide.md"), encoding="utf-8") as handle:
        guide = handle.read()
    head, rest = guide.split(START)
    guide = head + START + "\n\n" + tables("##") + "\n" + END + rest.split(END)[1]
    return {"macros.md": macros, "user-guide.md": guide}


def main():
    for name, text in render().items():
        with open(os.path.join(DOCS, name), "w", encoding="utf-8") as handle:
            handle.write(text)
        print("wrote", name)


if __name__ == "__main__":
    main()
