---
title: "VistaType Large Print for LibreOffice"
subtitle: "User’s Guide"
---

# Before you start

VistaType prepares Writer documents in large print. **Always work on a copy.** A conversion changes styles, and Writer then discards its undo history, so Edit > Undo cannot reverse it.

You need:

- LibreOffice Writer. The add-on has been tested on Linux with versions 24.2 and 26.8 as noted under “What has been tested”.
- The **Atkinson Hyperlegible Next** font, free under the SIL Open Font License from the Braille Institute and Google Fonts.

# Install

## The font

1. Download Atkinson Hyperlegible Next from Google Fonts or the Braille Institute.
2. Unzip it. Install the files in the static folder. On Linux copy them to `~/.local/share/fonts` and run `fc-cache -f`. On Windows select them, right-click and choose Install.
3. Close and reopen LibreOffice.

If the font is missing, conversion still runs and a message tells you. Writer then shows a substitute font.

## The toolbar

Close LibreOffice, then in a terminal:

```
unopkg add --force vistatype-lp.oxt
```

Use the `unopkg` that belongs to your LibreOffice, for example `/opt/libreoffice26.8/program/unopkg`. You can also use Tools > Extensions > Add in Writer. If you once copied the `vistatype_lp` folder into your profile by hand, delete it first.

If the toolbar does not appear, choose View > Toolbars > VistaType Large Print. To remove the add-on: `unopkg remove org.vistatype.largeprint`.

# Using the toolbar

![The seven pink toolbar buttons](images/toolbar.png){width=5in}

The buttons, from left to right, are Convert, Text cleanup, Paragraph and styles, Page and graphics, Contents and page numbers, Tables and lists, and Tools.

1. Click a button.
2. Choose a command in the list.
3. Press **Run**, or **Close** to do nothing.

![The Text cleanup dialog](images/cleanup-dialog.png){width=4in}

A message saying “Done.” means the command ran. It does not mean something needed changing. Reports show their findings instead.

# Convert your first document

1. Open the document and use File > Save As to make a copy.
2. Click the **Convert** button (the large A).
3. Choose Apply Large Print at the size you want (18 to 42 pt in 2 pt steps), then Run.
4. Read through the whole document. Check headings, tables, pictures and page breaks.
5. Save.

## What a conversion changes

- Font: Atkinson Hyperlegible Next in all paragraph styles, and in body text and tables where a font was applied by hand. Preformatted styles stay fixed-width. Symbol characters keep their symbol fonts.
- Size: body text becomes the size you chose, headings larger. Hand-applied sizes in body text and tables are removed.
- Page: the current page style becomes US Letter with 0.65 inch top and bottom and 0.75 inch side margins, with 120% line spacing in body text.
- Text: the same cleanup as Cleanup Large Print Text.
- Tables: thicker borders and yellow and white bands.
- Colors: the VistaType heading, box, highlight and caption styles (see “Colors”).
- Pictures: oversized ones are shrunk.

It does not remove headers or footers, convert tables or lists, or remove links. Text in frames, headers, footers and footnotes keeps any font or size applied by hand.

# Colors

The colors come from the VistaType Word template.

| What | Color |
|---|---|
| Heading 1 | Unchanged (normally black) |
| Heading 2 | Brown |
| Heading 3 | Green |
| Heading 4 | Violet |
| Heading 5 | Blue |
| Captions | Black on a yellow background |
| Prodnote | Red on a yellow background |
| Print Pg Num | Pink background, black lines above and below |

To color a paragraph, open Styles (F11) and choose a **Box** style (colored border) or a **Para** style (colored background). To color words, choose a **Words** style (highlight) or a **Text** style (colored letters).

## Tables

A conversion gives every table yellow and white bands. The header row is yellow, then rows run yellow, white, yellow, white, as in the Word template. The Tables dialog also offers gray bands, yellow on black, and no color. Black page mode switches tables to yellow on black with white borders.

## Captions and picture descriptions

Text in a caption style gets the yellow background. For a caption typed as ordinary text, click in it and run **Mark this paragraph as a caption**.

A picture’s description (its alternative text) is normally invisible. Run **Show picture descriptions as captions** to type it under each picture in a yellow caption. A conversion does not do this by itself, because it adds text to your document.

## The template

A LargePrintTemplate.ott with these styles is included. **Attach the large-print template** uses yours from the Writer template folder if you saved one there, and the included one otherwise. A template cannot color tables by itself; use a conversion or a table color command.

# Command reference

Paragraph commands act on the paragraph holding the cursor. Table commands act on the table holding the cursor unless they say every or first.

## Convert

Toolbar button: ![Convert icon](images/convert_26.png){width=0.3in}

**Apply Large Print 18pt to 42pt.** Full conversion at the chosen size, in 2 pt steps: 18, 20, 22 and so on up to 42 (see “What a conversion changes”).

**Run Large Print Conversion 18pt.** Same as Apply Large Print 18 pt.

**Run Large Print Conversion 24pt.** Same as Apply Large Print 24 pt.


## Text cleanup

Toolbar button: ![Text cleanup icon](images/cleanup_26.png){width=0.3in}

**Cleanup Large Print Text.** Runs the whole common-error cleanup: tabs, spaces, dashes, hyphens, bullets, fractions, ordinals, small caps, italics (to dashed underline, headings included), white text, ABBYY styles and page tags.

**Collapse repeated underscores.** Turns every run of underscores into one. This also shortens fill-in lines.

**Remove multiple spaces.** Turns repeated spaces into one.

**Replace underlined tabs with underscores.** Underlined tabs become underlined underscores.

**Remove tabs at paragraph edges.** Removes tabs at the start and end of paragraphs.

**Replace tabs with a single space.** Every run of tabs becomes one space, including tabs before page numbers.

**Remove tab and space combinations.** Deletes places where tabs and spaces sit together. No space is left behind.

**Replace manual line breaks with spaces.** Line breaks become spaces.

**Delete zero-width spaces.** Deletes invisible zero-width spaces.

**Replace non-breaking spaces.** Non-breaking spaces become normal spaces.

**Remove spaces before punctuation.** Removes spaces before ? . ! ; : and inside quotes and brackets. Commas are left alone.

**Remove spaces at paragraph edges.** Removes spaces at the start and end of paragraphs.

**Fix hyphen errors.** Removes soft hyphens, doubled hyphens and all spaces around hyphens.

**Put one space on each side of dashes.** One space each side of en and em dashes.

**Delete square bullet characters.** Deletes square bullet characters.

**Expand fraction characters.** Characters such as ½ become 1/2.

**Take ordinals out of superscript.** Superscript st, nd, rd and th become normal text.

**Change small caps to all caps.** Small capitals become full capitals. The typed text is unchanged.

**Change italics to dashed underline.** Italic becomes a dashed underline, headings included.

**Change Strong Emphasis to bold.** The Strong Emphasis character style becomes bold.

**Make white text automatic.** White text becomes the automatic color.

**Fix ABBYY styles.** Renames ABBYY FineReader paragraph styles to standard ones.

**Remove empty paragraphs.** Removes all empty paragraphs.

**Collapse runs of blank paragraphs.** Reduces several blank paragraphs in a row to one. Table cells are not touched.

**End the paragraph after inline pictures.** Starts a new paragraph after each inline picture.

**Remove text boxes and frames.** Moves text out of boxes and frames, between red BELOW and ABOVE markers, then deletes the boxes. Changes layout.

**Remove box bullets, bullets and numbering.** Whole document: removes bullets, turns numbers into typed text, removes tabs, links, single underline and font color.

**Remove spaces around en dashes.** Removes spaces around en dashes.

**Remove spaces around em dashes.** Removes spaces around em dashes.


## Paragraph and styles

Toolbar button: ![Paragraph and styles icon](images/styles_26.png){width=0.3in}

**Apply the VistaType colors to styles.** Creates or recolors the color styles.

**Mark this paragraph as a caption.** Gives the paragraph the Caption style.

**Normalize Large Print Styles.** Imported Body Text styles become the default style, set to 18 pt in the large-print font.

**Set Large Print Styles 18pt to 42pt.** Sets the main styles to the chosen size with larger headings, and all styles to the large-print font. Hand-applied formatting stays.

**Set Selected Text 18pt to 42pt.** Makes the selected text the chosen size. Select text first.

**Toggle keep with next.** On/off: keep this paragraph on the same page as the next.

**Toggle keep lines together.** On/off: do not split this paragraph across pages.

**Toggle page break before.** On/off: start this paragraph on a new page.

**Toggle space after.** On/off: space after the paragraph equal to the large-print size.

**Apply title case.** Capitalizes this paragraph as a title. Hand formatting inside it may be lost.

**Compress linear math in this paragraph.** Removes the spaces from a line of math. Use only on math.

**Set paragraph spacing.** Intended to set paragraph spacing, but the menu passes no values, so it makes no visible change.

**Clear hand-applied font sizes.** Clears sizes applied by hand in body text and tables.

**Remove unused custom styles.** Deletes custom styles that are not VistaType styles. Text using them falls back to the default style.

**Set the VistaType style sizes.** Sets VistaType template styles to one size.

**Set the VistaType heading styles.** Sets heading size, weight and spacing.

**Set the VistaType character spacing.** Widens letter spacing in body styles.

**Set the VistaType list indents.** Sets the indent of List Paragraph text.

**Set the VistaType style borders.** Sets borders on the VistaType box styles.


## Page and graphics

Toolbar button: ![Page and graphics icon](images/page_26.png){width=0.3in}

**Show picture descriptions as captions.** Types each picture’s description under it. Running it again adds nothing.

**Resize Large Print Graphics.** Shrinks pictures larger than 6.9 by 9.5 inches. Never enlarges.

**Apply the large-print page setup.** US Letter portrait with 1 inch margins on every page style. Note: the full conversion uses smaller margins.

**Replace section breaks with page breaks.** Turns page-style changes into plain page breaks.

**Remove all headers and footers.** Deletes all headers and footers and their content.

**Set TOC and print page number tab stops.** Sets right tab stops for contents and print page numbers.

**Black page.** Black page with inverted VistaType styles and tables.

**White page.** White page, normal styles and tables.

**Toggle page color.** Switches between black and white.

**Set the display for large print.** Shows formatting marks and rulers.

**Update fields and indexes.** Updates fields and indexes.

**Anchor every picture as a character.** Anchors every picture as a character.


## Contents and page numbers

Toolbar button: ![Contents and page numbers icon](images/contents_26.png){width=0.3in}

**Clean contents text.** Tidies the selected contents lines. Select them first.

**Format contents page numbers.** WARNING: applies to every paragraph that ends in a number, not only contents lines. Headings such as “Unit 3” are changed too.

**Tag reference page numbers.** Finds lines that are only a page number and tags them with $pg. Review the result.

**Tag this paragraph as a page number.** Puts a red $pg in front of this paragraph.

**Remove this paragraph's page tag.** Removes this paragraph’s $pg tag.

**Start each page tag on its own paragraph.** Starts a new paragraph at each $pg tag.

**Color page tags red.** Colors every $pg red.

**Format tagged page numbers.** Lays out tagged paragraphs as print page number lines.

**Format Print Pg Num paragraphs.** Lays out paragraphs already in the Print Pg Num style.

**Add hidden page numbers to the page number bar.** Adds a light-colored pn after tabs in print page number lines.

**Check page numbers around tables.** Checks page numbers around tables and reports a table at the very top.

**Page tag validation.** Reports tag problems and colors tags red.

**Possible page numbers.** Lists paragraphs that look like page numbers. Changes nothing.

**Tagged page numbers.** Counts tagged paragraphs.


## Tables and lists

Toolbar button: ![Tables and lists icon](images/tables_26.png){width=0.3in}

**Yellow and white bands on every table.** The standard large-print table colors.

**Gray bands on every table.** For gray scale printing.

**Yellow on black bands on every table.** For screen reading on black.

**Remove table colors.** Clears cell backgrounds. Borders stay.

**Fill Empty Large Print Table Cells.** Puts an em dash in empty cells of every table.

**Transpose First Large Print Table.** Swaps rows and columns of the first table. Cell formatting is lost.

**Change automatic numbering to typed text.** Turns automatic numbering into typed text. Refuses, changing nothing, if there are bulleted items.

**Change one-row tables to vertical lists.** Every one-row table becomes a vertical list.

**Table to list.** One paragraph per row, cells separated by dashes. Plain text only.

**Row header table to list.** For tables with a header row: converts to a list with a transcriber note, keeping pictures.

**Row and column header table to list.** For row and column headers: each value is prefixed with its column heading.

**Table to one paragraph per cell.** One paragraph per cell. Plain text only.

**Transpose this table.** Swaps rows and columns. Plain text only.

**Reflow table to 2 columns.** Rearranges the cells into 2 columns. Plain text only.

**Reflow table to 3 columns.** Rearranges the cells into 3 columns. Plain text only.

**Fill empty cells in this table.** Puts an em dash in this table’s empty cells.

**Clean this table's text.** Tidies the text in each cell.

**Repeat the header row.** Repeats the first row on each new page.

**Set up row and column headers.** Applies VistaType list styles for header setup.

**Apply capitals to the first row.** Title case for the first row.

**Apply capitals to the first column.** Title case for the first column.

**Keep table rows with the next.** Keeps cell paragraphs with the next column’s text.

**Anchor this table's pictures as characters.** Anchors pictures in this table as characters.

**Style cell paragraphs and pictures.** Applies list styles to cell text and pictures.

**Insert a transcriber note.** Adds a note after the table saying it was changed into a list.

**Set this table's border weight.** Thicker borders on this table, matched to the text size.

**Set all table border weights.** Thicker borders on every table.

**Remove blank lines before tables.** Removes blank lines above each table.

**Table check.** Reports merged or uneven cells.


## Tools

Toolbar button: ![Tools icon](images/tools_26.png){width=0.3in}

**Inspect Large Print Settings.** Shows the default font, size and page size.

**Insert Counted Fill In Line.** Inserts a 40-character fill-in line at the cursor.

**Replace link labels with their addresses.** Web links become their address as plain text.

**Show every link as its address.** Links show their address and stay clickable.

**Remove links and their formatting.** Removes links and their blue underline. The words stay.

**Insert a fill-in line.** Inserts a fill-in line at the cursor.

**Fill in to the right margin.** Draws a fill-in line to the right margin.

**Attach the large-print template.** Loads styles from LargePrintTemplate.ott in your template folder.

**Attach the template and convert.** Attaches that template, then converts at the current large size (or 18 pt).

**File format check.** Says whether the file format can keep the formatting.


# Problems and answers

**Some text did not get larger.** Its paragraph style may set its own size. Preformatted Text is the usual case. Select the text, choose Default Paragraph Style, and convert again.

**The font looks wrong.** Check that Atkinson Hyperlegible Next is installed and restart LibreOffice.

**“Click inside a table first.”** Put the cursor in a cell, then open the dialog again.

**“Select text before applying a selection-only size change.”** Select the words first.

**An error about a “relative import”.** An old hand-copied folder is being used. Delete it and install the extension.

**Commands appear twice, or old behavior continues.** Delete the hand-copied `vistatype_lp` folder, reinstall the extension and restart LibreOffice.

# What has been tested

Automated tests run every command on a sample document with LibreOffice 24.2 on Linux. They show that commands run, not that every result is correct. The toolbar was checked on screen for the Text cleanup dialog only. An earlier version passed its tests on LibreOffice 26.8; the font change and the toolbar have not been tested there. Windows has not been tested.
