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

Get `vistatype-lp.oxt` (build it as described in “Building the extension”, or use a copy given to you). Keep that exact file name: the buttons stop working if it is renamed. Close LibreOffice, then in a terminal:

```
unopkg add --force built-extension/vistatype-lp.oxt
unopkg list org.vistatype.largeprint
```

Use the `unopkg` that belongs to your LibreOffice, for example `/opt/libreoffice26.8/program/unopkg`. You can also use Tools > Extensions > Add in Writer. Java warnings printed by `unopkg` are not errors. If you once copied the `vistatype_lp` folder into your profile by hand, delete it first.

If the toolbar does not appear, choose View > Toolbars > VistaType Large Print. To remove the add-on: `unopkg remove org.vistatype.largeprint`.

# Building the extension

From the `LibreOffice` folder of the source code, with Python 3:

```
python3 extension/build_extension.py
```

The file is written to `built-extension/vistatype-lp.oxt`. No other software is needed to build it.

# Using the toolbar

![The seven pink toolbar buttons](images/toolbar.png){width=5in}

The buttons, from left to right, are Convert, Text cleanup, Paragraph and styles, Page and graphics, Contents and page numbers, Tables and lists, and Tools.

1. Click a button.
2. Choose a command in the list.
3. Press **Run**, or **Close** to do nothing.

![The Text cleanup dialog](images/cleanup-dialog.png){width=4in}

A message saying “Done.” means the command ran. It does not mean something needed changing. Reports show their findings instead.

# One step: Prepare Document

Set the page size first if you want to change it (see “Page size and margins”). Then click **Convert** and choose **Do everything at** your size, 18 to 42 pt. In one run it:

1. Tags lines that are only a page number (12, iv, 3-4, A12).
2. Does the full conversion: cleanup, font, sizes, colors, striped tables, pictures and page number bars.
3. Types picture descriptions under pictures that have one.
4. Repeats each table’s first row on new pages, and updates contents and fields.

It does not change page size, margins or binding. A message then says how many page numbers it tagged. **Look through them:** a line that is only a number, such as a math answer, is treated as a page number. Page numbers inside table cells are not tagged automatically.

It does not turn tables or lists into other forms, format contents lines, or remove headers and footers.

# Convert your first document

1. Open the document and use File > Save As to make a copy.
2. Click the **Convert** button (the large A).
3. Choose Apply Large Print at the size you want (18 to 42 pt in 2 pt steps), then Run.
4. Read through the whole document. Check headings, tables, pictures and page breaks.
5. Save.

## What a conversion changes

- Font: Atkinson Hyperlegible Next in all paragraph styles, and in body text and tables where a font was applied by hand. Preformatted styles stay fixed-width but take the large size. Symbol characters keep their symbol fonts.
- Size: body text becomes the size you chose, headings larger. No paragraph style is left smaller than that size or italic: captions, footnotes, endnotes, comments, preformatted text and tables all use it. Hand-applied sizes are removed, including in footnotes, frames, headers and footers.
- Page: your chosen page size if you set one; otherwise US Letter with 0.65 inch top and bottom and 0.75 inch side margins. Body text gets 120% line spacing.
- Page numbers: every $pg line becomes a page number bar.
- Text: the same cleanup as Cleanup Large Print Text.
- Tables: thicker borders and yellow and white bands.
- Colors: the VistaType heading, box, highlight and caption styles (see “Colors”).
- Pictures: oversized ones are shrunk.

It does not remove headers or footers, convert tables or lists, or remove links. Text in frames, headers, footers and footnotes keeps any font applied by hand.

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

# Page size and margins

Open **Page and graphics** (or Macros) and choose a command beginning **Page size**. Do this before or after converting. The choice is saved with the document and later conversions keep it.

## Letter paper (8.5 × 11 in)

Choose 1 inch, 0.75 inch or 0.5 inch margins. The **bound** versions are book style for binding or binders: margins mirror between facing pages, and a binding margin of half the margin width is added to the inside edge.

| Margins | Outside, top, bottom | Inside when bound |
|---|---|---|
| 1 in | 1 in | 1.5 in |
| 0.75 in | 0.75 in | 1.125 in |
| 0.5 in | 0.5 in | 0.75 in |

## Tablets

Each tablet has a portrait and a landscape command, with 0.2 inch margins. The page is the physical size of the screen, shown here in portrait.

| Tablet | Page size |
|---|---|
| IPad mini (A20 Pro) | 4.64 × 7.10 in |
| IPad and iPad Air 11-inch | 6.21 × 8.94 in |
| IPad Pro 11-inch (M5) | 6.32 × 9.17 in |
| IPad Air 13-inch | 7.76 × 10.35 in |
| IPad Pro 13-inch (M5) | 7.82 × 10.42 in |
| Older 9.7-inch tablet | 5.82 × 7.76 in |
| Older 10.1-inch tablet | 5.33 × 8.52 in |
| Older 10.2-inch tablet | 6.14 × 8.18 in |
| Older 10.5-inch tablet | 6.32 × 8.42 in |
| Older 11-inch tablet | 6.30 × 9.01 in |

Changing the size refits page number bars and contents tabs, shrinks pictures that no longer fit and narrows tables that are too wide. Pictures already shrunk do not grow again when you return to a larger page. Check page breaks and wide tables after changing size.

# Print page numbers

Type **$pg 12** where the print page begins, or use the tagging commands. A tag inside a sentence is moved to its own line, and only the first word after $pg is taken as the page number, so write numbers without spaces (12, iv, A-3). A conversion turns every such line into a pink bar from margin to margin, with the number at the far left and far right. Before the right-hand number is a “pn” in the same pink as the bar: you cannot see it, but you can search a PDF for “pn12” to go to page 12. Running it again also repairs bars made by earlier versions.

Once a line has become a bar it no longer has a $pg tag, so run validation and counting before converting.

# Command reference

Commands are listed by the toolbar dialog that holds them. Paragraph commands act on the paragraph holding the cursor. Table commands act on the table holding the cursor unless they say every or first.

<!-- commands:start -->

## Convert

| Command | Macro name | What it does |
|---|---|---|
| Do everything at 18 pt (tag page numbers, style, stripe tables) | `PrepareDocument18pt` | Everything at 18 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 20 pt (tag page numbers, style, stripe tables) | `PrepareDocument20pt` | Everything at 20 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 22 pt (tag page numbers, style, stripe tables) | `PrepareDocument22pt` | Everything at 22 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 24 pt (tag page numbers, style, stripe tables) | `PrepareDocument24pt` | Everything at 24 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 26 pt (tag page numbers, style, stripe tables) | `PrepareDocument26pt` | Everything at 26 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 28 pt (tag page numbers, style, stripe tables) | `PrepareDocument28pt` | Everything at 28 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 30 pt (tag page numbers, style, stripe tables) | `PrepareDocument30pt` | Everything at 30 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 32 pt (tag page numbers, style, stripe tables) | `PrepareDocument32pt` | Everything at 32 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 34 pt (tag page numbers, style, stripe tables) | `PrepareDocument34pt` | Everything at 34 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 36 pt (tag page numbers, style, stripe tables) | `PrepareDocument36pt` | Everything at 36 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 38 pt (tag page numbers, style, stripe tables) | `PrepareDocument38pt` | Everything at 38 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 40 pt (tag page numbers, style, stripe tables) | `PrepareDocument40pt` | Everything at 40 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Do everything at 42 pt (tag page numbers, style, stripe tables) | `PrepareDocument42pt` | Everything at 42 pt: tags page numbers, converts, stripes tables, shows picture descriptions, repeats table headers. Page size is not changed. |
| Apply Large Print 18pt | `ApplyLargePrint18pt` | Full conversion at 18 pt. |
| Apply Large Print 20pt | `ApplyLargePrint20pt` | Full conversion at 20 pt. |
| Apply Large Print 22pt | `ApplyLargePrint22pt` | Full conversion at 22 pt. |
| Apply Large Print 24pt | `ApplyLargePrint24pt` | Full conversion at 24 pt. |
| Apply Large Print 26pt | `ApplyLargePrint26pt` | Full conversion at 26 pt. |
| Apply Large Print 28pt | `ApplyLargePrint28pt` | Full conversion at 28 pt. |
| Apply Large Print 30pt | `ApplyLargePrint30pt` | Full conversion at 30 pt. |
| Apply Large Print 32pt | `ApplyLargePrint32pt` | Full conversion at 32 pt. |
| Apply Large Print 34pt | `ApplyLargePrint34pt` | Full conversion at 34 pt. |
| Apply Large Print 36pt | `ApplyLargePrint36pt` | Full conversion at 36 pt. |
| Apply Large Print 38pt | `ApplyLargePrint38pt` | Full conversion at 38 pt. |
| Apply Large Print 40pt | `ApplyLargePrint40pt` | Full conversion at 40 pt. |
| Apply Large Print 42pt | `ApplyLargePrint42pt` | Full conversion at 42 pt. |
| Run Large Print Conversion 18pt | `RunLargePrintConversion18pt` | Same as Apply Large Print 18 pt. |
| Run Large Print Conversion 24pt | `RunLargePrintConversion24pt` | Same as Apply Large Print 24 pt. |

## Text cleanup

| Command | Macro name | What it does |
|---|---|---|
| Cleanup Large Print Text | `CleanupLargePrintText` | Runs the whole common-error cleanup: tabs, spaces, dashes, hyphens, bullets, fractions, ordinals, small caps, italics (to dashed underline, headings included), white text, ABBYY styles and page tags. |
| Collapse repeated underscores | `CleanupCollapseUnderscores` | Turns every run of underscores into one. This also shortens fill-in lines. |
| Remove multiple spaces | `CleanupMultipleSpaces` | Turns repeated spaces into one. |
| Replace underlined tabs with underscores | `CleanupUnderlinedTabs` | Underlined tabs become underlined underscores. |
| Remove tabs at paragraph edges | `CleanupTabsAtParagraphEdges` | Removes tabs at the start and end of paragraphs. |
| Replace tabs with a single space | `CleanupTabsToSpaces` | Every run of tabs becomes one space, including tabs before page numbers. |
| Remove tab and space combinations | `CleanupTabSpaceCombinations` | Deletes places where tabs and spaces sit together. No space is left behind. |
| Replace manual line breaks with spaces | `CleanupManualLineBreaks` | Line breaks become spaces. |
| Delete zero-width spaces | `CleanupZeroWidthSpaces` | Deletes invisible zero-width spaces. |
| Replace non-breaking spaces | `CleanupNonbreakingSpaces` | Non-breaking spaces become normal spaces. |
| Remove spaces before punctuation | `CleanupSpacesBeforePunctuation` | Removes spaces before ? . ! ; : and inside quotes and brackets. Commas are left alone. |
| Remove spaces at paragraph edges | `CleanupParagraphSpaceErrors` | Removes spaces at the start and end of paragraphs. |
| Fix hyphen errors | `CleanupHyphenSpacing` | Removes soft hyphens, doubled hyphens and all spaces around hyphens. |
| Put one space on each side of dashes | `CleanupDashSpacingBothSides` | One space each side of en and em dashes. |
| Delete square bullet characters | `CleanupSquareBullets` | Deletes square bullet characters. |
| Expand fraction characters | `CleanupFractions` | Characters such as ½ become 1/2. |
| Take ordinals out of superscript | `CleanupOrdinals` | Superscript st, nd, rd and th become normal text. |
| Change small caps to all caps | `CleanupSmallCaps` | Small capitals become full capitals. The typed text is unchanged. |
| Change italics to dashed underline | `CleanupItalics` | Italic becomes a dashed underline, headings included. |
| Change Strong Emphasis to bold | `CleanupStrongToBold` | The Strong Emphasis character style becomes bold. |
| Make white text automatic | `CleanupWhiteText` | White text becomes the automatic color. |
| Fix ABBYY styles | `CleanupAbbyyStyles` | Renames ABBYY FineReader paragraph styles to standard ones. |
| Remove empty paragraphs | `CleanupEmptyParagraphs` | Removes all empty paragraphs. |
| Collapse runs of blank paragraphs | `CleanupBlankParagraphRuns` | Reduces several blank paragraphs in a row to one. Table cells are not touched. |
| End the paragraph after inline pictures | `CleanupParagraphAfterImages` | Starts a new paragraph after each inline picture. |
| Remove text boxes and frames | `CleanupTextBoxesAndFrames` | Moves text out of boxes and frames, between red BELOW and ABOVE markers, then deletes the boxes. Changes layout. |
| Remove box bullets, bullets and numbering | `CleanupBulletsAndNumbering` | Whole document: removes bullets, turns numbers into typed text, removes tabs, links, single underline and font color. |
| Remove spaces around en dashes | `CleanupEnDashSpacing` | Removes spaces around en dashes. |
| Remove spaces around em dashes | `CleanupEmDashSpacing` | Removes spaces around em dashes. |

## Paragraph and styles

| Command | Macro name | What it does |
|---|---|---|
| Normalize Large Print Styles | `NormalizeLargePrintStyles` | Imported Body Text styles become the default style, set to 18 pt in the large-print font. |
| Set Large Print Styles 18pt | `SetLargePrintStyles18pt` | Sets the styles to 18 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 20pt | `SetLargePrintStyles20pt` | Sets the styles to 20 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 22pt | `SetLargePrintStyles22pt` | Sets the styles to 22 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 24pt | `SetLargePrintStyles24pt` | Sets the styles to 24 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 26pt | `SetLargePrintStyles26pt` | Sets the styles to 26 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 28pt | `SetLargePrintStyles28pt` | Sets the styles to 28 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 30pt | `SetLargePrintStyles30pt` | Sets the styles to 30 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 32pt | `SetLargePrintStyles32pt` | Sets the styles to 32 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 34pt | `SetLargePrintStyles34pt` | Sets the styles to 34 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 36pt | `SetLargePrintStyles36pt` | Sets the styles to 36 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 38pt | `SetLargePrintStyles38pt` | Sets the styles to 38 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 40pt | `SetLargePrintStyles40pt` | Sets the styles to 40 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Large Print Styles 42pt | `SetLargePrintStyles42pt` | Sets the styles to 42 pt (headings larger) in the large-print font. Hand-applied formatting stays. |
| Set Selected Text 18pt | `SetSelectedText18pt` | Makes the selected text 18 pt. Select text first. |
| Set Selected Text 20pt | `SetSelectedText20pt` | Makes the selected text 20 pt. Select text first. |
| Set Selected Text 22pt | `SetSelectedText22pt` | Makes the selected text 22 pt. Select text first. |
| Set Selected Text 24pt | `SetSelectedText24pt` | Makes the selected text 24 pt. Select text first. |
| Set Selected Text 26pt | `SetSelectedText26pt` | Makes the selected text 26 pt. Select text first. |
| Set Selected Text 28pt | `SetSelectedText28pt` | Makes the selected text 28 pt. Select text first. |
| Set Selected Text 30pt | `SetSelectedText30pt` | Makes the selected text 30 pt. Select text first. |
| Set Selected Text 32pt | `SetSelectedText32pt` | Makes the selected text 32 pt. Select text first. |
| Set Selected Text 34pt | `SetSelectedText34pt` | Makes the selected text 34 pt. Select text first. |
| Set Selected Text 36pt | `SetSelectedText36pt` | Makes the selected text 36 pt. Select text first. |
| Set Selected Text 38pt | `SetSelectedText38pt` | Makes the selected text 38 pt. Select text first. |
| Set Selected Text 40pt | `SetSelectedText40pt` | Makes the selected text 40 pt. Select text first. |
| Set Selected Text 42pt | `SetSelectedText42pt` | Makes the selected text 42 pt. Select text first. |
| Toggle keep with next | `ParagraphKeepWithNext` | On/off: keep this paragraph on the same page as the next. |
| Toggle keep lines together | `ParagraphKeepLinesTogether` | On/off: do not split this paragraph across pages. |
| Toggle page break before | `ParagraphPageBreakBefore` | On/off: start this paragraph on a new page. |
| Toggle space after | `ParagraphSpaceAfter` | On/off: space after the paragraph equal to the large-print size. |
| Apply title case | `ParagraphTitleCase` | Capitalizes this paragraph as a title. Hand formatting inside it may be lost. |
| Compress linear math in this paragraph | `ParagraphCompressMath` | Removes the spaces from a line of math. Use only on math. |
| Set paragraph spacing | `ParagraphFixSpacing` | Intended to set paragraph spacing, but passes no values, so nothing visibly changes. |
| Clear hand-applied font sizes | `StylesResetDirectFontSizes` | Clears sizes applied by hand in body text and tables. |
| Remove unused custom styles | `StylesRemoveUnused` | Deletes custom styles that are not VistaType styles. Text using them falls back to the default style. |
| Set the VistaType style sizes | `StylesUnifiedSizes` | Sets VistaType template styles to one size. |
| Set the VistaType heading styles | `StylesHeadings` | Sets heading size, weight and spacing. |
| Set the VistaType character spacing | `StylesCharacterSpacing` | Widens letter spacing in body styles. |
| Set the VistaType list indents | `StylesListIndents` | Sets the indent of List Paragraph text. |
| Set the VistaType style borders | `StylesBorders` | Sets borders on the VistaType box styles. |
| Apply the VistaType colors to styles | `StylesVistaTypeColors` | Creates or recolors the VistaType heading, box, highlight and caption styles. |
| Mark this paragraph as a caption | `ParagraphMarkAsCaption` | Gives this paragraph the Caption style (yellow background). |

## Page and graphics

| Command | Macro name | What it does |
|---|---|---|
| Resize Large Print Graphics | `ResizeLargePrintGraphics` | Shrinks pictures larger than 6.9 by 9.5 inches. Never enlarges. |
| Apply the large-print page setup | `PageSetup` | US Letter portrait with 1 inch margins on every page style. It is not remembered; use a “Page size” command instead. |
| Replace section breaks with page breaks | `PageBreaksFromSections` | Turns page-style changes into plain page breaks. |
| Remove all headers and footers | `PageRemoveHeadersAndFooters` | Deletes all headers and footers and their content. |
| Set TOC and print page number tab stops | `PageTabStops` | Sets right tab stops for contents and print page numbers. |
| Black page | `PageBlack` | Black page with inverted VistaType styles and tables. |
| White page | `PageWhite` | White page, normal styles and tables. |
| Toggle page color | `PageToggleColor` | Switches between black and white. |
| Set the display for large print | `PageDisplayForLargePrint` | Shows formatting marks and rulers. |
| Update fields and indexes | `PageRefresh` | Updates fields and indexes. |
| Anchor every picture as a character | `GraphicsInline` | Anchors every picture as a character. |
| Show picture descriptions as captions | `GraphicsShowDescriptions` | Types each picture’s description under it as a yellow caption. Running it again adds nothing. |
| Page size: letter, 1 inch margins | `PageLetter1Inch` | Page 8.50 x 11.00 in, 1 in margins. Saved with the document. |
| Page size: letter, 1 inch margins, bound with mirrored margins | `PageLetter1InchBound` | Page 8.50 x 11.00 in, 1 in margins, mirrored, plus a 0.5 in binding margin on the inside. Saved with the document. |
| Page size: letter, 0.75 inch margins | `PageLetter075Inch` | Page 8.50 x 11.00 in, 0.75 in margins. Saved with the document. |
| Page size: letter, 0.75 inch margins, bound with mirrored margins | `PageLetter075InchBound` | Page 8.50 x 11.00 in, 0.75 in margins, mirrored, plus a 0.375 in binding margin on the inside. Saved with the document. |
| Page size: letter, 0.5 inch margins | `PageLetterHalfInch` | Page 8.50 x 11.00 in, 0.5 in margins. Saved with the document. |
| Page size: letter, 0.5 inch margins, bound with mirrored margins | `PageLetterHalfInchBound` | Page 8.50 x 11.00 in, 0.5 in margins, mirrored, plus a 0.25 in binding margin on the inside. Saved with the document. |
| Page size: iPad mini (A20 Pro), portrait | `PageIpadMiniPortrait` | Page 4.64 x 7.10 in, 0.2 in margins. Saved with the document. |
| Page size: iPad mini (A20 Pro), landscape | `PageIpadMiniLandscape` | Page 7.10 x 4.64 in, 0.2 in margins. Saved with the document. |
| Page size: iPad and iPad Air 11-inch, portrait | `PageIpad11Portrait` | Page 6.21 x 8.94 in, 0.2 in margins. Saved with the document. |
| Page size: iPad and iPad Air 11-inch, landscape | `PageIpad11Landscape` | Page 8.94 x 6.21 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Pro 11-inch (M5), portrait | `PageIpadPro11Portrait` | Page 6.32 x 9.17 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Pro 11-inch (M5), landscape | `PageIpadPro11Landscape` | Page 9.17 x 6.32 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Air 13-inch, portrait | `PageIpadAir13Portrait` | Page 7.76 x 10.35 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Air 13-inch, landscape | `PageIpadAir13Landscape` | Page 10.35 x 7.76 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Pro 13-inch (M5), portrait | `PageIpadPro13Portrait` | Page 7.82 x 10.42 in, 0.2 in margins. Saved with the document. |
| Page size: iPad Pro 13-inch (M5), landscape | `PageIpadPro13Landscape` | Page 10.42 x 7.82 in, 0.2 in margins. Saved with the document. |
| Page size: older 9.7-inch tablet, portrait | `PageTablet97Portrait` | Page 5.82 x 7.76 in, 0.2 in margins. Saved with the document. |
| Page size: older 9.7-inch tablet, landscape | `PageTablet97Landscape` | Page 7.76 x 5.82 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.1-inch tablet, portrait | `PageTablet101Portrait` | Page 5.33 x 8.52 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.1-inch tablet, landscape | `PageTablet101Landscape` | Page 8.52 x 5.33 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.2-inch tablet, portrait | `PageTablet102Portrait` | Page 6.14 x 8.18 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.2-inch tablet, landscape | `PageTablet102Landscape` | Page 8.18 x 6.14 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.5-inch tablet, portrait | `PageTablet105Portrait` | Page 6.32 x 8.42 in, 0.2 in margins. Saved with the document. |
| Page size: older 10.5-inch tablet, landscape | `PageTablet105Landscape` | Page 8.42 x 6.32 in, 0.2 in margins. Saved with the document. |
| Page size: older 11-inch tablet, portrait | `PageTablet11Portrait` | Page 6.30 x 9.01 in, 0.2 in margins. Saved with the document. |
| Page size: older 11-inch tablet, landscape | `PageTablet11Landscape` | Page 9.01 x 6.30 in, 0.2 in margins. Saved with the document. |

## Contents and page numbers

| Command | Macro name | What it does |
|---|---|---|
| Clean contents text | `TocCleanText` | Tidies the selected contents lines. Select them first. |
| Format contents page numbers | `TocFormatPageNumbers` | WARNING: applies to every paragraph that ends in a number, not only contents lines. Headings such as “Unit 3” are changed too. |
| Tag reference page numbers | `RefPagesAutoTag` | Finds lines that are only a page number and tags them with $pg. Review the result. |
| Tag this paragraph as a page number | `RefPagesTagParagraph` | Puts a red $pg in front of this paragraph. |
| Remove this paragraph's page tag | `RefPagesRemoveTag` | Removes this paragraph’s $pg tag. |
| Start each page tag on its own paragraph | `RefPagesTagsOnOwnParagraph` | Starts a new paragraph at each $pg tag. |
| Color page tags red | `RefPagesColorTags` | Colors every $pg red. |
| Format tagged page numbers | `RefPagesFormatTagged` | Turns every $pg line into a pink bar with the page number at both margins. |
| Format Print Pg Num paragraphs | `RefPagesFormatStyled` | Same as formatting tagged page numbers; also rebuilds existing bars. |
| Add hidden page numbers to the page number bar | `RefPagesHiddenNumber` | Same as formatting tagged page numbers; repairs a visible “pn”. |
| Check page numbers around tables | `RefPagesFixAroundTables` | Checks page numbers around tables and reports a table at the very top. |
| Page tag validation | `RefPagesValidate` | Reports tag problems and colors tags red. |
| Possible page numbers | `RefPagesFindCandidates` | Lists paragraphs that look like page numbers. Changes nothing. |
| Tagged page numbers | `RefPagesCount` | Counts tagged paragraphs. |

## Tables and lists

| Command | Macro name | What it does |
|---|---|---|
| Fill Empty Large Print Table Cells | `FillEmptyLargePrintTableCells` | Puts an em dash in empty cells of every table. |
| Transpose First Large Print Table | `TransposeFirstLargePrintTable` | Swaps rows and columns of the first table. Cell formatting is lost. |
| Change automatic numbering to typed text | `ListsToText` | Turns automatic numbering into typed text. Refuses, changing nothing, if there are bulleted items. |
| Change one-row tables to vertical lists | `ListsHorizontalToVertical` | Every one-row table becomes a vertical list. |
| Table to list | `TableToAccessibleList` | One paragraph per row, cells separated by dashes. Plain text only. |
| Row header table to list | `TableRowHeaderToList` | For tables with a header row: converts to a list with a transcriber note, keeping pictures. |
| Row and column header table to list | `TableRowColumnHeaderToList` | For row and column headers: each value is prefixed with its column heading. |
| Table to one paragraph per cell | `TableToColumnText` | One paragraph per cell. Plain text only. |
| Transpose this table | `TableTranspose` | Swaps rows and columns. Plain text only. |
| Reflow table to 2 columns | `TableReflowTwoColumns` | Rearranges the cells into 2 columns. Plain text only. |
| Reflow table to 3 columns | `TableReflowThreeColumns` | Rearranges the cells into 3 columns. Plain text only. |
| Fill empty cells in this table | `TableFillEmptyCells` | Puts an em dash in this table’s empty cells. |
| Clean this table's text | `TableCleanText` | Tidies the text in each cell. |
| Repeat the header row | `TableRepeatHeaderRow` | Repeats the first row on each new page. |
| Set up row and column headers | `TableHeaderSetup` | Applies VistaType list styles for header setup. |
| Apply capitals to the first row | `TableCaseFirstRow` | Title case for the first row. |
| Apply capitals to the first column | `TableCaseFirstColumn` | Title case for the first column. |
| Keep table rows with the next | `TableKeepTogether` | Keeps cell paragraphs with the next column’s text. |
| Anchor this table's pictures as characters | `TablePicturesInline` | Anchors pictures in this table as characters. |
| Style cell paragraphs and pictures | `TableStyleCellsAndPictures` | Applies list styles to cell text and pictures. |
| Insert a transcriber note | `TableTranscriberNote` | Adds a note after the table saying it was changed into a list. |
| Set this table's border weight | `TableBorderWeight` | Thicker borders on this table, matched to the text size. |
| Set all table border weights | `TableAllBorderWeights` | Thicker borders on every table. |
| Remove blank lines before tables | `TableRemoveBlankLinesBefore` | Removes blank lines above each table. |
| Table check | `TableCheckIntegrity` | Reports merged or uneven cells. |
| Yellow and white bands on every table | `TableColorYellowOnWhite` | Yellow and white bands on every table. |
| Gray bands on every table | `TableColorGrayScale` | Gray bands on every table. |
| Yellow on black bands on every table | `TableColorYellowOnBlack` | Yellow and black bands, white borders, on every table. |
| Remove table colors | `TableColorRemove` | Removes cell colors. Borders stay. |

## Tools

| Command | Macro name | What it does |
|---|---|---|
| Inspect Large Print Settings | `InspectLargePrintSettings` | Shows the default font, size and page size. |
| Insert Counted Fill In Line | `InsertCountedFillInLine` | Inserts a 40-character fill-in line at the cursor. |
| Replace link labels with their addresses | `LinksShowAddressesAsText` | Web links become their address as plain text. |
| Show every link as its address | `LinksShowAddresses` | Links show their address and stay clickable. |
| Remove links and their formatting | `LinksRemove` | Removes links and their blue underline. The words stay. |
| Insert a fill-in line | `InsertFillInLine` | Inserts a fill-in line at the cursor. |
| Fill in to the right margin | `InsertFillInToMargin` | Draws a fill-in line to the right margin. |
| Attach the large-print template | `TemplateAttach` | Loads styles from LargePrintTemplate.ott in your template folder. |
| Attach the template and convert | `TemplateAttachAndConvert` | Attaches that template, then converts at the current large size (or 18 pt). |
| File format check | `ReportCompatibility` | Says whether the file format can keep the formatting. |

<!-- commands:end -->

# Apache OpenOffice

An experimental build for Apache OpenOffice 4.1 is in the OpenOffice folder of the source code. It has the same commands but has not been tried inside Apache OpenOffice. See its README before using it.

# Problems and answers

**Some text did not get larger.** Run the conversion again. If it is inside a drawing shape or an embedded object, resize it by hand.

**The font looks wrong.** Check that Atkinson Hyperlegible Next is installed and restart LibreOffice.

**“Click inside a table first.”** Put the cursor in a cell, then open the dialog again.

**“Select text before applying a selection-only size change.”** Select the words first.

**Every button reports a KeyError for “vistatype-lp.oxt”.** The extension was installed from a renamed file. Remove it, give the file that exact name and add it again.

**An error about a “relative import”.** An old hand-copied folder is being used. Delete it and install the extension.

**Commands appear twice, or old behavior continues.** Delete the hand-copied `vistatype_lp` folder, reinstall the extension and restart LibreOffice.

# What has been tested

Automated tests run every command on a sample document with LibreOffice 24.2 on Linux. They show that commands run, not that every result is correct. The toolbar was checked on screen for the Text cleanup dialog only. An earlier version passed its tests on LibreOffice 26.8; the font change and the toolbar have not been tested there. Windows has not been tested.
