# Macro reference

All entries are under Tools > Macros > Run Macro > My Macros > vistatype_lp > macros.

- **Paragraph** entries act on the paragraph holding the cursor.
- **Table** entries act on the table holding the cursor, except the three that name all tables or the first table.
- Conversions and style setup use Atkinson Hyperlegible Next, except in Preformatted styles.
- Sizes follow the default style when it is 14 pt or more, otherwise 18 pt.
- Entries that remove content (headers and footers, text boxes, empty paragraphs, unused styles) do not ask first. Work on a copy.
- `ListsToText` stops without changes when the document has bulleted items, because Writer gives no label text for them.
- `TocCleanText` needs the table of contents selected first.
- The template entries need `LargePrintTemplate.ott` in your Writer template folder.

## Conversion (original entries)

| Macro | Action |
|---|---|
| `ApplyLargePrint18pt` | Apply Large Print18pt. |
| `ApplyLargePrint24pt` | Apply Large Print24pt. |
| `RunLargePrintConversion18pt` | Run Large Print Conversion18pt. |
| `RunLargePrintConversion24pt` | Run Large Print Conversion24pt. |
| `CleanupLargePrintText` | Cleanup Large Print Text. |
| `NormalizeLargePrintStyles` | Normalize Large Print Styles. |
| `ResizeLargePrintGraphics` | Resize Large Print Graphics. |
| `SetLargePrintStyles18pt` | Set Large Print Styles18pt. |
| `InspectLargePrintSettings` | Inspect Large Print Settings. |
| `SetSelectedText18pt` | Set Selected Text18pt. |
| `FillEmptyLargePrintTableCells` | Fill Empty Large Print Table Cells. |
| `TransposeFirstLargePrintTable` | Transpose First Large Print Table. |
| `InsertCountedFillInLine` | Insert Counted Fill In Line. |

## Text cleanup

| Macro | Action |
|---|---|
| `CleanupCollapseUnderscores` | Collapse repeated underscores. |
| `CleanupMultipleSpaces` | Remove multiple spaces. |
| `CleanupUnderlinedTabs` | Replace underlined tabs with underscores. |
| `CleanupTabsAtParagraphEdges` | Remove tabs at paragraph edges. |
| `CleanupTabsToSpaces` | Replace tabs with a single space. |
| `CleanupTabSpaceCombinations` | Remove tab and space combinations. |
| `CleanupManualLineBreaks` | Replace manual line breaks with spaces. |
| `CleanupZeroWidthSpaces` | Delete zero-width spaces. |
| `CleanupNonbreakingSpaces` | Replace non-breaking spaces. |
| `CleanupSpacesBeforePunctuation` | Remove spaces before punctuation. |
| `CleanupParagraphSpaceErrors` | Remove spaces at paragraph edges. |
| `CleanupHyphenSpacing` | Fix hyphen errors. |
| `CleanupDashSpacingBothSides` | Put one space on each side of dashes. |
| `CleanupSquareBullets` | Delete square bullet characters. |
| `CleanupFractions` | Expand fraction characters. |
| `CleanupOrdinals` | Take ordinals out of superscript. |
| `CleanupSmallCaps` | Change small caps to all caps. |
| `CleanupItalics` | Change italics to dashed underline. |
| `CleanupStrongToBold` | Change Strong Emphasis to bold. |
| `CleanupWhiteText` | Make white text automatic. |
| `CleanupAbbyyStyles` | Fix ABBYY styles. |
| `CleanupEmptyParagraphs` | Remove empty paragraphs. |
| `CleanupBlankParagraphRuns` | Collapse runs of blank paragraphs. |
| `CleanupParagraphAfterImages` | End the paragraph after inline pictures. |
| `CleanupTextBoxesAndFrames` | Remove text boxes and frames. |
| `CleanupBulletsAndNumbering` | Remove box bullets, bullets and numbering. |
| `CleanupEnDashSpacing` | Remove spaces around en dashes. |
| `CleanupEmDashSpacing` | Remove spaces around em dashes. |

## Links

| Macro | Action |
|---|---|
| `LinksShowAddressesAsText` | Replace link labels with their addresses. |
| `LinksShowAddresses` | Show every link as its address. |
| `LinksRemove` | Remove links and their formatting. |

## Paragraph at the cursor

| Macro | Action |
|---|---|
| `ParagraphKeepWithNext` | Toggle keep with next. |
| `ParagraphKeepLinesTogether` | Toggle keep lines together. |
| `ParagraphPageBreakBefore` | Toggle page break before. |
| `ParagraphSpaceAfter` | Toggle space after. |
| `ParagraphTitleCase` | Apply title case. |
| `ParagraphCompressMath` | Compress linear math in this paragraph. |
| `ParagraphFixSpacing` | Set paragraph spacing. |

## Styles

| Macro | Action |
|---|---|
| `StylesResetDirectFontSizes` | Clear hand-applied font sizes. |
| `StylesRemoveUnused` | Remove unused custom styles. |
| `StylesUnifiedSizes` | Set the VistaType style sizes. |
| `StylesHeadings` | Set the VistaType heading styles. |
| `StylesCharacterSpacing` | Set the VistaType character spacing. |
| `StylesListIndents` | Set the VistaType list indents. |
| `StylesBorders` | Set the VistaType style borders. |

## Page

| Macro | Action |
|---|---|
| `PageSetup` | Apply the large-print page setup. |
| `PageBreaksFromSections` | Replace section breaks with page breaks. |
| `PageRemoveHeadersAndFooters` | Remove all headers and footers. |
| `PageTabStops` | Set TOC and print page number tab stops. |
| `PageBlack` | Black page. |
| `PageWhite` | White page. |
| `PageToggleColor` | Toggle page color. |
| `PageDisplayForLargePrint` | Set the display for large print. |
| `PageRefresh` | Update fields and indexes. |

## Graphics

| Macro | Action |
|---|---|
| `GraphicsInline` | Anchor every picture as a character. |

## Contents

| Macro | Action |
|---|---|
| `TocCleanText` | Clean contents text. |
| `TocFormatPageNumbers` | Format contents page numbers. |

## Reference page numbers

| Macro | Action |
|---|---|
| `RefPagesAutoTag` | Tag reference page numbers. |
| `RefPagesTagParagraph` | Tag this paragraph as a page number. |
| `RefPagesRemoveTag` | Remove this paragraph's page tag. |
| `RefPagesTagsOnOwnParagraph` | Start each page tag on its own paragraph. |
| `RefPagesColorTags` | Color page tags red. |
| `RefPagesFormatTagged` | Format tagged page numbers. |
| `RefPagesFormatStyled` | Format Print Pg Num paragraphs. |
| `RefPagesHiddenNumber` | Add hidden page numbers to the page number bar. |
| `RefPagesFixAroundTables` | Check page numbers around tables. |
| `RefPagesValidate` | Page tag validation. |
| `RefPagesFindCandidates` | Possible page numbers. |
| `RefPagesCount` | Tagged page numbers. |

## Fill-in lines

| Macro | Action |
|---|---|
| `InsertFillInLine` | Insert a fill-in line. |
| `InsertFillInToMargin` | Fill in to the right margin. |

## Lists

| Macro | Action |
|---|---|
| `ListsToText` | Change automatic numbering to typed text. |
| `ListsHorizontalToVertical` | Change one-row tables to vertical lists. |

## Tables

| Macro | Action |
|---|---|
| `TableToAccessibleList` | Table to list. |
| `TableRowHeaderToList` | Row header table to list. |
| `TableRowColumnHeaderToList` | Row and column header table to list. |
| `TableToColumnText` | Table to one paragraph per cell. |
| `TableTranspose` | Transpose this table. |
| `TableReflowTwoColumns` | Reflow table to 2 columns. |
| `TableReflowThreeColumns` | Reflow table to 3 columns. |
| `TableFillEmptyCells` | Fill empty cells in this table. |
| `TableCleanText` | Clean this table's text. |
| `TableRepeatHeaderRow` | Repeat the header row. |
| `TableHeaderSetup` | Set up row and column headers. |
| `TableCaseFirstRow` | Apply capitals to the first row. |
| `TableCaseFirstColumn` | Apply capitals to the first column. |
| `TableKeepTogether` | Keep table rows with the next. |
| `TablePicturesInline` | Anchor this table's pictures as characters. |
| `TableStyleCellsAndPictures` | Style cell paragraphs and pictures. |
| `TableTranscriberNote` | Insert a transcriber note. |
| `TableBorderWeight` | Set this table's border weight. |
| `TableAllBorderWeights` | Set all table border weights. |
| `TableRemoveBlankLinesBefore` | Remove blank lines before tables. |
| `TableCheckIntegrity` | Table check. |

## Template and checks

| Macro | Action |
|---|---|
| `TemplateAttach` | Attach the large-print template. |
| `TemplateAttachAndConvert` | Attach the template and convert. |
| `ReportCompatibility` | File format check. |
