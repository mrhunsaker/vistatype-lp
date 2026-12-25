# Manual macro test

Test document: `tests/fixtures/macro-test.odt`. Rebuild it from `LibreOffice/` with
`python3 tests/fixtures/make_test_document.py`.

Run each macro from Tools > Macros > Run Macro on a **fresh copy**. The macros show no message when they
finish, so check the document.

| Macro | What to check |
|---|---|
| `ApplyLargePrint18pt`, `RunLargePrintConversion18pt` | Body text and tables become 18 pt, headings larger, page becomes US Letter, the text cleanup below is applied, table borders thicken and the picture shrinks. |
| `ApplyLargePrint24pt`, `RunLargePrintConversion24pt` | The same at 24 pt. |
| `CleanupLargePrintText` | Section 3: extra spaces, edge tabs, non-breaking and zero-width spaces, square bullets and soft hyphens go; fractions become `1/2` and so on; ordinals leave superscript; small caps become capitals; italics become a dashed underline; white text becomes visible; the underlined tab becomes an underscore; `$pg 12` gets a paragraph of its own, with the text before and after it in separate paragraphs. The imported ABBYY styles become standard styles. |
| `NormalizeLargePrintStyles` | The "Text body paragraph" line changes to the default style; default text becomes 18 pt. |
| `ResizeLargePrintGraphics` | The 9 inch picture shrinks to 6.9 inches. |
| `SetLargePrintStyles18pt` | Default, body, list and heading styles get the large-print font and sizes. |
| `InspectLargePrintSettings` | Nothing changes; a message box shows the settings. |
| `SetSelectedText18pt` | Select a sentence first: only it becomes 18 pt. With no selection, an error asking you to select text is expected. |
| `FillEmptyLargePrintTableCells` | The three empty cells in the second table get a dash. |
| `TransposeFirstLargePrintTable` | The first table's rows and columns swap. |
| `InsertCountedFillInLine` | Click after "Name:" first: a 40-character fill-in line appears. |

## Page size and page numbers

Type `$pg 12` on its own line, choose a bound letter layout and convert. Check the pink bar reaches both margins,
shows 12 at each end with no visible `pn`, and that the inside margin alternates between facing pages.

## Colors

After a conversion: Heading 2 brown, 3 green, 4 violet, 5 blue; tables banded yellow and white; the figure caption
yellow. `GraphicsShowDescriptions` adds a yellow description under the picture. `PageBlack` gives yellow on black
tables with white borders.

## Sizes

Apply, style and selected-text commands exist for every even size from 18 to 42 pt. Spot-check a middle and the
largest size, watching headings, tables and page breaks.

## Font

After any conversion, body, heading and table text is Atkinson Hyperlegible Next; the Preformatted Text line is not.

## Expected non-changes

- `Preformatted Text` keeps its own size in every conversion macro.
- The space before the comma in "punctuation ," stays, as in the Word macro.
- Hyperlinks stay links, and the three blank paragraphs stay.
- The header, page-number footer and footnote are not resized by the direct-size reset.

## Other macros

[macros.md](macros.md) lists every menu entry. For table entries, click inside a table first.
