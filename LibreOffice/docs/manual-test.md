# Manual macro test

Test document: `tests/fixtures/macro-test.odt`. Rebuild it from `LibreOffice/` with
`python3 tests/fixtures/make_test_document.py`.

Run each macro from Tools > Macros > Run Macro on a **fresh copy**. The macros show no message when they
finish, so check the document.

| Macro | What to check |
|---|---|
| `ApplyLargePrint18pt`, `RunLargePrintConversion18pt` | Body text and tables become 18 pt, headings larger, page becomes US Letter, the text cleanup below is applied, table borders thicken and the picture shrinks. |
| `ApplyLargePrint24pt`, `RunLargePrintConversion24pt` | The same at 24 pt. |
| `CleanupLargePrintText` | Section 3: extra spaces, edge tabs, non-breaking and zero-width spaces, square bullets and soft hyphens go; fractions become `1/2` and so on; ordinals leave superscript; small caps become capitals; italics become a dashed underline; white text becomes visible; the underlined tab becomes an underscore; `$pg 12` starts its own paragraph. The imported ABBYY styles become standard styles. |
| `NormalizeLargePrintStyles` | The "Text body paragraph" line changes to the default style; default text becomes 18 pt. |
| `ResizeLargePrintGraphics` | The 9 inch picture shrinks to 6.9 inches. |
| `SetLargePrintStyles18pt` | Default, body, list and heading styles get the large-print font and sizes. |
| `InspectLargePrintSettings` | Nothing changes and nothing is displayed. It only has to run without an error. |
| `SetSelectedText18pt` | Select a sentence first: only it becomes 18 pt. With no selection, an error asking you to select text is expected. |
| `FillEmptyLargePrintTableCells` | The three empty cells in the second table get a dash. |
| `TransposeFirstLargePrintTable` | The first table's rows and columns swap. |
| `InsertCountedFillInLine` | Click after "Name:" first: a 40-character fill-in line appears. |

## Expected non-changes

- `Preformatted Text` keeps its own size in every conversion macro.
- The space before the comma in "punctuation ," stays, as in the Word macro.
- Hyperlinks stay links, and the three blank paragraphs stay.
- The header, page-number footer and footnote are not resized by the direct-size reset.

## Not covered

The menu has no macros for reference page-number formatting, table-of-contents formatting, or list and
table-to-list conversion, so this document cannot test those by hand.
