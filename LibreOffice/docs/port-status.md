# Port status

!!! warning "Live audit, 2026-12-21"
    Against LibreOffice 24.2.7, 0 of 28 live checks passed at that audit; after fix pass 1 and port pass 1 (2026-12-22) 29 of 29 pass. Rows without a live test in `tests/test_live.py` are still unverified. See the [parity audit](parity-audit.md).

This is a concise public-facing status view. The detailed implementation inventory remains in [PORT_STATUS.md](https://github.com/mrhunsaker/vistatype-lp-for-libreoffice/blob/main/LibreOffice/PORT_STATUS.md).

| Area | Current state | Important limitation |
|---|---|---|
| Large-print layout and styles | Initial functions implemented | Multi-section page-style policy and imported direct formatting need validation |
| Text cleanup | Broad helper coverage | Writer regex and formatting preservation need live tests |
| TOC and reference-page formatting | Partial | Cursor offsets, tab geometry, colors, and Word wildcard parity remain incomplete |
| Graphics | Initial resizing and inline anchoring | Anchored objects and imported document behavior need fixtures |
| Simple table conversions | Several pure and Writer helpers implemented | Text-only operations do not preserve all rich cell content; full list workflows and note insertion remain incomplete |
| Lists | Initial Writer list materialization | Numbering label properties and nested/restarted lists need live UNO validation |
| Real-column conversion | Text extraction groundwork | Writer section and multi-column layout stage is not implemented |
| UI and extension packaging | Not implemented | Menus, toolbar, dialogs, and OXT packaging are deferred |
| CLI | Architecture specified | Implementation deferred until conversion layer is complete |

## Automation and publication

GitHub Actions now builds the Zensical site on documentation changes and deploys it to GitHub Pages from `main`. A separate workflow runs the Python unit suite for LibreOffice conversion changes. The Pages deployment requires GitHub Pages to be configured with **GitHub Actions** as its build and deployment source in repository settings.

## Table conversion groundwork

The pure `legacy_table_cell_is_empty(value)` helper models the Word empty-cell fill threshold; `legacy_table_header_cell_is_empty(value)` models the separate first-cell header validation rule. Both accept raw Word-style cell-range text, not Writer cells. The Writer `fill_empty_table_cells(...)` operation intentionally retains its separate trimmed-text predicate, so parity is not yet exact.

The pure `prepare_final_column_group_paragraphs(paragraphs)` helper models the legacy final-column blank-line separator rule, including NBSP-to-space conversion for blank detection, retaining one paragraph, and appending a separator after content. It does not apply paragraph styles or operate on Writer cell-end markers. The pure `build_table_transcriber_note(...)` helper similarly provides note text only; Writer insertion and styling remain outstanding.

## Validation rule

“Implemented” means source code exists. It does not mean production-ready. A function should only be marked runtime-validated after it has been exercised in LibreOffice with representative ODT and DOCX fixtures on supported operating systems.


### Writer table text cleanup adapter
- Added exported `clean_writer_table_text(table)` to apply the pure plain-text cell normalization to simple rectangular, unmerged Writer tables.
- Preflights table shape before writing and returns the number of changed cells; mocked tests cover cell normalization, idempotency, and rejection without partial writes on shape errors.
- This is deliberately plain-text only. It does not inspect or preserve graphics, embedded objects, nested tables, or mixed formatting. A UNO write failure after earlier cells have been updated is not transactional. Live LibreOffice validation remains outstanding. The pure `clean_table_cell_text(value)` helper is the shared text normalizer; this adapter is its table-scoped plain-text application.
