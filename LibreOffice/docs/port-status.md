# Port status

This is a concise public-facing status view. The detailed implementation inventory remains in [PORT_STATUS.md](../PORT_STATUS.md).

| Area | Current state | Important limitation |
|---|---|---|
| Large-print layout and styles | Initial functions implemented | Multi-section page-style policy and imported direct formatting need validation |
| Text cleanup | Broad helper coverage | Writer regex and formatting preservation need live tests |
| TOC and reference-page formatting | Partial | Cursor offsets, tab geometry, colors, and Word wildcard parity remain incomplete |
| Graphics | Initial resizing and inline anchoring | Anchored objects and imported document behavior need fixtures |
| Simple table conversions | Several helpers implemented | Text-only operations do not preserve all rich cell content |
| Lists | Initial Writer list materialization | Numbering label properties and nested/restarted lists need live UNO validation |
| Real-column conversion | Text extraction groundwork | Writer section and multi-column layout stage is not implemented |
| UI and extension packaging | Not implemented | Menus, toolbar, dialogs, and OXT packaging are deferred |
| CLI | Architecture specified | Implementation deferred until conversion layer is complete |

## Automation and publication

GitHub Actions now builds the Zensical site on documentation changes and deploys it to GitHub Pages from `main`. A separate workflow runs the Python unit suite for LibreOffice conversion changes. The Pages deployment requires GitHub Pages to be configured with **GitHub Actions** as its build and deployment source in repository settings.

## Validation rule

“Implemented” means source code exists. It does not mean production-ready. A function should only be marked runtime-validated after it has been exercised in LibreOffice with representative ODT and DOCX fixtures on supported operating systems.


### Writer table text cleanup adapter
- Added exported `clean_writer_table_text(table)` to apply the pure plain-text cell normalization to simple rectangular, unmerged Writer tables.
- Preflights table shape before writing and returns the number of changed cells; mocked tests cover cell normalization, idempotency, and rejection without partial writes on shape errors.
- This is deliberately plain-text only. It does not inspect or preserve graphics, embedded objects, nested tables, or mixed formatting. A UNO write failure after earlier cells have been updated is not transactional. Live LibreOffice validation remains outstanding.
