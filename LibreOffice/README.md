# VistaType Large Print for LibreOffice

This directory contains the initial native LibreOffice Writer implementation. The original Microsoft Word/VBA implementation remains unchanged.

## Current large-print function library

The functions are implemented independently of Writer menus and dialogs. Braille and Duxbury functionality is out of scope.

### Document setup and typography
- Apply large-print defaults at 18 to 42 pt in 2 pt steps; configure base font, page preset, line spacing and paragraph spacing.
- US Letter, US Legal and A4 page geometry.
- Normalize common imported paragraph styles while preserving headings, lists and VistaType styles.
- Set table border weights based on the base font size.

### Text cleanup and conversion
- Trim tabs at paragraph boundaries; replace tabs with spaces.
- Collapse repeated spaces.
- Replace manual line breaks, nonbreaking spaces and zero-width spaces.
- Remove hyperlink behavior while retaining visible text, or replace hyperlink labels with target addresses.
- Remove hyperlink underline/color styling.
- Convert explicitly small-caps runs to uppercase.
- Remove empty paragraphs (explicit operation).

### Graphics, tables, and fill-in content
- Insert counted fill-in lines and fixed-width multi-line response areas at a supplied Writer cursor.
- Fill empty table cells with an em dash or `N/A` without changing populated cells.
- Convert simple one-row tables to vertical paragraphs and rectangular tables to row-oriented text lists.
- Mark the first table row as a repeating header for multi-page Writer tables.
- Normalize TOC text markers, spacing, dashes, ligatures, bullets, and nonbreaking spaces while preserving the `Print Pg Num` paragraph style.
- Detect trailing TOC page-number tokens and apply tab alignment plus the `TOC 1` paragraph style.
- Format `Print Pg Num` reference paragraphs with a leading nonbreaking space and a tab before the first `pn` marker.
- Transpose rectangular unmerged tables while retaining cell text; formatting and embedded objects require further validation.
- Resize graphics down to fit configured page bounds without enlarging.
- Set graphics to inline/as-character anchoring.
- Convert simple one-row tables to vertical text (only one-row, unmerged tables).
- Remove page headers and footers (explicit operation).

### Pipeline
`run_large_print_conversion()` applies layout and style defaults, safe text cleanup, table border sizing, and optional graphic resizing. It deliberately does not automatically flatten tables/lists, remove headers and footers, delete custom styles, or rewrite hyperlinks because those operations can destroy document structure or user content.

## Runtime

Designed for the Python interpreter bundled with a current LibreOffice installation and the in-process UNO scripting model. No third-party Python packages are required. The package directory `python/vistatype_lp` must be made available to LibreOffice's Python macro runtime; extension packaging and registration remain future work.

## Development tests

From this directory run:

    python3 -m unittest discover -s tests -v

On Windows PowerShell:

    python -m unittest discover -s tests -v

The live tests run against a headless LibreOffice and are skipped when `uno` or `soffice` is missing. Behavior must still be tested on both Windows and Linux.

## Known limitations

- **Ported routines:** `legacy_ports.py` adds 51 more VBA routines (see `docs/api/legacy-ports.md`); `Lp_Format_Exercise_Lv_1_and_Lv_2` and `Lp_Selected_File_CleanUp` are still not ported.
- **Live audit (2026-12-21):** against LibreOffice 24.2.7 the default conversion pipeline raises, and many documented functions do nothing or fail. See `docs/parity-audit.md` and `bug_remediation.json`; the function lists above describe intended behavior, not verified behavior.

- Existing direct character formatting is not forcibly overwritten. The style-based conversion does not yet normalize every direct-formatting run from imported Word documents.
- Page geometry is applied to the current page style. Multi-section documents and documents with multiple page styles need a later page-style policy.
- Hyperlink field conversion and text portion mutation depend on UNO object behavior and need live Writer integration tests.
- Complex/merged tables are intentionally excluded from table transposition; the transpose operation refuses irregular cell grids.
- Table transposition currently preserves cell text, not all rich formatting, nested tables, or embedded objects.
- Fill-in lines currently use literal underscore characters and fixed character counts; precise right-margin/page-flow matching to the Word macro remains to be validated.
- The code has not yet been validated inside LibreOffice on Windows or Linux.
- Menus, toolbar commands and the `.oxt` installer are not included yet.

See [IMPLEMENTATION_PLAN.md](IMPLEMENTATION_PLAN.md) for the staged plan, [ARCHITECTURE.md](ARCHITECTURE.md) for the shared conversion/command-line design, and [PORT_STATUS.md](PORT_STATUS.md) for function coverage and remaining work.

## Documentation site

The developer reference is maintained in `docs/` and configured by `zensical.toml` (primary) and `mkdocs.yml` (compatibility). It uses the `catppuccin-zensical` extension with the `catppuccin-latte` scheme. Install `requirements-docs.txt` and run `zensical serve` or `zensical build` from this directory.

## Toolbar extension

Build with `python3 extension/build_extension.py`; see [docs/toolbar.md](docs/toolbar.md).

## Documentation

- [User guide (ODT)](docs/VistaType-Users-Guide.odt) and [source](docs/user-guide.md)
- [Developer guide](docs/developer.md)

Conversions use the Atkinson Hyperlegible Next font, which must be installed.

Conversions apply the VistaType colors from the Word template, banded tables and yellow captions. See the user guide.

Page sizes include letter (single-sided or bound) and iPad screens; see the user guide.
