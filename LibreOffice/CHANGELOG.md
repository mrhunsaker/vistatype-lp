# Changelog — VistaType Large Print for LibreOffice

All changes to the LibreOffice port (everything under `LibreOffice/`) are recorded here.
Newest first. Each entry names the issue id from [`bug_remediation.json`](bug_remediation.json)
when there is one. When an item in that file is marked complete, its `changelog_entry`
field must point at the entry below that records the fix.

Rules for entries: say what changed, why, how it was verified, and what is still unverified.
Work happens on branch `feature/libreoffice-port`; only files under `LibreOffice/` are edited.

## 2026-12-26 — Apache OpenOffice build

### Added
- `OpenOffice/`: builds an extension for Apache OpenOffice 4.1 by translating these sources to Python 2.7.
  Experimental.

### Changed
- Shared code now checks for features OpenOffice lacks (`BorderLine2`, `TableBorder2`, `GutterMargin`,
  `VertOrient`) and builds message boxes in a way both accept.

### Fixed
- `__init__.py` built `__all__` while iterating the live namespace, which fails on Python 2.

### Verified / unverified
- Translated code compiles under Python 2.7.15 and passes 81 office-free tests there; it passes the live suite
  on LibreOffice 24.2 under Python 3. Never run inside Apache OpenOffice.

## 2026-12-26 — Build folder, command reference and documentation

### Changed
- The extension is built into `built-extension/` (was `dist/`).
- New root and LibreOffice READMEs describing the port's relation to the Word original.

### Added
- `docs/command_reference.py` generates `docs/macros.md` and the user guide's command reference; a test fails
  if a command is undocumented or the files are out of date.
- `docs/building.md` and `docs/installing.md`; getting started and toolbar pages rewritten.

## 2026-12-26 — Repository layout: Word sources moved to `word/`

### Changed
- The original Word/VBA project (sources, template, `.dotm`, installer, tools, Makefile and its documents) is
  now in `word/`. Run its `make` commands from there. `LICENSE` stays at the repository root and the Makefile
  copies it from `../LICENSE`. References to VBA sources now start with `word/`.

### Verified / unverified
- `make ribbon` and `make qat` give the same output from `word/`. The Windows build (`make build`,
  `make installer`) was not run.

## 2026-12-25 — Prepare Document (one step)

### Added
- `PrepareDocument18pt` to `PrepareDocument42pt` (Convert dialog): auto-tag page numbers, full conversion,
  picture descriptions, repeating table header rows and field refresh. Page size and margins are not changed.
- Extension version 0.8.0.

### Verified / unverified
- Live test on LibreOffice 24.2.7. Not run on 26.8 or Windows.

## 2026-12-25 — Minimum text size

### Fixed
- Captions, Illustration, Drawing, Figure, Table, Text, Comment, Footnote, Endnote, Preformatted Text, low
  heading levels and other styles stayed small, and several italic. Conversion and `SetLargePrintStyles` now
  raise every paragraph style to at least the chosen size and make it upright. Tables use the full size.
- Conversion also clears hand-applied sizes in footnotes, endnotes, frames, headers and footers.
- Extension version 0.7.2.

### Verified / unverified
- New live test on LibreOffice 24.2.7. Not run on 26.8 or Windows.

## 2026-12-25 — Page tags inside a paragraph

### Fixed
- A `$pg 12` inside a paragraph turned the rest of the paragraph into the page number. The text before the
  tag and after the number now go to their own paragraphs, also in table cells. The page number is the first
  word after `$pg`.
- Extension version 0.7.1.

### Verified / unverified
- New live test on LibreOffice 24.2.7. Not run on 26.8 or Windows. Documents already saved with a wrongly
  marked paragraph are not repaired; convert a fresh copy of the source.

## 2026-12-25 — Page sizes and page number bars

### Fixed
- The `pn` in page number bars was visible: the Word color value was read with red and blue swapped. It now
  matches the bar (RGB F4A3D4). Bars made earlier are repaired by running the command or a conversion again.

### Added
- `page_layout.py`: letter layouts with 1, 0.75 and 0.5 inch margins, single-sided or mirrored with a binding
  margin; iPad mini, 11-inch, Pro 11 and 13, Air 13 and the older Word tablet sizes in both orientations.
  The choice is saved in the document and kept by later conversions.
- Extension version 0.7.0.

### Changed
- A conversion now formats every `$pg` line as a full-width page number bar.
- The three page number formatting commands now do the same thing.

### Verified / unverified
- Bound letter and iPad mini output inspected as PDF renderings on LibreOffice 24.2.7. iPad sizes come from
  third-party spec listings, not from Apple, and were not tried on devices. Not run on 26.8 or Windows.

## 2026-12-25 — VistaType colors, banded tables and captions

### Added
- `palette.py`: heading, box, highlight and text colors from `LargePrintTemplate.dotx`; applied by every
  conversion. Box, Para, Words and Text styles are created when missing.
- Tables are banded yellow and white by conversion. Commands for gray, yellow-on-black and no color.
- Caption styles get a yellow background, upright text at the conversion size. `Prodnote` is red on yellow.
  The yellow backgrounds are a port choice; the Word template does not have them.
- `ParagraphMarkAsCaption` and `GraphicsShowDescriptions`.
- Bundled `LargePrintTemplate.ott` (`templates/build_template.py`), used when the person has none.
- Extension version 0.6.0.

### Changed
- `PageBlack` and `PageWhite` use the banded schemes instead of solid cell colors.

### Fixed
- The manual test document leaked small caps into all following paragraphs, and the picture now carries a
  description.

### Verified / unverified
- Converted and black-page output was inspected as PDF renderings on LibreOffice 24.2.7. Not run on 26.8 or
  Windows.

## 2026-12-25 — Sizes from 18 to 42 pt

### Added
- `ApplyLargePrint`, `SetLargePrintStyles` and `SetSelectedText` for every even size from 18 to 42 pt, in
  the Macros menu and the toolbar dialogs. `RunLargePrintConversion18pt` and `24pt` remain as before.
- Extension version 0.5.0; user guide and macro reference updated.

### Verified / unverified
- A live test converts a one-line document at every size on LibreOffice 24.2.7. Page layout at the larger
  sizes has not been checked by eye. Not run on 26.8 or Windows.

## 2026-12-25 — Atkinson Hyperlegible Next and documentation

### Changed
- Conversions, style setup and template conversion now use Atkinson Hyperlegible Next (was Liberation Sans,
  or Tahoma for template conversion). All paragraph styles except Preformatted get it; hand-applied fonts in
  body text and tables are cleared, symbol fonts excepted. A message appears when the font is not installed.
- Extension version 0.4.0.

### Added
- `docs/user-guide.md`, `docs/VistaType-Users-Guide.odt` and `docs/build_user_guide.py`.
- `docs/developer.md`; other documentation pages updated.

### Verified / unverified
- Tests run on LibreOffice 24.2.7. Guide pages were proofed as rendered images. Not run on 26.8 or Windows.
- Documented, not fixed: `TocFormatPageNumbers` changes any paragraph ending in a number, and
  `ParagraphFixSpacing` has no visible effect.

## 2026-12-24 — Toolbar extension

### Added
- `extension/`: a LibreOffice extension with a Writer toolbar of seven bright pink icons, each opening a
  dialog of related macros. `extension/build_extension.py` builds `dist/vistatype-lp.oxt`.
- `docs/toolbar.md` and `tests/test_extension.py`.

### Verified / unverified
- On LibreOffice 24.2.7 under a virtual X display: the extension installs, the toolbar shows, the text
  cleanup dialog opens and Run cleans the test document. The other six buttons were not clicked.
  Not run on 26.8 or Windows.

## 2026-12-24 — Menu entries for the rest of the port

### Added
- 97 more entries in `macros.py` (cleanup, links, paragraph, styles, page, graphics, contents,
  reference page numbers, fill-in lines, lists, tables, template and checks), listed in `docs/macros.md`.
- Report entries and `InspectLargePrintSettings` now show their result in a message box.

### Verified / unverified
- A live test runs every entry on the test document with LibreOffice 24.2.7. It checks that each runs or
  raises its expected message, not that the result is correct. Not run on 26.8 or Windows.
- Known limit: `ListsToText` refuses documents with bulleted items.

## 2026-12-24 — Manual macro test document

### Added
- `tests/fixtures/macro-test.odt`, built by `tests/fixtures/make_test_document.py`, and the checklist
  `docs/manual-test.md`.

### Verified / unverified
- All 13 menu macros were run on the document with LibreOffice 24.2.7; `SetSelectedText18pt` raised its
  expected "select text first" error. Not opened or checked by eye, and not run on 26.8 or Windows.

## 2026-12-24 — Conversion now changes text with hand-applied sizes

### Fixed
- `ApplyLargePrint*` and `RunLargePrintConversion*` changed styles only, so text with a directly applied
  font size (common in imported `.docx` files) did not change and the macro appeared to do nothing. The
  conversion now clears direct font sizes in body text and table cells; other formatting is kept. Frames,
  headers, footers and footnotes are not covered.

### Verified / unverified
- New live test, run on LibreOffice 24.2.7. Not run on 26.8 or Windows.

## 2026-12-24 — Internal functions no longer listed as macros

### Fixed
- Tools > Macros offered every function in every module. Running one, such as `apply_large_print` in
  `large_print.py`, failed with "attempted relative import with no known parent package". The internal
  modules now set `g_exportedScripts = ()`; only `macros.py` offers macros.
- `docs/getting-started.md` gives install commands, the required folder name (`vistatype_lp`) and this error.

### Verified / unverified
- New `tests/test_macro_listing.py` reads the modules the way LibreOffice 24.2's script provider does.
  The macro dialog itself has not been checked by eye, and this has not been run on 26.8 or Windows.

## 2026-12-24 — Default paragraph style on LibreOffice 26.8

### Fixed
- LibreOffice 26.8 raises `NoSuchElementException` for `getByName("Default Paragraph Style")`, which is the
  UI name; the API name is `Standard` (24.2 accepts both). `inspect_document` (and so the
  `InspectLargePrintSettings` macro) used the UI name directly, and `set_legacy_style_character_spacing`
  would silently skip the default style. Both now go through `resolve_paragraph_style`, which tries
  `Standard` first.
- `test_full_pipeline` and the macro test look up `Standard`.

### Verified / unverified
- New `tests/test_style_names.py` uses a style family that rejects the UI name. Full suite verified on
  Linux with LibreOffice 24.2.7 and 26.8 (135 tests, none skipped). Not yet run on Windows.

## 2026-12-24 — Test discovery and macro-test detection

### Fixed
- `test_conversions.py` and `test_large_print.py` failed to import `vistatype_lp` unless `PYTHONPATH=python`
  was set. Both now add `python/` to the import path, as the live tests already did.
- `test_live_macros.py` was skipped on official LibreOffice builds (for example `/opt/libreoffice26.8`)
  because it looked for `pythonscript.py` only in fixed folders. It now also looks beside `soffice`.
- `README.md`, `docs/testing.md` and `docs/getting-started.md` show the simpler test command.

### Verified / unverified
- Verified on Linux with LibreOffice 24.2.7 and 26.8 (26.8 run 2026-12-24: 135 tests pass, none skipped).
  Not yet run on Windows.

## 2026-12-22 — Finish pass: macros, borders, CI proposal, plan references

Commit `70bbd43`. 130 tests pass (new: `tests/test_live_macros.py`), 29/29 audit checks, ruff clean, docs build clean.

### Fixed (finish pass)
- BUG-022: the macros now load and run through LibreOffice's real Python script provider. The first
  attempt failed: LibreOffice sets `__file__` only after running the script, so the package bootstrap
  reads the path from the code object. Verified in a throw-away profile (`tests/test_live_macros.py`).
  Every mutating macro is one Undo step; because Writer discards its undo history when styles are
  changed through the API, a full conversion cannot be undone with Ctrl+Z (save a copy first). Text-only
  macros such as `CleanupLargePrintText` undo normally (tested).
- BUG-029: `set_legacy_style_borders` applies the legacy Box style borders (width, 2/4 pt distances,
  existing color kept) and the Print Pg Num top/bottom-only border; `run_large_print_conversion` calls it
  for the 14-42 pt tiers.
- BUG-032 (new): `_border_line` was defined twice and the later definition (without `OuterLineWidth`)
  overrode the correct one; one definition remains.
- DOC-005: `IMPLEMENTATION_PLAN.md` names the correct repository and describes the real code layout.

### Added
- `LibreOffice/ci/libreoffice-live-tests.yml`: proposed GitHub Actions job that installs LibreOffice,
  pyuno and the script provider and runs all tests, the audit probe and the remediation check. It needs
  to be copied to `.github/workflows/` (outside `LibreOffice/`), so BUG-028 is marked blocked on you.

### Still open
- BUG-028 (copy the workflow and run it once), `Lp_Format_Exercise_Lv_1_and_Lv_2`, `Lp_Selected_File_CleanUp`;
  partly ported: `Lp_AutoTag_Page_Numbers`, `Lp_Attach_The_Template`.

## 2026-12-22 — Port pass 1: previously unported VBA routines

Ports 51 of the 56 open gap routines (`GAP-*` in `bug_remediation.json`, commit `929829f`) in the new
`legacy_ports.py`, plus `cleanup_text_artifacts` now covering all of `Lp_Fix_Common_File_Errors`.
Verified with 26 live tests in `tests/test_live_ports.py` (127 tests total, 29/29 audit checks, ruff clean).
Word dialogs and selection/temp-document plumbing became explicit parameters.

### Added (ports) — see `docs/api/legacy-ports.md` for the full VBA-to-Python table
- Common cleanup steps: `replace_italics_with_dashed_underline` (Lp_Italics_To_Dashed_Underline),
  `replace_white_text_with_automatic`, `replace_strong_with_bold`, `add_paragraph_after_inline_images`,
  `remove_text_boxes_and_frames` (+ `text_frame_warning_to_red`), `replace_section_breaks_with_page_breaks`,
  `start_pg_tags_on_own_paragraph`, `color_dollar_pg_red`, `is_empty_paragraph`.
- Reference pages: `manual_tag_with_dollar_pg`, `remove_dollar_pg_for_retag`, `validate_dollar_pg`,
  `autotag_page_numbers` (conservative), `remove_empty_paragraphs_before_tables`,
  `fix_reference_pages_around_tables` (report form), `set_toc_and_print_page_num_tab_stops`,
  `add_hidden_pn_to_page_number_bar`.
- Page and display: `set_page_to_black` / `set_page_to_white` / `toggle_page_color`,
  `set_display_for_large_print`, `toggle_page_break_before`, `toggle_keep_lines_together`,
  `title_case_text` / `apply_title_case`, `range_has_toc_style`, `compress_linear_math`,
  `remove_box_bullets_bullets_and_numbers`.
- Documents and templates: `check_compatibility`, `is_lp_template_attached`, `attach_lp_template`,
  `write_lp_template_path`, `installed_font`, `write_document_variable` / `read_document_variable`,
  `install_document_event_listener` (`DocumentEventRecorder`).
- Tables: `apply_character_case_to_row_headers` / `_column_headers`, `table_first_cell_is_empty`,
  `validate_table_integrity_for_list_or_rotation`, `table_mark_keep_with_next`,
  `make_pictures_in_table_inline`, `insert_table_transcriber_note`, `table_row_column_header_setup`,
  `style_in_cell_paragraph_and_image`, `set_table_border_weight`, `set_selected_table_border_weight`,
  `convert_r_only_table_to_list`, `convert_rc_table_to_list` (images are copied into the new paragraphs).

### Changed
- `cleanup_text_artifacts` now runs, in the macro's order, the ABBYY style step, paragraph-after-image,
  italics to dashed underline, white text, `$pg` tags on their own paragraph and strong to bold in addition
  to the earlier steps. New opt-ins: `remove_text_boxes`, `normalize_styles`. Result gains the keys
  `paragraph_after_image`, `abbyy_styles`, `italics`, `white_text`, `pg_tag_paragraphs`, `strong_to_bold`.
- Writer facts learned and encoded: paragraph tab stops must be set by attribute (`obj.ParaTabStops = ...`),
  character style removal needs `Default Character Style`, setting `ParaStyleName` after inserting text
  resets whole-paragraph direct formatting, an as-character image cannot be re-anchored (it is copied),
  and a paragraph cannot be inserted above a table that starts the document.

### Not ported (still open)
- `Lp_Format_Exercise_Lv_1_and_Lv_2` (about 400 selection-dependent find/replace steps).
- `Lp_Selected_File_CleanUp` (menu form that needs range-scoped find/replace).
- Partly ported: `Lp_AutoTag_Page_Numbers` (conservative), `Lp_Attach_The_Template` (style loading only).
- Not applicable: `Sh_Copy_Ref_Pg_Tags_To_Temp_File` (Word temp-file plumbing).

## 2026-12-22 — Fix pass 1: live UNO bugs

Fixes the bugs recorded in `bug_remediation.json` (commit `3079ee5`), following the VBA
wherever it defines behavior. Verified against LibreOffice 24.2.7: `audit/live_probe.py`
29/29 pass (was 0/28), `tests/test_live.py` 23 live tests pass, all mock tests pass, ruff clean.

### Added
- `writer_util.py`: `pt_to_hmm`, `resolve_paragraph_style` (Normal/TOC n/Text Body to real Writer
  styles), `iter_paragraphs` (body, table cells, headers/footers, frames, footnotes),
  `insert_paragraphs`, `cursor_after_table`, `selected_paragraphs`.
- `tests/test_live.py`: 23 live tests (skipped without `soffice`/`uno`).
- `fix_paragraph_space_errors` (GAP-Lp_Fix_Para_Space_Errors), `toggle_space_after_font_size`
  (GAP-Lp_Toggle_Space_After_Current_Para), `collapse_blank_paragraphs`,
  `clean_toc_paragraph_text`.

### Fixed
- BUG-001: `apply_large_print` / `run_large_print_conversion` no longer raise (line spacing uses the
  `LineSpacingMode.PROP` constant; the struct is built before any style changes).
- BUG-002: `set_table_border_weights` writes `TableBorder2` and verifies it; borders are no longer removed.
- BUG-003: transpose, reflow, accessible list, column text and horizontal-to-vertical now work; the
  source table is removed only after its replacement exists.
- BUG-004: `reflow_writer_table` passes (rows, columns) in the right order.
- BUG-005: multi-line output uses real paragraph breaks; the manual line break separator works.
- BUG-006: image resize/inline functions find graphics through `doc.getGraphicObjects()`;
  inline now locks aspect ratio instead of protecting size.
- BUG-007: keep-with-next uses `ParaKeepTogether`; space-after toggle is all-or-nothing.
- BUG-008: small caps become all caps through `CharCaseMap` (formatting only, as in the VBA).
- BUG-009 / BUG-030: hyperlinks are found as `HyperLinkURL` text attributes; text conversion,
  address conversion (re-linked like Word) and link removal work in every text story.
- BUG-010: Word style names resolve to Writer styles; TOC formatting checks the style before editing.
- BUG-011: `normalize_paragraph_styles` now reassigns paragraphs (including in tables).
- BUG-012: point-to-1/100-mm conversion corrected everywhere.
- BUG-013: `remove_unused_custom_styles` follows the VBA keep-list; re-parents children; in-use
  paragraphs fall back to the default style (`reassign_used=False` keeps them).
- BUG-014: paragraph-level functions visit every text story and no longer crash when a table exists.
- BUG-015: Print Pg Num formatting is idempotent.
- BUG-016: `cleanup_text_artifacts` follows `Lp_Fix_Common_File_Errors` order and the legacy
  dash/hyphen adapters; tab replacement, spaced dashes and link conversion are opt-in.
- BUG-017: punctuation spacing implements the VBA rule set; comma/parenthesis rules are opt-in.
- BUG-018: `clean_toc_text` works only on the TOC paragraphs given (or selected).
- BUG-019: Roman-numeral page detection is single-case and at most 99.
- BUG-020: list-to-text keeps character formatting.
- BUG-021: fill-in lines are single-underlined, non-bold, with the VBA's leading space; to-margin
  measures the real layout (fixed-width fallback when no layout exists).
- BUG-023: empty selection raises `ValueError`.
- BUG-024: header/footer removal documented as destructive (matches the VBA).
- BUG-025: blank-paragraph runs collapse to one (`remove_empty_paragraphs(preserve_multiple=True)`).
- BUG-026: cleanup counts report real edits (second run reports zeros).
- BUG-027: typing imports fixed; ruff clean apart from intentional re-exports.
- BUG-031 (new): `format_tagged_reference_page_paragraphs` overwrote all text after each `$pg`
  paragraph (`gotoEnd` selected to the document end).

### Changed
- `clean_toc_text(doc, paragraphs=None)` no longer touches the whole document.
- `convert_small_caps_to_uppercase` no longer rewrites text; `remove_headers_and_footers` is documented destructive.
- `cleanup_text_artifacts(doc, spaced_dashes=False, replace_tabs=False, convert_links=False)`;
  result keys changed (`en_dash_spacing`, `em_dash_spacing`, `ordinals`, `paragraph_space_errors`, ...).
- `run_large_print_conversion(..., legacy_styles=True)` applies the legacy tier styles for 14-42 pt.
- `macros.py` uses absolute imports with a path bootstrap and one undo step per macro.
- Mock tests corrected to real UNO behavior (property names, argument order, style names, constants).

### Decisions taken (change if you disagree)
- Legacy no-space dash rule is the default; spaced dashes are opt-in (BUG-016).
- Punctuation: VBA set exactly; comma/parenthesis opt-in (BUG-017).
- Heading sizes: VBA offsets (base + 10/8/6/4/2) are authoritative for 14-42 pt (BUG-029).
- Roman page numbers: single case, at most 99 (BUG-019).

### Still open
- BUG-022: real Python-script-provider load not yet verified (`__file__` behavior assumed).
- BUG-028: CI job to run the live tests (workflow file is outside `LibreOffice/`).
- BUG-029: paragraph-border setters for Box/Print Pg Num styles; page setup for every page style.
- DOC-005, and 56 parity gaps (`gaps` in the JSON).

## 2026-12-21 — Live UNO audit and VBA parity audit

First audit that ran the port against a real LibreOffice (24.2.7, headless, Linux) and compared
all 135 `Lp_`/`Sh_` VBA routines with the Python implementation. No production Python code was
changed in this step; the findings are the work queue.

### Added
- `bug_remediation.json`: prompt for later bug fixing. 30 bugs (3 critical, 14 high, 10 medium,
  3 low) and 6 documentation items, 58 parity gaps, a coverage matrix of every `Lp_`/`Sh_`
  routine, legacy VBA defects not to be ported, and the completion protocol (how to mark an
  item complete and annotate this changelog).
- `audit/live_probe.py`: 28 live UNO checks, one per bug id; PASS means correct behavior.
  Baseline at this step: **0/28 pass**. Unit tests: 104 pass (fakes only).
- `audit/summarize_remediation.py`: validates `bug_remediation.json` against the completion
  protocol and refreshes its summary counts.
- `docs/parity-audit.md` (added to the site navigation in `zensical.toml` and `mkdocs.yml`).
- `.gitignore` for `site/`, `__pycache__/`, `*.pyc` (DOC-006).
- This changelog.

### Changed
- Status documents (`PORT_STATUS.md`, `docs/port-status.md`, `docs/index.md`, `README.md`,
  `docs/testing.md`) now state the live-audit result, replace the "no LibreOffice runtime was
  available" blocker, correct the claim that disabled headers/footers keep their content
  (BUG-024), and explain how to run the live checks (DOC-004).
- Branch `feature/libreoffice-port` was brought up to date with `main` (it had no commits of its
  own and was 60 behind; `main` already contained all of it, including PR #2). History is unchanged.

### Fixed
- DOC-001: two broken links (`../PORT_STATUS.md` outside the docs folder) in `docs/port-status.md`
  and `docs/api/conversions.md`; `zensical build` went from "2 issues found" to none.
- DOC-002: literal `\n\n` text rendered in `docs/port-status.md` and `docs/guides/table-conversions.md`.
- DOC-003: `docs/getting-started.md` had the wrong Pages URL and said the deployment workflow
  still had to be added; it exists (`.github/workflows/docs.yml`).

### Known issues found (not yet fixed; see `bug_remediation.json`)
- Critical: BUG-001 `apply_large_print`/`run_large_print_conversion` always raise
  (`LineSpacingMode` is a constants group, not an enum); BUG-002 `set_table_border_weights`
  removes table borders; BUG-003 every table-replacement function fails (`table.getAnchor()`
  is unbound) and `convert_horizontal_lists_to_vertical` silently does nothing.
- High: BUG-004 swapped `initialize(rows, columns)` in `reflow_writer_table`; BUG-005 `"\n"` is a
  soft line break; BUG-006 image functions never see graphics; BUG-007 `ParaKeepWithNext` does not
  exist; BUG-008 small-caps conversion is a no-op; BUG-009 hyperlink functions ignore real
  hyperlinks; BUG-010/011 style-name mismatches and a no-op style normalizer; BUG-012 points
  converted with ×100 instead of ×35.28; BUG-013 custom-style cleanup is a no-op and unsafe once
  fixed; BUG-014 body-only traversal and crashes when a table is present; BUG-018 TOC cleanup
  rewrites the whole document; BUG-022 `macros.py` cannot be loaded as a LibreOffice script;
  BUG-028 tests/CI use only fakes.
- Not verified: Windows, LibreOffice 26.8.x, DOCX-imported fixtures beyond hyperlinks, and an
  end-to-end macro load (the Python script provider was not installed in the audit environment).

## 2026-12-20 — Reconstructed from git history (156 commits)

*Reconstructed on 2026-12-21 from commit subjects; no changelog existed before this date.*

- Table tooling: pure helpers for cell predicates (`legacy_table_cell_is_empty`,
  `legacy_table_header_cell_is_empty`), header-prefixed list text, final-column grouping,
  transcriber-note text, cell reflow model, column text; Writer adapters `reflow_writer_table`,
  `writer_table_to_column_text`, `clean_writer_table_text`; `table_border_width_hmm` tiers corrected
  (79/106/159/212 hundredth-mm, 0.5 pt below 14 pt).
- Legacy style normalization helpers: list indents, character spacing, heading styles, unified
  font sizes, box and Print Pg Num border specifications (pure specs).
- Page-style-aware image sizing helpers (`page_style_content_area_hmm`,
  `resize_images_to_page_style`).
- Hyperlink/small-caps/tab-space/fraction parity corrections (18 fraction glyphs, `mailto:`
  stripping, internal vs external link handling, tab+space deletion, small caps clears case map).
- Unicode/escape fixes to helpers and tests; test import repairs.
- Documentation: extensive parity audits in `PORT_STATUS.md`; Zensical site (`zensical.toml`,
  `mkdocs.yml`, API pages, table guide); Catppuccin Latte theme.
- CI: `.github/workflows/libreoffice-tests.yml` (unit tests) and `.github/workflows/docs.yml`
  (build and deploy docs); merged by PR #2.

## 2026-12-19 — Reconstructed from git history (115 commits)

- Implementation plan (`IMPLEMENTATION_PLAN.md`) and architecture notes.
- Initial UNO core: `large_print.py` (`apply_large_print`, `inspect_document`,
  `set_selected_text_size`, page presets) and `conversions.py` (cleanup, hyperlinks, tables,
  graphics, fill-in, TOC, reference-page tagging, ABBYY style mapping, list materialization,
  `run_large_print_conversion`), `macros.py` entry points.
- Commit `82cd64c` "use UNO proportional line spacing enum" introduced BUG-001; commit
  "convert paragraph spacing to UNO units" corrected `large_print.py` only (BUG-012 remains
  in `conversions.py`).
