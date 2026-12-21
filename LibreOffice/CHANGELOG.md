# Changelog — VistaType Large Print for LibreOffice

All changes to the LibreOffice port (everything under `LibreOffice/`) are recorded here.
Newest first. Each entry names the issue id from [`bug_remediation.json`](bug_remediation.json)
when there is one. When an item in that file is marked complete, its `changelog_entry`
field must point at the entry below that records the fix.

Rules for entries: say what changed, why, how it was verified, and what is still unverified.
Work happens on branch `feature/libreoffice-port`; only files under `LibreOffice/` are edited.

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
