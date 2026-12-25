# Testing and validation

## Manual test

See [manual-test.md](manual-test.md) for a test document and a checklist for every menu macro.

## Fonts

Live tests check the font name set on styles and text. Appearance needs the font installed.

## Unit tests

Run the test suite from `LibreOffice/` (from the repository root, use `-s LibreOffice/tests`). No `PYTHONPATH` setting is needed; each test module adds `python/` itself:

```bash
python3 -m unittest discover -s tests -v
```

Pure helpers should cover deterministic transformation rules, invalid inputs, boundary cases, and preservation of non-target text. Mocked adapters should cover call order, preflight checks, and rollback attempts.

## Style names

Use API (programmatic) style names in code and tests: the default paragraph style is `Standard`, not the UI name `Default Paragraph Style`, which LibreOffice 26.8 rejects. Resolve Word names with `resolve_paragraph_style`.

## Live UNO integration tests

A passing unit test is not evidence that Writer properties or cursor operations behave correctly. Integration tests must execute inside a real LibreOffice process.

Minimum coverage:

- Writer ODT open, convert, save, reopen, and inspect.
- DOCX import and ODT round-trip for representative legacy documents.
- Paragraph style and character formatting retention.
- Tables with empty cells, merged cells, nested tables, images, and irregular structures.
- Lists with multilevel numbering, restarted numbering, and nested paragraphs.
- Page styles, sections, headers, footers, and page-column layout.
- Failure injection for operations that replace or dispose document content.

Run Windows and Linux separately. Record LibreOffice version, operating system, fixture identity, and whether each assertion passed.

## Running the live audit checks

`audit/live_probe.py` runs one check per issue id in `bug_remediation.json` against a real headless LibreOffice and prints PASS (correct behavior) or FAIL:

```bash
sudo apt install libreoffice-writer python3-uno   # Debian/Ubuntu
cd LibreOffice
python audit/live_probe.py                 # starts its own soffice
python audit/live_probe.py --only BUG-001  # one check
python audit/summarize_remediation.py      # validates bug_remediation.json
```

At the 2026-12-21 audit 0 of 28 checks passed while all 104 unit tests passed; after fix pass 1 all 29 pass. `tests/test_live.py` holds the permanent live tests and is skipped automatically when `soffice`/`uno` are missing (`python -m unittest discover -s tests` runs everything). That gap is the reason mocks alone are not accepted as evidence. Mocks must reject unknown property names, wrong argument order and nonexistent style names. Static checks: `ruff check python tests`.

## Test files

- `test_conversions.py`, `test_large_print.py`: mock-based unit tests (no LibreOffice needed).
- `test_extension.py`: checks that each macro is in one toolbar dialog and that the package is complete.
- `test_macro_listing.py`: checks that only `macros.py` offers scripts in Tools > Macros.
- `test_style_names.py`: checks that default-style lookups work when only API names are accepted.
- `test_live.py`, `test_live_ports.py`: live tests against a headless LibreOffice (skipped without `soffice`/`uno`).
- `test_live_macros.py`: runs the macros through the real Python script provider in a throw-away profile (needs the Python script provider: `libreoffice-script-provider-python` on Debian/Ubuntu; official LibreOffice builds under `/opt` are found beside the `soffice` on `PATH`).
- `ci/libreoffice-live-tests.yml`: proposed GitHub Actions job; copy it to `.github/workflows/` to enable it.

## Status vocabulary

- **Pure-tested** — deterministic helper has automated tests.
- **Mock-tested** — UNO-facing code has mocked interaction tests only.
- **UNO-validated** — exercised against a real Writer UNO runtime.
- **Document-validated** — verified against representative ODT/DOCX fixtures.
- **Deferred** — intentionally not implemented yet.
