# Testing and validation

## Unit tests

Run the test suite from `LibreOffice/`:

```bash
PYTHONPATH=python python -m unittest discover -s tests -v
```

Pure helpers should cover deterministic transformation rules, invalid inputs, boundary cases, and preservation of non-target text. Mocked adapters should cover call order, preflight checks, and rollback attempts.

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

## Status vocabulary

- **Pure-tested** — deterministic helper has automated tests.
- **Mock-tested** — UNO-facing code has mocked interaction tests only.
- **UNO-validated** — exercised against a real Writer UNO runtime.
- **Document-validated** — verified against representative ODT/DOCX fixtures.
- **Deferred** — intentionally not implemented yet.
