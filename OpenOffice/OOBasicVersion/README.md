# VistaType Large Print — Apache OpenOffice Basic

This is the separate native Apache OpenOffice Basic implementation. It is intentionally isolated from the parallel Python 2.7 implementation in OpenOffice/ and from the LibreOffice source in LibreOffice/.

**Current state:** expanded partial port. Apache OpenOffice runtime validation has not yet been performed; do not treat this as a release-ready extension.

## Build

From the repository root, using Python 3.9+ for packaging only:

```bash
python3 OpenOffice/OOBasicVersion/build_extension.py
```

The builder packages native Basic libraries and reuses the original toolbar PNG assets from LibreOffice/extension/icons/. Python is not a runtime dependency of the Basic macros.

## Implemented tranche

The current Basic sources include document/property helpers; Writer-native text cleanup operations; title case and paragraph keep-lines toggling; image inline anchoring and proportional downscaling; empty table-cell filling and banding; field/index refresh; Letter and tablet page layouts; core paragraph and heading style sizing; selected-text sizing; and a first-pass preparation workflow exposed at every 18–42 pt tier. Preparation preserves page dimensions and margins, applies palette styles and cleanup, formats paragraphs across several text stories, bands tables, attempts repeat headers, adds image-description captions, resizes graphics, fits oversized tables, transposes simple tables, converts simple tables to accessible paragraph lists, and refreshes fields/indexes.

The toolbar lists the complete original macro inventory, but many commands remain unimplemented or only partially equivalent. Static inventory currently finds 117 source macro names with a same-named Basic public procedure; 74 have no same-named procedure. The port also includes internal public helper procedures, so the total Basic public procedure count is higher than the source macro-name coverage. A matching procedure is not proof of behavioral parity. See PARITY.md for the feature boundary and known differences.

## Validation requirements

Run the structural tests under OpenOffice/OOBasicVersion/tests/, build the OXT from a clean checkout, then install it in Apache OpenOffice 4.1.x. Verify Basic library registration, toolbar dispatch, dialog behavior, regex semantics, text-story traversal, page geometry, tables, graphics, and representative ODT/DOCX round trips. Static source checks and a successful ZIP build are not proof of UNO runtime compatibility. The current preparation workflow intentionally does not auto-tag page-number candidates or format print-page-number bars, because the matching logic has not yet been ported safely.

The JSON migration plan remains at OpenOffice/py_to_aoob.json.
