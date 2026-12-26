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

The current Basic sources include document/property helpers; a first set of Writer-native text cleanup operations; title case and paragraph keep-lines toggling; image inline anchoring and proportional downscaling; empty table-cell filling; field/index refresh; Letter and tablet page layouts; initial palette styles; selected-text sizing; and the seven toolbar dialog structures.

The toolbar lists the complete original macro inventory, but many listed commands are not yet implemented. Do not infer parity from their presence in the UI. See PARITY.md for the current feature boundary and known differences.

## Validation requirements

Run the structural tests under OpenOffice/OOBasicVersion/tests/, build the OXT from a clean checkout, then install it in Apache OpenOffice 4.1.x. Verify Basic library registration, toolbar dispatch, dialog behavior, regex semantics, text-story traversal, page geometry, tables, graphics, and representative ODT/DOCX round trips. Static source checks and a successful ZIP build are not proof of UNO runtime compatibility.

The JSON migration plan remains at OpenOffice/py_to_aoob.json.
