# VistaType Large Print — Apache OpenOffice Basic

This is the separate native Apache OpenOffice Basic implementation. It is intentionally isolated from the parallel Python 2.7 implementation in `OpenOffice/` and from the LibreOffice source in `LibreOffice/`.

**Current state:** first implementation tranche. Not yet validated in an Apache OpenOffice process; do not treat this as a release-ready extension.

## Build

From the repository root, using Python 3.9+ for packaging only:

```bash
python3 OpenOffice/OOBasicVersion/build_extension.py
```

The builder packages Basic modules and reuses the exact toolbar PNGs from `LibreOffice/extension/icons/`. No Python runtime is bundled or required by the Basic macros.

## UI

The seven toolbar categories and their labels mirror the LibreOffice extension: Convert, Text Cleanup, Paragraph and Styles, Page and Graphics, Contents and Page Numbers, Tables and Lists, and Tools.

## Implementation status

See [PARITY.md](PARITY.md). Only the listed initial tranche is implemented. Other commands are intentionally not exposed as complete functionality yet. The JSON migration plan remains at [../py_to_aoob.json](../py_to_aoob.json).

## Runtime validation

The current environment cannot launch Apache OpenOffice. Validate macro library registration, script URI dispatch, dialogs, toolbar icons, and all UNO property behavior in Apache OpenOffice 4.1.x before claiming compatibility.
