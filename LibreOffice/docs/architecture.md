# Architecture

The conversion engine is the shared product core. Writer commands and a future command-line application are adapters around that core.

```text
Writer menus / toolbar ─────┐
                            ├──> Application services
Future CLI controller ──────┘          |
                                       v
                            VistaType conversion core
                                       |
                                       v
                                LibreOffice UNO
                                       |
                                       v
                                Writer document
```

## Conversion core

- Accept explicit document objects and typed options.
- Return structured results where practical.
- Avoid global UI state.
- Keep destructive operations opt-in.
- Keep process, path, and UI concerns outside conversion rules.

## Writer adapter

The Writer adapter is responsible for document capability checks, UNO object interaction, and safe open/save/export/close behavior. UNO property support and cursor semantics must be checked against the installed LibreOffice version.

## Future CLI adapter

The CLI remains deferred until the conversion layer is complete. It should launch a dedicated headless LibreOffice process with an isolated profile and loopback-only UNO listener, preserve input files by default, and return machine-readable reports and meaningful exit codes.

## Runtime boundary

In-process macros should use LibreOffice's bundled Python/UNO runtime. An external CLI Python may only be used when it has UNO bindings compatible with the LibreOffice process it controls.

## Current Writer adapters

`macros.py` holds the commands. The extension's `toolbar.py` imports it, passes it the script context and offers the commands in seven dialogs. The extension bundles the package under `Scripts/python/pythonpath/`.
