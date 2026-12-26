# VistaType Large Print for LibreOffice

VistaType Large Print for LibreOffice is a native Writer conversion library ported from the project's Microsoft Word/VBA implementation. The original Word implementation remains untouched.

The port concentrates on large-print document preparation. Braille and Duxbury workflows are out of scope.

## Project status

The conversion library is under active development. A Python function existing in the package does not imply that its UNO behavior has been validated in a running LibreOffice installation. See [port status](port-status.md) for capability-by-capability caveats.

## Start here

- [User guide](user-guide.md) ([ODT](VistaType-Users-Guide.odt))
- [Installation](getting-started.md)
- [Toolbar extension](toolbar.md)
- [Macro reference](macros.md)
- [Developer guide](developer.md)
- [Conversion API reference](api/conversions.md)
- [Large-print layout API](api/large-print.md)
- [Table conversion audit](guides/table-conversions.md)
- [Architecture and runtime model](architecture.md)
- [Validation and testing](testing.md)
- [Parity audit and known bugs](parity-audit.md)

## Design principles

- Keep conversion rules independent of menus, dialogs, active-window focus, and command-line startup.
- Make destructive transformations explicit.
- Preserve source files by default in future file-level workflows.
- Prefer pure transformation helpers where they can be tested without UNO.
- Mark UNO behavior as unverified until tested against real Writer documents.
