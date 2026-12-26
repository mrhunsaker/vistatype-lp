# VistaType Large Print for LibreOffice

A port of the Word/VBA [VistaType LP](../word/) large-print tools to a LibreOffice Writer extension, based
closely on the original implementation.

## Quick start

```bash
python3 extension/build_extension.py                  # writes built-extension/vistatype-lp.oxt
unopkg add --force built-extension/vistatype-lp.oxt   # with LibreOffice closed
```

In Writer, use the pink **VistaType Large Print** toolbar. On a copy of your document: set the page size if you
want to (**Page and graphics**), then **Convert** > **Do everything at** your size.

## Documentation

- [User guide](docs/user-guide.md) ([ODT](docs/VistaType-Users-Guide.odt))
- [Building](docs/building.md) and [installing](docs/installing.md)
- [Toolbar](docs/toolbar.md) and [every command](docs/macros.md)
- [Developer guide](docs/developer.md), [testing](docs/testing.md), [manual test](docs/manual-test.md)
- [Changelog](CHANGELOG.md)

## Tests

```bash
python3 -m unittest discover -s tests -v
```

Live tests need LibreOffice with `uno` and are skipped otherwise, so check the skip count. Tested on Linux with
LibreOffice 24.2; an earlier version also on 26.8. Windows is untested.

Licensed GPL-3.0-or-later; see [`../LICENSE`](../LICENSE).
