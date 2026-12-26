# Building the extension

## What you need

Python 3 (any current version). Building needs no LibreOffice and no extra packages.

## Build

```bash
git clone https://github.com/mrhunsaker/vistatype-lp-for-libreoffice
cd vistatype-lp-for-libreoffice/LibreOffice
python3 extension/build_extension.py
```

The result is `built-extension/vistatype-lp.oxt`. Do not rename it: the toolbar buttons address the package by
that file name, and a renamed install gives `KeyError: 'vistatype-lp.oxt'`.

## What goes into the package

| In the `.oxt` | From |
|---|---|
| `description.xml` | `extension/description.xml` (version number) |
| `META-INF/manifest.xml` | `extension/META-INF/` |
| `Addons.xcu`, `WriterWindowState.xcu` | `extension/` (toolbar buttons and toolbar name) |
| `icons/` | `extension/icons/` |
| `Scripts/python/toolbar.py` | `extension/Scripts/python/` |
| `Scripts/python/pythonpath/vistatype_lp/` | `python/vistatype_lp/`, including `LargePrintTemplate.ott` |

## Rebuild the generated parts (only after changing them)

| Command | Needs | Updates |
|---|---|---|
| `python3 extension/make_icons.py` | Pillow | toolbar icons |
| `python3 templates/build_template.py` | LibreOffice with `uno` | bundled template |
| `python3 tests/fixtures/make_test_document.py` | LibreOffice with `uno` | manual test document |
| `python3 docs/command_reference.py` | nothing | command reference and guide section |
| `python3 docs/build_user_guide.py` | pandoc, LibreOffice | user guide `.odt` |

## Release checklist

1. Raise the version in `extension/description.xml`.
2. `python3 -m unittest discover -s tests -v` and check how many tests were skipped.
3. Add a `CHANGELOG.md` entry; regenerate the command reference and guide.
4. Build, install and click through the toolbar.
