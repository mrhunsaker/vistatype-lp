# Developer guide

## Layout (all paths inside `LibreOffice/`)

| Path | Contents |
|---|---|
| `python/vistatype_lp/conversions.py` | Cleanup, style, table, list, contents and fill-in functions |
| `python/vistatype_lp/legacy_ports.py` | Later ports of VBA routines: page, template, page tags, table workflows |
| `python/vistatype_lp/large_print.py` | Page presets and the base layout pass |
| `python/vistatype_lp/writer_util.py` | Shared helpers, style name resolution, `LARGE_PRINT_FONT` |
| `python/vistatype_lp/macros.py` | The only macro entry points |
| `extension/` | Toolbar, dialogs, icons and the `.oxt` build script |
| `tests/` | Unit and live tests; `fixtures/` holds the manual test document |
| `docs/` | This site and the user guide |
| `audit/` | Live probe used to check known bugs |

## Colors and template

`palette.py` holds every color (from `LargePrintTemplate.dotx`), the color styles, table banding and picture
descriptions. Banding is direct cell formatting, so rows added later need the table command run again. After
changing colors, rebuild `python/vistatype_lp/LargePrintTemplate.ott` with `python3 templates/build_template.py`.

## Page layouts and page number bars

`page_layout.py` defines the sizes (`TABLETS`, `PAPER_MARGINS`), stores the choice in the document property
`VistaTypePageLayout`, and builds the bars. The bar color and the color of `pn` must stay identical
(`BAR_PINK`, RGB F4A3D4). Word writes colors in BGR order, so convert VBA color numbers before using them.

## One-step command

`prepare.py` chains the tagger, the conversion, picture descriptions and table header repeat, then restores the
page geometry. Add further steps there, and keep steps that can damage content out of it.

## Apache OpenOffice

`OpenOffice/build_extension.py` translates these sources to Python 2.7. Avoid `nonlocal`, `:=`, `async` and
new libraries, guard LibreOffice-only properties with `has_property`, and run `OpenOffice/tests` after changes.

## Rules

- Use API style names (`Standard`, not `Default Paragraph Style`). Resolve Word names with `resolve_paragraph_style`.
- Only `macros.py` may export scripts. Every other module sets `g_exportedScripts = ()`.
- Change the large-print font only through `LARGE_PRINT_FONT`.
- Each change gets a `CHANGELOG.md` entry and matching documentation.

## Add a command

1. Write the function in `conversions.py` or `legacy_ports.py`, taking the document explicitly.
2. Add a wrapper with a one-line docstring to `macros.py` and list it in `g_exportedScripts`. The docstring is the dialog label.
3. Name it so one pattern in `toolbar.GROUPS` matches it. `test_extension.py` fails otherwise.
4. Describe it in `docs/command_reference.py`, run that script, then rebuild the guide.

## Build

```bash
python3 -m unittest discover -s tests -v    # tests
python3 extension/build_extension.py        # built-extension/vistatype-lp.oxt
python3 docs/command_reference.py           # command reference
python3 extension/make_icons.py             # icons (needs Pillow)
python3 docs/build_user_guide.py            # user guide (needs pandoc and soffice)
python3 tests/fixtures/make_test_document.py
python3 templates/build_template.py          # bundled template
zensical build                              # documentation site
```

Live tests skip when `uno` or `soffice` is missing, so check the skip count. The font test needs Atkinson
Hyperlegible Next installed only for on-screen appearance; it checks the font name.

## Known limits

- `TocFormatPageNumbers` changes every paragraph ending in a number.
- `ListsToText` refuses documents with bulleted items.
- `ParagraphFixSpacing` passes no spacing values, so it has no visible effect.
- The direct font reset does not cover frames, headers, footers or footnotes (the size reset does). Comment text
  typed with its own size is not reset.
- Full conversion and `PageSetup` use different margins.
