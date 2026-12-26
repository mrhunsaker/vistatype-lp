# Apache OpenOffice Basic parity tracker

**Status:** initial implementation tranche; not yet validated inside Apache OpenOffice.

The LibreOffice implementation remains the behavioral baseline. This folder is the independent native-Basic implementation; it does not import or execute the parallel Python 2.7 implementation.

| Area | Initial Basic implementation | Status |
|---|---|---|
| Seven toolbar groups and captions | Convert, Text Cleanup, Paragraph and Styles, Page and Graphics, Contents and Page Numbers, Tables and Lists, Tools | UI structure drafted; runtime validation pending |
| Toolbar icons | Build copies the exact PNG assets from `LibreOffice/extension/icons/` | Asset reuse configured; OXT packaging pending |
| UNO core helpers | Writer document guard, property capability checks, replace-all, measurement conversion | Implemented; runtime validation pending |
| Text cleanup | Multiple spaces, repeated underscores, tabs, manual line breaks, zero-width spaces, NBSP, punctuation spacing, empty paragraphs, dashes, compact fractions | Initial subset implemented; parity tests pending |
| Palette | Basic style creation and initial VistaType style set | Partial |
| Page layouts | Six Letter presets including binding-margin fallback | Partial; tablet presets not yet ported |
| Macro surface | Initial conversion/cleanup/style/page commands | Partial; remaining commands to port |
| Tables, lists, TOC, reference pages, graphics, preparation | Not yet implemented | Not started |
| Seven dialog contents | Current implemented command subset is wired; other groups are placeholders | Partial |
| Apache OpenOffice runtime | Not run in this environment | Not validated |

## Compatibility cautions

- The LibreOffice XCU menu labels and seven toolbar categories are retained.
- The OXT build copies the original icon files byte-for-byte from the LibreOffice extension.
- Macro URI resolution and Basic-library registration must be verified against Apache OpenOffice 4.1.x.
- Text search regular-expression semantics can differ between office-suite versions; each operation needs fixture-based validation.
- A command must not be considered complete until it has an equivalent Basic implementation and is tested in Apache OpenOffice against the LibreOffice baseline.
