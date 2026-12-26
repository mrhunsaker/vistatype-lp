# Apache OpenOffice Basic parity tracker

**Status:** expanded implementation tranche; Apache OpenOffice runtime validation remains outstanding.

The LibreOffice implementation remains the behavioral baseline. Native Basic is isolated in this directory; the parallel Python 2.7 implementation is unchanged.

| Area | Basic implementation now present | Parity status |
|---|---|---|
| Toolbar structure | Seven original toolbar groups, ordering, command membership, captions | UI structure mirrored; runtime dispatch unverified |
| UNO core | Writer document guard, property capability checks, guarded set, replace-all, inch-to-hmm conversion | Implemented; runtime validation pending |
| Text cleanup | Multiple spaces, underscores, tabs, manual breaks, zero-width spaces, NBSP, punctuation spacing, empty paragraphs, dash normalization, 18 common fraction glyphs, square bullets, edge spaces, tab/space combinations, legacy hyphens, separate en/em dash spacing | Implemented subset; regex and story-scope differences require fixture tests |
| Legacy helpers | Title case, keep-lines-together toggle, image inline anchoring, image downscaling, empty table-cell filling, table banding, repeat-header attempt, field/index refresh, document inspection, counted fill-in line | Initial equivalents; not yet UNO-tested |
| Page layouts | Six Letter presets and all ten tablet sizes in portrait/landscape, binding fallback | Implemented in Basic source; AOO page-style behavior unverified |
| Palette | Initial paragraph/character style creation and colors | Partial; table schemes, border structures, caption/description behavior remain |
| Large print | Initial 18 pt body paragraph formatting and selected-text sizing | Partial; full style normalization and pipeline not ported |
| Tables/lists | Fill empty cells, initial yellow/gray/black/no-fill cell banding, repeat-header property attempt | Partial; transpose, accessible-list conversion, complex header semantics and border parity remain |
| Hyperlinks | No equivalent yet | Deferred |
| TOC/reference pages | No equivalent yet | Deferred |
| Preparation pipeline | No complete equivalent | Deferred; must preserve page geometry and ordering |
| Remaining legacy VBA routines | Inventory required; selected helpers above | Deferred |
| Apache OpenOffice runtime | Not executed in this environment | Not validated |

## Implemented native Basic operations

- VistaTypeConversions: Writer-native regex replacements for the listed cleanup routines, full common Unicode fraction set, selected-text sizing.
- VistaTypeLegacy: title-case conversion, paragraph keep-lines toggle, graphic anchoring and proportional downscaling, empty-cell fill, table banding, repeat-header property attempt, refresh fields/indexes, document inspection, counted fill-in line.
- VistaTypeLayout: Letter and tablet dimensions and mirrored binding-margin fallback.
- VistaTypeCommands: command wrappers for implemented cleanup, graphics, table, paragraph, refresh and layout operations; size-tier entry points and tablet layout macro names.
- Builder and manifest include the additional VistaTypeLegacy library.

## Known differences and cautions

- The current cleanup wrappers use doc.replaceAll, which may not traverse every text story (headers, footers, frames, footnotes, and table cells) the same way as the LibreOffice helper traversal. Do not claim full story-scope parity.
- Writer regular-expression syntax, especially replacement groups and line-break handling, must be validated in the target AOO version.
- Empty table-cell filling uses a simple trimmed-string test. It does not inspect embedded objects or reproduce the legacy Word raw-cell marker predicate exactly.
- Graphic sizing and anchoring are guarded per object but require real document tests, including grouped shapes and unusual anchors.
- The UI dispatch URI, Basic library registration, and XCU registration remain unverified in Apache OpenOffice 4.1.x.
- Commands still shown in dialogs but lacking a real Basic procedure must be considered unimplemented; dispatch failure is reported rather than treated as success.
- No OXT build or live AOO run has been performed in this environment.
