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
| Large print | Core paragraph/list styles, heading scale, minimum font size across body, table cells, headers, footers, frames and footnotes; preparation pipeline with palette, cleanup, table banding, image captions/resizing, header setting attempt, table fit and field refresh | Partial; direct-size reset, legacy style metrics, page-number auto-tagging/bars and UNO traversal edge cases remain |
| Tables/lists | Fill empty cells, yellow/gray/black/no-fill cell banding, repeat-header property attempt, first-table/current-table transpose, current-table accessible-list conversion, one-row table-to-paragraph conversion, current-table row-major table-to-column-text conversion | Partial; transposes and list conversions copy plain cell strings only; complex header semantics, table-to-column reflow into page columns, border weights, cell-picture handling and integrity checks remain |
| Hyperlinks | Show addresses as text, show addresses while retaining links, and remove hyperlink attributes/styles | Initial main-text and table-cell equivalents; headers, footers, frames, footnotes and direct-formatting cleanup require fixture validation |
| Paragraph-style normalization | Common imported body styles reassigned to Standard at 18 pt; ABBYY Heading #n / Body text (n) / Other mappings; five legacy heading sizes, bold, baseline and character spacing; list-number materialization with preflight and rollback | Partial; normalization currently targets top-level body paragraphs; heading spacing tiers use a first-pass interpolation; list label/numbering UNO properties require runtime tests |
| TOC/reference pages | TOC literal cleanup on selected ranges, trailing TOC page-number detection/alignment, paragraph styling and bold page numbers, publisher-marker normalization, automatic reference-page tagging, manual tag/remove, red tag highlighting, own-paragraph splitting, pink page-number bars, right tab stops, tag validation/count/candidate report, table-edge advisory | Partial native Basic implementation; strict token heuristics, Roman/letter ranges, nested stories, style resolution and bar layout require Writer fixture validation |
| Preparation pipeline | Size tiers 18–42 pt; applies core styles, palette, selected cleanup, all-story minimum font sizing, yellow table bands, repeat-header attempt, image descriptions/resizing, table fit and field/index refresh; explicitly leaves page dimensions/margins untouched | Substantial first-pass equivalent; TOC cleanup and page-number formatting plus reference-page tagging and bars now have Basic entry points; full legacy style pipeline, exact page-nested story traversal, exact legacy page-token edge cases and runtime ordering still need validation |
| Remaining legacy VBA routines | Inventory required; selected helpers above | Deferred |
| Apache OpenOffice runtime | Not executed in this environment | Not validated |

## Implemented native Basic operations

- VistaTypeConversions: Writer-native regex replacements for the listed cleanup routines, full common Unicode fraction set, selected-text sizing.
- VistaTypeLegacy: hyperlink label/address conversion and link removal (main text and table cells; headers, footers, frames and footnotes not yet traversed), title-case conversion, paragraph keep-lines toggle, graphic anchoring and proportional downscaling, empty-cell fill, table banding, repeat-header property attempt, refresh fields/indexes, document inspection, counted fill-in line, image-description captions, preparation workflow, recursive paragraph sizing across body, table cells, headers/footers, frames, footnotes and endnotes; guarded table transpose and accessible-list conversions; TOC cleanup/formatting; reference-page auto/manual tagging, splitting, validation and pink bars; body style normalization; ABBYY style mapping; heading style tiers; fail-closed list-number materialization with rollback.
- VistaTypeLayout: Letter and tablet dimensions and mirrored binding-margin fallback.
- VistaTypePalette: initial paragraph/heading style sizing plus VistaType palette creation.
- VistaTypeCommands: command wrappers for implemented cleanup, graphics, table, paragraph, refresh and layout operations; preparation entry points for every 18–42 pt tier; size-tier entry points and tablet layout macro names.
- Builder and manifest include the additional VistaTypeLegacy library.

## Preparation workflow boundary

The Basic preparation macro intentionally preserves the existing page dimensions and margins. It normalizes only publisher marker spellings (`$pn`, `$ppn`, `ppn`) and does not guess which ordinary numeric paragraphs are page numbers. It does not yet reproduce automatic Roman/Arabic page-number candidate tagging, the pink print-page-number bars, TOC tab-stop setup, the complete legacy heading/list/border metrics, or all direct-formatting resets. It reports these limitations rather than claiming those steps completed.

## Known differences and cautions

- The current cleanup wrappers use doc.replaceAll, which may not traverse every text story (headers, footers, frames, footnotes, and table cells) the same way as the LibreOffice helper traversal. Do not claim full story-scope parity.
- Writer regular-expression syntax, especially replacement groups and line-break handling, must be validated in the target AOO version.
- Empty table-cell filling uses a simple trimmed-string test. It does not inspect embedded objects or reproduce the legacy Word raw-cell marker predicate exactly.
- Graphic sizing and anchoring are guarded per object but require real document tests, including grouped shapes and unusual anchors.
- The UI dispatch URI, Basic library registration, and XCU registration remain unverified in Apache OpenOffice 4.1.x.
- Commands still shown in dialogs but lacking a real Basic procedure must be considered unimplemented; dispatch failure is reported rather than treated as success.
- No OXT build or live AOO run has been performed in this environment.

## Hyperlink implementation boundary

The three `Links*` commands now use Writer text portions exposing `HyperLinkURL`. The implementation snapshots hyperlink portions before editing each paragraph and processes them in reverse order to reduce cursor invalidation. Main document paragraphs and table cells are traversed. Page-style header/footer stories, frames, footnotes, and endnotes are not yet traversed. The address-as-text operation unlinks the portion and keeps internal-anchor labels; the address-display operation restores the URL attribute after replacing the visible text. URI schemes and link-style behavior must be checked in Apache OpenOffice fixtures, especially mailto links and imported DOCX hyperlinks.

## TOC and reference-page implementation boundary

The Basic port now includes a selection-scoped TOC text cleanup pass, trailing page-token alignment for TOC paragraphs, automatic and manual $pg tagging, tag removal, red highlighting, page-tag paragraph splitting, a pink Print Pg Num bar, TOC/reference tab stops, and a validation summary. It also includes a first-pass normalization of common imported body paragraph styles to Standard (or Default Paragraph Style) at 18 pt.

The implementation is intentionally conservative but is not yet behaviorally identical to LibreOffice. Auto-tagging currently scans the main document text and uses a narrowed token-segment test; it does not reproduce every LibreOffice Roman/Arabic/letter-range edge case. Candidate reporting uses the same narrowed token test. The tagged-page count now counts paragraphs containing $pg, rather than raw search matches. TOC cleanup rewrites selected range text and can flatten character-level formatting in changed ranges. Paragraph-style normalization now recurses into table cells but does not yet cover headers, footers, frames, footnotes, and endnotes. The page-number bar uses Writer paragraph properties and tab stops that need testing in Apache OpenOffice 4.1.x, including documents with multiple page styles and existing tabs.

## Paragraph styles and list numbering

Common imported body paragraph styles can now be reassigned to the Writer default paragraph style, ABBYY FineReader heading/body aliases are mapped to standard Writer styles, and the five Heading styles can receive the legacy size/bold/baseline/character-spacing treatment. These adapters currently operate on top-level document paragraphs or paragraph styles; complete nested-story traversal and all legacy style families are still outstanding.

ListsToText is implemented as a fail-closed operation. It snapshots paragraphs with a non-empty NumberingStyleName or NumberingRules, requires a rendered label and NumberingStyleName for every candidate before editing, then materializes each label as literal text and clears numbering. This broadens candidate detection to include bullets; table-cell and other text-story list traversal remains incomplete. If a write fails, it attempts to remove inserted prefixes and restore the original numbering style. The rendered-label properties vary across Writer versions, so this must be tested against Apache OpenOffice before use on production documents.

## Follow-up corrections in this tranche

- Reference-page candidate recognition no longer accepts arbitrary alphanumeric strings merely because they contain a digit. The Basic token recognizer validates supported alphanumeric segments and hyphen placement; TOC trailing page numbers use a separate, narrower numeric/optional-letter/Roman test.
- The reference-page count command now counts paragraphs containing a page tag rather than counting raw search hits.
- Candidate reporting uses the same page-token recognizer as auto-tagging, so the preview and tagging heuristics are aligned.
- Imported body-style normalization now recurses into nested table cells. Other text stories remain a known gap.
- ListsToText now checks both NumberingStyleName and NumberingRules, rather than relying on NumberingIsNumber (which could omit bulleted lists). Rendered-label property availability and rollback behavior still require AOO runtime testing.

- Added TableToColumnText for simple unmerged tables. It snapshots all cell strings, inserts one paragraph per cell in row-major order, then removes the source table; merged/irregular tables are rejected. The operation preserves plain text only and has an attempted rollback for insertion failures.
