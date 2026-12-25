# LibreOffice Large-Print Port Status

> **Update, 2026-12-24.** Menu commands, a toolbar extension and the Atkinson Hyperlegible Next default have been added since the notes below. See `docs/developer.md` for current known limits.

This inventory tracks functional parity against the Word/VBA large-print macros.
"Implemented" means a Python/UNO function exists; it does not mean live Writer
integration has been verified. No item in this file should be treated as
production-validated until the Windows/Linux test matrix is completed.

> **Live audit, 2026-12-21.** Running the functions in this file against LibreOffice 24.2.7 showed that "Initial implementation" does not mean "works": 0 of 28 live checks pass. The default pipeline `run_large_print_conversion` raises, `set_table_border_weights` removes borders, all table-replacement functions fail, and the graphics, hyperlink, small-caps, keep-with-next and custom-style cleanup functions do nothing. See [parity-audit](docs/parity-audit.md) and `bug_remediation.json`. Port pass 1 (2026-12-22) added 51 more routines (`legacy_ports.py`, `docs/api/legacy-ports.md`). Fix pass 1 (2026-12-22) corrected most of them: live checks now pass 29/29 and `tests/test_live.py` covers the repaired functions. "Initial implementation" rows without a live test are still unverified.

## Reference-page tagging (partial)

The port now includes pure helpers to normalize a candidate token, conservatively
recognize common standalone Arabic/alphanumeric/Roman-number shapes, manually
prefix a recognized token with $pg, and count existing tags. Automatic tagging
is deliberately not implemented as a bulk Writer rewrite: the Word macro depends
on Word wildcard matching, temporary paragraph insertion around graphics and
tables, and review of false-positive candidates. The pure detector must be used
as a review aid, not as an authoritative classifier. A pure formatter now builds
the legacy duplicated reference layout (NBSP + payload + tab/pn + payload + NBSP),
and a non-destructive validation report separates leading tags, empty tags, and
non-leading occurrences. Publisher spellings `$pn`, `$ppn`, and `ppn` can be
normalized, and a conservative paragraph-level candidate review helper reports
standalone number-shaped paragraphs without rewriting them. The Writer adapter
applies `Print Pg Num` and replaces a leading tag paragraph with that layout. A pure cleanup helper removes only empty leading `$pg` markers and preserves nonempty or misplaced markers for review. Character-color treatment, exact
tab-stop geometry, paragraph-boundary behavior, graphics/table adjacency, and
live UNO cursor semantics remain unverified. The interactive validation dialog
is not ported; the report helper is its current non-UI foundation.

## Implemented function groups

| Capability | LibreOffice function(s) | Status |
|---|---|---|
| Base page/font setup | `apply_large_print`, `set_large_print_styles` | Initial implementation |
| Common paragraph style normalization | `normalize_paragraph_styles` | Initial implementation |
| Text cleanup pipeline | `cleanup_text_artifacts` | Initial implementation |
| Repeated spaces/tabs | `remove_multiple_spaces`, `remove_tabs_before_after_paragraph_marks`, `replace_tabs_with_single_space`, `remove_tab_space_combinations` | Initial implementation |
| Punctuation and dash cleanup | `remove_spaces_before_punctuation`, `normalize_hyphen_spacing`, `normalize_dash_spacing` | Initial implementation |
| Unicode cleanup | `delete_zero_width_spaces`, `replace_nonbreaking_spaces`, `replace_compact_fractions`, `delete_square_bullet_characters` | Initial implementation |
| Hyperlinks | `convert_hyperlinks_to_text`, `convert_hyperlinks_to_addresses`, `remove_hyperlink_formatting` | Initial implementation |
| Small caps / ordinals | `convert_small_caps_to_uppercase`, `convert_superscript_ordinals_to_text` | Initial implementation |
| Graphics | `resize_images_to_page`, `set_images_inline` | Initial implementation |
| Tables | `set_table_border_weights`, `convert_horizontal_lists_to_vertical`, `convert_table_to_accessible_list`, `set_table_header_row`, `fill_empty_table_cells`, `fill_empty_cells_in_table`, `fill_empty_cells_in_document`, `transpose_writer_table`, `transpose_first_table` | Initial implementation; text-only transformations, UNO validation pending |
| Paragraph pagination | `set_paragraph_keep_with_next`, `toggle_paragraph_keep_with_next`, `toggle_paragraph_space_after` | Initial single-paragraph Writer property helpers; style-spacing and UNO behavior pending validation |
| Fill-in content | `insert_fill_in_line`, `insert_fill_in_to_margin`, `insert_counted_fill_in_line` | Initial fixed-width underscore implementation; pagination fidelity pending |
| Headers and footers | `remove_headers_and_footers` | Initial implementation |
| Blank paragraphs | `remove_empty_paragraphs` | Initial implementation |
| Full conversion orchestration | `run_large_print_conversion` | Initial implementation |

## Not yet ported from the Word implementation

The following areas still require dedicated UNO implementations and fixture
documents before the port can claim broad functional parity:

- Template attachment, template detection, and VistaType style-definition
  import/export.
- Reference print-page-number creation, automatic document tagging, and pagination-aware formatting; current manual tagging, publisher-marker normalization, conservative candidate review, non-destructive validation reporting, and basic duplicated marker layout are initial implementations.
- Exact italic-to-dashed-underline behavior and text-color normalization. The ABBYY cleanup that replaces tabs only in underlined text portions with underscores now has an initial Writer adapter; underline enum semantics and run mutation require live UNO verification.
- OCR/ABBYY-specific header and paragraph repairs, including nuanced punctuation
  and dash rules beyond the initial general cleanup functions. ABBYY paragraph-style
  normalization now maps Heading #1–#9, Body text (1)–(9), and Other to standard
  Writer styles; the live UNO adapter remains unverified.
- Automatic-list-to-text conversion and list-specific indentation repair.
- Exercise-specific fill-in placement, exact right-margin matching, and legacy
  document formatting behavior beyond the initial fixed-width underscore helpers.
- Full table tools: row/column header tagging beyond repeating first-row
  headers, transcriber notes, rotation, pseudo-columns, real columns, and
  integrity validation. Transpose, fill-empty-cells, and basic accessible-list
  conversion have initial implementations.
- Text-box/frame removal and image-adjacent paragraph insertion.
- Table-contained image handling and cell-specific image sizing.
- TOC bold-run preservation and exact tab-stop configuration; reference print-page-number paragraph layout and pagination behavior.
- Page color/display configuration and Writer UI preferences.
- Document setup metadata, compatibility checks, and template path metadata.
- DAISY/NIMAS-specific features are excluded from the large-print-only scope
  unless later requested.

## Validation blockers

- The 2026-12-21 audit ran the code against a headless LibreOffice 24.2.7 on Linux (see `audit/live_probe.py`). Windows and the 26.8.x baseline are still untested, and the older notes in this file that say no runtime was available predate that audit.
- The initial helper tests cover fill-in insertion semantics and empty-cell
  replacement using fakes; table transposition still needs dedicated mocked and
  live UNO tests.
- UNO API property names, enum values, search behavior, and object enumeration
  must be verified against current LibreOffice builds on Windows and Linux.
- Representative ODT and DOCX fixtures are required, especially documents
  containing tables, anchored graphics, mixed direct formatting, and multiple
  page styles.

## Safety policy

The automatic pipeline applies page/style defaults and common text cleanup,
sizes graphics down, and adjusts table borders. It does not automatically
delete headers/footers, flatten tables or lists, remove custom styles, or
rewrite hyperlinks. Those potentially destructive operations remain explicit
functions until fixture-based validation establishes safe defaults.


### Multiple blank paragraph cleanup

- Added pure helpers `is_blank_paragraph_mark_text` and `collapse_multiple_blank_paragraphs` to reproduce the legacy VBA rule: collapse adjacent blank paragraphs to one, while tabs and nonbreaking spaces remain nonblank.
- Added unit-test coverage for consecutive blank runs and the intentional whitespace distinction.
- A Writer document adapter and live UNO validation are still outstanding.


### Legacy hyphen and dash cleanup

- Added pure text transforms for legacy hyphen and dash cleanup.
- Hyphen cleanup removes soft hyphens, collapses repeated hyphens, and removes adjacent ASCII spaces.
- En-dash and em-dash cleanup each collapse repeated glyphs and remove adjacent ASCII spaces, matching the original VBA routines rather than the separate accessibility-oriented spacing normalizer.
- Added unit tests for the transformations and invalid dash arguments.
- Added Writer adapters `normalize_legacy_hyphens` and `normalize_legacy_dashes` using Writer find/replace operations, with mocked descriptor tests.
- These adapters are distinct from the existing accessibility-oriented document normalizers. Regex behavior and formatting preservation still require live UNO verification.


### Legacy Word square-bullet compatibility

- Extended square-bullet cleanup to include U+F0B7, the private-use code point used by the original VBA macro's `ChrW(61623)` search.
- Added a regression test ensuring the legacy code point is removed while surrounding text remains.
- Existing hyperlink conversion routines already cover both preserving visible labels and replacing labels with target addresses; Writer URL-field behavior still requires runtime validation.


### Hyperlink email-address normalization

- Added `strip_mailto_prefix` and integrated it into URL-to-visible-address conversion.
- This matches the legacy macro's final removal of the `mailto:` scheme without removing matching text from unrelated URLs or the middle of an address.
- Added tests for lowercase, uppercase, non-leading occurrences, and plain addresses.
- Writer URL-field mutation remains subject to live UNO validation.


### Test discovery maintenance

- Moved the `unittest.main()` guard to the end of `test_conversions.py`, ensuring all appended test classes are defined before direct script execution starts test discovery.
- Exported `strip_mailto_prefix` from the package root so callers can use the same normalization rule independently of the Writer adapter.


### Legacy body-style normalization coverage

- Expanded Writer paragraph-style normalization to include the full set of body-text and indent variants explicitly handled by the legacy Word macro: Body Text 3, both Body Text First Indent variants, and Body Text Indent variants 1–3.
- The mapping remains intentionally limited to body-style aliases. Heading, list, and semantic styles are not reassigned.
- Added a regression test asserting the alias set is present. Actual Writer style enumeration and imported-document behavior still require UNO runtime validation.


### Automatic-list conversion groundwork

- Added pure normalization for list labels already materialized as text.
- Translates legacy Symbol U+F0B7 and Wingdings U+F0FC bullets to a standard bullet, normalizes label-to-body tabs for recognized bullet/number/letter labels, and collapses repeated spaces.
- Added a sequence helper and regression tests.
- This is not full automatic-list conversion. Obtaining Writer's rendered hierarchical numbering labels and safely removing numbering metadata still requires UNO integration tests. Nested outline numbering, restart rules, and label formatting remain open.


### Writer automatic-list materialization adapter

- Added a fail-closed Writer adapter that snapshots candidate list paragraphs and their rendered labels before mutation.
- If any rendered label is unavailable, the adapter raises before modifying the document.
- Before mutation it captures each rendered label, paragraph text, and original numbering style, then preflights the numbering property across all targets.
- It prefixes labels and clears automatic numbering; if a write fails, it attempts reverse-order restoration of original text and numbering styles. Rollback is best-effort, not an atomic document transaction.
- Added pure materialization tests plus mocked Writer-adapter tests for successful conversion and rollback after a simulated numbering-clear failure.
- UNO property availability and actual numbering-clear behavior are not verified in a live LibreOffice runtime. The adapter remains experimental and must be exercised on nested, restarted, multilevel, and mixed bullet/numbered fixtures before production use.


### Unicode and control-character literal correction

- Corrected over-escaped Unicode literals in TOC cleanup, NBSP handling, soft-hyphen removal, square-bullet compatibility, list-label normalization, and paragraph text assembly.
- Corrected CR/LF handling in the blank-paragraph helper and trimming logic.
- Updated helper test fixtures to use actual Unicode and control characters rather than backslash-letter text.
- This was a source-level correction; the suite has not been executed in a live LibreOffice/UNO runtime. Writer find/replace semantics still require runtime testing.

### Follow-up test-fixture repair

- Repaired a multiline fill-in assertion that was inadvertently split while converting escaped newline fixtures to actual control characters.
- Added missing imports for helper functions exercised by existing conversion tests.
- The test source has been reviewed, but execution is still pending a Python/LibreOffice-capable test environment.


### TOC paragraph-string compatibility
- Updated trailing TOC page-number detection to accept Writer paragraph strings with no paragraph terminator, while retaining newline-terminated input support.
- Added regression coverage for the no-terminator case. Pure-Python test execution and live Writer cursor/formatting validation remain outstanding.


### Hyperlink conversion parity correction

- Corrected convert_hyperlinks_to_text to distinguish internal Writer URL fields (nonempty SubURL, preserving their visible label) from external links (replacing the label with the URL address), matching the legacy Word routine.
- Added a case-insensitive document-wide mailto: removal stage and mocked tests for internal versus external links.
- The adapter fails closed for URL fields that do not expose SubURL, rather than guessing link type. Writer URL-field property availability, field unlinking semantics, and text-field replacement behavior still require live UNO verification.


### Tab/space combination parity correction

- Corrected `remove_tab_space_combinations` to delete adjacent runs of ordinary spaces and tabs in either order, matching the legacy Word wildcard macro.
- The previous Writer implementation replaced those runs with a single space; the legacy macro deletes the combinations.
- Added mocked find/replace descriptor coverage for both patterns. Writer regular-expression behavior and formatting preservation still require live UNO verification.


### Additional legacy cleanup parity audit

- Audited the legacy `Dx_Replace_Underscore_With_Single_Underscore` routine: it uses a wildcard run match (`_{1,}`) and replaces each run with one underscore. The Writer adapter `collapse_repeated_underscores` uses the equivalent two-or-more match and is intentionally document-wide; the original Word macro operates on the current selection. The VBA routine clears find formatting before the search, so it does not establish an underline-only restriction.
- Confirmed `Lp_Replace_Multiple_Para_Marks_No_Warning` collapses consecutive blank paragraphs to one using a test that strips CR and trims ordinary spaces only. Existing pure helpers match this exact blank predicate. A Writer paragraph-removal adapter is still deferred because paragraph-boundary deletion and table-cell behavior need live UNO fixtures.
- Confirmed `Lp_ReplaceNBSP_ExcludePrintPgNumbAndTables` skips paragraphs in tables. Its style exclusion compares against the misspelled `Print Pg Numb`, while the actual style is `Print Pg Num`; therefore that style is not protected by the legacy code. The existing general `replace_nonbreaking_spaces` is document-wide and must not be presented as parity for this table-excluding macro. A dedicated Writer adapter remains outstanding pending reliable table-cell paragraph detection.
- `Lp_Remove_Tabs_Before_and_After_Para_Marks` uses Word wildcard paragraph-mark patterns. The current Writer adapter uses Writer regex patterns at paragraph boundaries; exact behavior around table cells, empty paragraphs, and trailing document paragraphs remains unverified without UNO tests.


### Small-caps conversion parity correction

- The legacy Word macro replaces small-caps formatting with uppercase formatting: it clears SmallCaps and enables AllCaps. The Writer adapter previously uppercased the run's literal text but left its character case mapping set to SMALLCAPS.
- Updated the adapter to uppercase the text and clear the character case mapping (NONE), with a mocked regression test for both effects. Exact Writer enum support and formatting behavior still require live UNO validation.
- Audited header/footer removal: the current Writer helper disables header/footer display on page styles, whereas the VBA macro deletes the header/footer range contents. These are not identical: disabled content remains stored and may reappear if the setting is re-enabled. The current function is therefore visibility removal, not destructive content deletion; a content-clearing adapter needs separate handling for page-style variants and linked styles.
- Audited ordinal conversion: the Writer adapter clears positive CharEscapement values on suffix runs st, nd, rd, and th; the VBA macro finds those suffixes with Word's Superscript formatting flag and clears superscript. Property equivalence and run boundaries require live Writer validation.
- Audited compact-fraction expansion: the Writer glyph map covers common Unicode fractions, but exact parity depends on the complete legacy macro glyph list and remains under source comparison.


### Compact-fraction parity correction

- Completed the Unicode fraction map after comparing the entire legacy VBA routine. The Writer map now includes 1/7 (U+2150), 1/9 (U+2151), and 1/10 (U+2152), which were previously omitted.
- Added a mocked regression test asserting all 18 glyph-to-text replacements from the legacy macro. Writer replacement behavior and character-formatting preservation still need live UNO validation.


### Correction (2026-12-21): header/footer removal

The note below that disabled header/footer content "remains stored" is wrong for LibreOffice 24.2: setting `HeaderIsOn` to false discards the header text and re-enabling shows an empty header. `remove_headers_and_footers` is therefore destructive, like the VBA macro (BUG-024).

### Further legacy style and paragraph-cleanup audit

A source comparison against the Word/VBA implementation identified the following
parity boundaries. These are recorded as gaps rather than represented as completed
Writer conversions:

- **Strong style conversion is outstanding.** The Word routine finds text using the
  built-in `Strong` character style, applies bold formatting, and then invokes
  custom-style cleanup. There is no Writer adapter that reliably converts
  `Strong` character-style portions to direct bold formatting. A style-name
  replacement alone would not prove that the resulting text retains the intended
  bold appearance.
- **Custom-style cleanup is intentionally conservative and not equivalent.** The
  Word routine preserves its explicit VistaType style whitelist and all built-in
  styles. It first reassigns text using non-whitelisted custom paragraph/linked
  styles to Normal, then deletes those styles. The current Writer
  `remove_unused_custom_styles` only deletes unused user-defined styles; it does
  not neutralize in-use custom paragraph styles, and it handles character styles
  separately. Do not describe it as a port of the Word routine. A faithful Writer
  implementation needs family/type-aware usage discovery, a verified whitelist,
  and rollback-safe reassignment before style deletion.
- **Tab trimming has source-level pattern parity, not runtime parity.** The Word
  patterns remove one-or-more tabs immediately before or after paragraph marks.
  The Writer adapter uses leading/trailing tab regular expressions. Whether
  Writer's regex engine treats paragraph boundaries, final paragraphs, and table
  cell paragraphs identically remains unverified.
- **Blank paragraph behavior differs at the Writer adapter level.** The pure
  `collapse_multiple_blank_paragraphs` helper matches the legacy blank predicate
  and collapses each adjacent blank run to one. The existing Writer
  `remove_empty_paragraphs` uses a document-wide empty-paragraph replacement
  and removes empty paragraphs rather than retaining one blank paragraph per
  run. It is not parity for `Lp_Replace_Multiple_Para_Marks_No_Warning`; a
  paragraph-object adapter remains deferred until safe paragraph-mark deletion
  is validated, especially in table cells and at document boundaries.
- **Table-aware NBSP cleanup is outstanding.** The Word routine excludes all
  paragraphs inside tables. It also contains a style-name typo
  (`Print Pg Numb` rather than `Print Pg Num`), so the apparent print-page
  exclusion does not work. The existing Writer `replace_nonbreaking_spaces`
  remains a general document-wide transform and must not be presented as
  equivalent. A dedicated adapter requires reliable detection of paragraphs
  in table cells and explicit tests for nested tables and page-number paragraphs.
- **Header/footer semantics differ.** `remove_headers_and_footers` disables
  header/footer display on page styles; the Word macro deletes header/footer
  range contents across sections. The Writer helper is reversible visibility
  suppression, not content deletion. A destructive content-removal function
  needs separate treatment of all page styles, first/left/right variants, and
  linked header/footer content.
- **Strong/style cleanup and destructive paragraph operations remain excluded
  from the automatic conversion pipeline** until fixture-based validation
  establishes safe behavior. Existing functions should be understood by their
  actual documented behavior, not inferred VBA parity.


### Follow-up audit: text formatting, hyphens, ordinals, and image paragraphs

A further comparison of the legacy cleanup macros with the Writer adapters found:

- **Small caps:** Word uses a formatted find/replace to turn Small Caps off and All Caps on. The Writer adapter uppercases the run's literal text and clears `CharCaseMap`. Both can produce uppercase display, but they are not structurally identical: Writer changes stored text, whereas Word retains the underlying mixed-case text with All Caps formatting. The Writer choice is intentional for portability/accessibility, but round-trip text fidelity differs and should be documented to users.
- **Ordinal suffixes:** the VBA routine clears superscript formatting for `st`, `nd`, `rd`, and `th` wherever those runs are superscripted; it does not require a preceding number. The Writer adapter applies the same suffix whitelist and checks positive `CharEscapement`. This is a reasonable mapping, but UNO's relationship between `CharEscapement` and Word's `Superscript` needs a fixture covering superscript, subscript, baseline, and mixed-format suffixes.
- **Hyphens:** the VBA macro removes optional hyphens, collapses one-or-more ordinary hyphens to one, and removes spaces immediately before and after hyphens. The Writer legacy adapter removes U+00AD, collapses repeated hyphens, and strips surrounding ASCII spaces. The source intent is aligned; the regex implementation still needs tests for U+00AD, soft hyphen variants, tabs, non-ASCII spaces, and punctuation-adjacent hyphens. Do not conflate this with the separate accessibility normalizer that inserts dash spacing.
- **En/em dashes:** the VBA routines separately collapse repeated en/em dash glyphs and remove ASCII spaces on both sides. The Writer legacy dash helper is designed for the same behavior. Runtime regex semantics and exact preservation of non-ASCII whitespace remain unverified.
- **Underlined tabs:** Word's Find/Replace matches tabs with single underline formatting and replaces them with an underscore that remains underlined. The Writer adapter replaces tabs in runs whose `CharUnderline` is nonzero. This is broader than Word's explicit single-underline match if Writer reports other underline styles as nonzero; it may also lose run formatting when `setString` is used. A safer adapter should check the exact underline enum and verify formatting after replacement.
- **Paragraph after image:** Word inserts a paragraph mark immediately after every inline image unless one is already present. No Writer adapter has been confirmed to provide equivalent behavior across inline images, anchored frames, and images inside tables. This remains outstanding; do not assume image resizing/inlining covers it.
- **Multiple spaces:** Word replaces runs of two or more ordinary spaces with one, using a selection/temp-document workflow when text is selected. The Writer document-wide regex helper can implement the whole-document case, but selection-scoped behavior and preservation of mixed formatting are not part of the current conversion API.
- **ABBYY headings/body styles:** the existing Writer mapping matches the source style-name mapping for Heading #1–#9 and Body text (1)–(9), including capping headings 6–9 at level 5. Writer's `ParaStyleName` reassignment is not necessarily equivalent to Word's paragraph range style assignment when direct formatting or linked styles are involved; preserve the existing caveat pending real-document tests.

No additional destructive Writer adapter was added during this audit. The source comparisons above identify behavior that can be tested against representative ODT/DOCX fixtures before implementation is marked complete.


### Follow-up audit: graphics, tables, hyperlinks, and page/layout parity

A source comparison of the legacy Word macros with the current Writer adapters identified these boundaries:

- **Graphics sizing is not yet equivalent.** The legacy `Lp_ResizePicturesAndShapesToFitPageWidthAndPageHeight` computes available width from the active page setup's page width minus left and right margins. It processes both floating `Shapes` and inline shapes, and only reduces objects wider than that width. Floating shapes have aspect-ratio locking enabled before width is changed. Inline pictures are reduced to the available width; the macro additionally compares `ScaleHeight` and `ScaleWidth` and adjusts height scaling when the picture is proportionally too tall. The Writer `resize_images_to_page` instead uses caller-supplied fixed width/height defaults (6.9 by 9.5 inches), traverses the main text enumeration for `TextGraphicObject` instances, and proportionally scales both dimensions to fit both bounds. It does not derive usable dimensions from each page style, explicitly distinguish inline from floating anchors, or establish coverage for graphics in headers/footers, frames, text boxes, or table cells. Its silent per-object exception handling can also conceal skipped objects. Treat it as a useful bounded-resize helper, not a parity port. A page-style-aware implementation needs defined behavior for multiple page styles, orientation, margins/gutter, and anchored graphics before replacing the legacy behavior.
- **Inline-image conversion is a separate operation.** Writer `set_images_inline` changes enumerated graphic objects to `AS_CHARACTER` anchoring and enables size protection. The cited Word resize macro does not change anchors. Therefore image inlining must remain an explicit, independently documented layout transformation; it must not be folded into a width-resize parity claim. It also needs fixture coverage for anchored frames, graphics inside tables, and non-body stories.
- **Table border widths have a source-level tier mismatch.** The Word table macro uses 2.25 pt for base sizes 14–20, 3 pt for 22–28, 4.5 pt for 30–36, and 6 pt for 38–42. The Writer helper uses corresponding tiers for general numeric values, but maps sizes below 22 to 35 hundredth-mm (approximately 1 pt), not 2.25 pt; its subsequent tiers are 53, 71, and 106 hundredth-mm (approximately 1.5, 2, and 3 pt), which are also materially thinner than the Word values. Writer assigns outer and inner six border lines uniformly and does not explicitly clear diagonal borders or shadow. It also sets a solid line style using a numeric value whose UNO enum mapping needs runtime confirmation. This helper is not parity and its tier table should be corrected only with explicit unit conversion and fixture tests. The Word macro additionally sets the application default border width; that is application state and has no current Writer equivalent in this function.
- **Table border scope differs from the larger normalization routine.** The Word `Lp_Set_Table_Border_Weights` sets six table border categories and disables diagonal borders/shadow. `Lp_Normalize_Styles` separately configures box paragraph styles, the Print Pg Num paragraph style, and all table inside/outside borders using the same size tier. Writer `set_table_border_weights` only updates table borders; it does not port the box-style or Print Pg Num border work. No claim of complete border normalization should be made from the current helper.
- **Repeating header behavior remains unverified.** The Writer `set_table_header_row` sets `RepeatHeadline` and `HeaderRowCount`, and only allows a repeated header beginning at row zero. This is a plausible Writer-specific API mapping, not proof of Word repeat-header parity. It needs multi-page table fixtures, imported DOCX tables, nested tables, and checks of header-row formatting and split behavior in the target LibreOffice versions.
- **Hyperlink conversion has important unresolved field semantics.** The Word text-conversion routine unlinks internal hyperlinks while retaining their displayed text, replaces external hyperlink labels with `.Address`, then removes `mailto:` globally. The Writer adapter classifies URL fields using nonempty `SubURL`, replaces the field anchor text, and then runs a document-wide mailto replacement. The address-conversion adapter replaces anchor text with the URL property after stripping a leading mailto scheme, but does not recreate active hyperlinks through Word's AutoFormat behavior and does not append a bookmark fragment equivalent to Word's `Address#SubAddress`. The Writer code currently changes anchor text without an explicit, verified field-unlink operation; whether the field remains active, is replaced, or retains hidden field behavior must be tested in UNO. Internal bookmark links, external URLs with fragments, mailto links, hidden labels, and linked text spanning multiple portions need fixtures. Do not describe these functions as fully equivalent until those cases are validated.
- **Page-number formatting is only a text-layout approximation.** The legacy Word macro counts tags, removes empty tags, replaces each nonempty leading `$pg` paragraph with a nonbreaking-space / payload / tab-`pn` / payload / nonbreaking-space structure, applies Normal formatting at the base font size, applies the Print Pg Num style, removes the tag, recolors the generated NBSP and `pn` marker, removes empty paragraphs before tables, and restores the user's bookmark/cursor context. The Writer adapter `format_tagged_reference_page_paragraphs` currently creates a duplicated marker layout and applies a paragraph style, but does not reproduce the character-color treatment, exact tab-stop geometry, base-font normalization, empty-paragraph-before-table cleanup, bookmark restoration, or interactive tag-count/message flow. The separate pure helper's output should be regarded as a candidate text transform, not full page-number formatting parity. Cursor replacement behavior and paragraph boundaries still need live UNO tests.
- **Large-print page setup is not yet a complete port of document setup.** The legacy setup reads the active section's page dimensions, margins, orientation, mirrored-margin flag, gutter, and media metadata, and the normalizer adjusts document styles, list indents, paragraph spacing, character spacing, heading sizes/spacing, box styles, Print Pg Num borders, and table borders according to the base font size. Writer `apply_large_print` currently applies one named paper preset to the current page style, updates Default Paragraph Style and Text Body plus three heading styles, and optionally sets paragraph spacing. It does not inspect or normalize all page styles/sections, mirror margins or gutter, media metadata, list paragraph indents, character tracking, all five heading styles, the VistaType color/box/TOC/Print Pg Num style families, or table borders. Its 12–72 point validation and fixed preset margins are new Writer policy rather than direct legacy parity. Multi-section documents and mixed page styles must be addressed before calling the layout conversion complete.

No behavior was changed in this audit. The findings define implementation and fixture requirements; the LibreOffice test suite and all UNO property/cursor behavior remain unexecuted in a live runtime.


### Table border width tier correction

The earlier audit identified a numeric mismatch and the Writer tier conversion has now been corrected. `table_border_width_hmm(base_font_size)` converts the legacy Word widths (2.25, 3, 4.5, and 6 pt) into Writer's 1/100 mm unit using `round(points * 2540 / 72)`, yielding 79, 106, 159, and 212. Thresholds are <22, <30, <38, and 38+ points, matching the legacy size bands 14–20, 22–28, 30–36, and 38–42. The helper is exported and regression tests cover all tier boundaries and string numeric input. This corrects the prior status note's mistaken characterization of the existing tier mapping as merely an approximation; the old values were materially too thin. It does not resolve live UNO verification of TableBorder assignment, line-style enum values, diagonal borders, shadows, or style-level border normalization. The tests were added but not executed in a LibreOffice UNO runtime.


### Page-style-aware image sizing addition

Added `page_style_content_area_hmm(page_style)` and exported `resize_images_to_page_style(doc, page_style_name)`. The new path reads Writer page-style Width/Height and the four physical margins in 1/100 mm, rejects invalid or nonpositive content areas, and proportionally reduces enumerated main-text graphic objects to fit the resulting rectangle. It never enlarges graphics. The page-style name is mandatory: this avoids silently applying an arbitrary current-page assumption to a document that may contain multiple styles.

This is a scoped improvement, not full parity with the Word picture/shape macro. It does not infer the page style for each graphic anchor, handle mirrored margins or gutter, account for header/footer reservations, distinguish inline and floating shape rules, or prove coverage of graphics in tables, frames, text boxes, headers, and footers. It also uses both available width and height constraints, whereas the legacy routine's primary width calculation and inline/floating handling differ. The earlier fixed-dimension `resize_images_to_page` remains available for compatibility. Pure tests cover content-area arithmetic and invalid dimensions; no live UNO runtime test has been run.


### Table-border tier boundary correction

The border-width helper now handles the sub-14 pt case explicitly. The legacy table macro assigns the 2.25 pt tier to the enumerated 14, 16, 18, and 20 pt sizes; the broader legacy style-normalization routine independently specifies a 0.5 pt fallback below 14 pt. The Writer helper now returns 18 hundredth-mm (0.5 pt) below 14, then 79, 106, 159, and 212 hundredth-mm for the 14–21.99, 22–29.99, 30–37.99, and 38+ bands. This is aligned with the combined source behavior, while preserving support for numeric sizes between the legacy UI's even-numbered choices. Regression assertions cover 12, 13, and 14 pt. Tests have not been executed in a live UNO runtime.


### Legacy list paragraph indentation
- Added `legacy_list_first_line_indent_hmm(base_font_size)` with exact conversions of all 15 discrete Word `Lp_Normalize_Styles` tiers (14–42 pt, even increments) into Writer 1/100 mm.
- Added `set_legacy_list_paragraph_indents(doc, base_font_size)`, which targets paragraphs whose `ParaStyleName` is exactly `List Paragraph` and sets `ParaFirstLineIndent`.
- Unsupported sizes are rejected; no interpolation is performed. The adapter checks the property before writing each target.
- Added regression tests for all tier values, unsupported inputs, and filtering to List Paragraph.
- Runtime caveats: no LibreOffice UNO runtime is available here. Property availability, imported DOCX paragraph style behavior, and write/readback semantics remain unverified. The adapter currently does not provide rollback if a later paragraph write fails.

### Legacy character-spacing normalization
- Added `legacy_character_spacing_hmm(base_font_size)` with all 15 exact Word spacing tiers from `Lp_Normalize_Styles`, converted from points to Writer 1/100 mm.
- Added `set_legacy_style_character_spacing(doc, base_font_size)`, applying Writer `CharKerning` to `Default Paragraph Style` (the Writer equivalent of Word Normal) and `List Paragraph` when present.
- Unsupported font sizes are rejected. Tests cover all conversion tiers and a mocked style-family adapter.
- Runtime caveats: Writer `CharKerning` units/property behavior and DOCX-import style mapping have not been verified in a live LibreOffice runtime. This adapter applies to style definitions and does not reproduce Word's `AutomaticallyUpdate` toggle semantics. A failure during the second style write could leave the first style changed.

### Legacy heading style normalization
- Added `legacy_heading_character_spacing_hmm(base_font_size)` for the 15 original heading-spacing tiers.
- Added `set_legacy_heading_styles(doc, base_font_size)` to set Heading 1–5 to base sizes plus the original +10/+8/+6/+4/+2 pt offsets, bold weight, baseline position, and mapped character spacing.
- The adapter preflights required Writer properties for all available target styles before applying changes. Missing heading styles are skipped.
- Tests cover representative spacing conversions and the complete Heading 1 property assignment.
- Runtime caveats: no live UNO validation of `CharWeight`, `CharEscapement`, or `CharKerning` assignments; no rollback if a later style write fails. Imported DOCX style inheritance and direct formatting overrides remain unverified.

### Legacy unified style font sizing
- Added `set_legacy_unified_style_font_sizes(doc, base_font_size)` for the original 32-style unified font-size list: colored text, box, words, paragraph, TOC, print-page-number, Normal, and List Paragraph styles.
- Word's `Normal` maps to Writer's `Default Paragraph Style`; absent optional custom styles are skipped. Available targets are preflighted for `CharHeight` before writes.
- Added tests for Normal mapping, missing optional styles, and size validation.
- This implements the unified base-size assignment only. It does not implement the separately audited box borders, Print Pg Num border geometry, or list paragraph indentation (handled by a separate adapter).
- Runtime caveats: style availability, imported DOCX style mapping, and actual UNO property writes remain unverified. No rollback is provided for a later write failure.

### R-only and row/column table-to-list audit
- The legacy R-only workflow expects a prepared temporary document containing exactly one table. It styles paragraphs around inline images, optionally applies KeepWithNext to non-final-column cells, converts nested tables to text with paragraph separators, inserts a transcriber note, then transfers formatted content back to the original document while deleting the source table.
- The R-only workflow depends on external orchestration state (temporary document identity, original document name, table index, and option flags). It is not safe to port as a direct table mutation until the temporary-document lifecycle, object transfer, and failure recovery are designed for Writer.
- Its image styling helper inserts paragraph boundaries around inline images, applies `List 2` to the paragraph before each image, and `List 4` from the image paragraph onward. A Writer port must account for anchored graphics, multiple images per cell, nested tables, and paragraph enumeration invalidation.
- Its KeepWithNext option applies to all paragraphs in every cell except the final column. A separate option appends one blank paragraph after each final-column group, trims trailing blank/NBSP paragraphs, styles the trailing paragraph Normal, and collapses duplicate paragraph marks.
- The no-row/column-header workflow moves the table to ensure a paragraph before it, applies List style to the table, invokes the image paragraph styling helper, converts to paragraph-separated text, inserts a transcriber note, then replaces the original table via a temporary document.
- The row/column-header workflow requires at least two rows. It prefixes each data cell with its column header, appends a colon to the first-column data value, styles first-column data as List and other data cells as List 2, removes the header row, bolds the first remaining column, applies image/list grouping, converts to text, and adds a transcriber note.
- Added pure `prepare_header_prefixed_table_list(rows, separator=" ")` for the RC workflow's header-prefix text transformation. It validates rectangular input and requires a header plus at least one data row. Tests cover prefixes, empty headers, and invalid shapes. This helper does not preserve formatting or objects.
- The VBA cleanup routine also removes duplicate paragraph marks in cells, replaces tabs with spaces, collapses repeated spaces, replaces manual line breaks with spaces, optionally clears bold/italic/underline from header row and/or first column, and trims trailing paragraph marks before cell markers. No single Writer adapter is claimed equivalent yet.

### Real-column table conversion groundwork
- Added pure `table_cells_to_column_text(values)` and Writer adapter `writer_table_to_column_text(doc, table)`.
- The adapter validates a simple rectangular unmerged table, captures cell text row-major, preserves empty cells as blank paragraphs, then replaces the table range with paragraph text.
- Tests cover ordering, blank-cell preservation, and terminal cell paragraph-break cleanup.
- This is only the table-to-text stage of the legacy real-column macro. It does not insert continuous section breaks or configure Writer page columns. Writer `TextSection`/column APIs and page-style interactions need live UNO validation before implementing that stage. Rich cell formatting and embedded content are not retained.

### Writer pseudo-column table reflow adapter
- Added exported `reflow_writer_table(doc, table, requested_columns)`.
- Validates a nonempty rectangular unmerged source, captures cell text in row-major order, creates and populates a replacement Writer table, and only then disposes the source.
- Destination cleanup is attempted if population fails; if source disposal fails, destination cleanup is attempted and the exception is re-raised.
- Mocked tests cover destination population/order, source disposal after population, and pre-mutation rejection of irregular tables.
- This adapter copies plain cell text only. It does not preserve cell/paragraph formatting, images, nested tables, custom borders, or the legacy option form. It is a structural pseudo-column conversion foundation, not a fidelity-equivalent replacement. UNO insertion and disposal behavior remain unverified in a live LibreOffice runtime.

### Table reflow groundwork
- Added exported pure helper `reflow_table_cells(values, requested_columns, empty_value="")`.
- Preserves row-major cell order and pads the final row to the requested column count, matching the structural calculation in the legacy pseudo-column macro.
- Tests cover row-major ordering, exact division, empty input, and invalid column counts.
- This is conversion-model groundwork only. A Writer adapter still needs to preserve/copy cell contents and formatting, apply padding/borders, and handle transactional rollback. It is not a replacement for the VBA pseudo-column or real-column workflows.

### Legacy paragraph border specifications
- Added pure, exported specifications for the original box-style and Print Pg Num border rules.
- Box styles: single borders on top/bottom/left/right, legacy font-size width tier, and Word distances converted to Writer 1/100 mm (top 2 pt; other sides 4 pt).
- Print Pg Num: top and bottom single borders at the legacy width tier; left and right borders disabled.
- Tests cover side selection, distances, and tier integration.
- These are specifications only, not Writer UNO style mutations. The exact Writer paragraph-style border properties/structs and imported DOCX style behavior remain unverified; no runtime setter was added without an executable UNO environment.

### Style-level border and list-layout audit

A closer comparison of `Lp_Normalize_Styles` confirms additional work outside table borders. The Word routine applies the selected border tier to six named box paragraph styles ("Box Black", "Box Blue", "Box Orange", "Box Red", "Box Violet", and "Box White") when in use, with distinct paragraph-border distances; it also removes left/right borders and applies top/bottom borders to the "Print Pg Num" paragraph style. It separately adjusts the first-line indent of "List Paragraph" across the 14–42 pt base-size choices and applies paragraph space-after at document-story level.

The current Writer helpers do not implement those style-family operations. `set_large_print_styles` updates core text/list styles and heading sizes but does not set box-style borders, Print Pg Num borders, or the legacy list hanging-indent tier. `normalize_paragraph_styles` only reassigns named body-style aliases and sets the default style's font. No new style-border adapter was added in this pass: the exact Writer paragraph-border properties, border distances, line structs, and behavior on imported DOCX styles need UNO fixture verification before a destructive style update is safe. This remains a conversion-layer parity gap, not a UI task.

The table border width helper now includes the legacy 0.5 pt fallback below 14 pt. This is sourced from the broader normalization macro; the table-specific macro itself only enumerates the supported 14–42 pt sizes. No change was made to diagonal borders or shadows because their UNO property mapping has not been verified.

## Developer documentation

A Zensical documentation site is now scaffolded under `docs/`, with API reference pages and a table conversion audit. `zensical.toml` is the primary configuration; `mkdocs.yml` provides a MkDocs-compatible configuration. Both select the Catppuccin Latte scheme through the `catppuccin-zensical` theme extension. GitHub Pages deployment remains pending because the required Actions workflow must live in the repository-root `.github/workflows/` directory, outside the LibreOffice port boundary.
