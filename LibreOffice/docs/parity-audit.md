# Parity audit (2026-12-21)

This page records the first audit that ran the port against a **real LibreOffice Writer** instead of mocks, and compared every Word/VBA routine with its Python counterpart. The machine-readable version, written as a prompt for the bug-fixing work, is [`bug_remediation.json`](https://github.com/mrhunsaker/vistatype-lp-for-libreoffice/blob/main/LibreOffice/bug_remediation.json).

!!! success "Status after fix pass 1 (2026-12-22)"
    The audit found 32 bugs. All but one are fixed and verified against LibreOffice 24.2.7: `audit/live_probe.py` now passes 29 of 29 checks (it was 0 of 28) and `tests/test_live.py` adds 23 live tests. Finish pass: BUG-022 (macro loading, now verified with the real script provider) and BUG-029 (box and page-number borders) are fixed. Only BUG-028 remains: the CI job is written (`LibreOffice/ci/`) but must be copied to `.github/workflows/` by the repository owner. The sections below describe the original findings; the Status column shows the current state.

## How the audit was done

- Static read of `python/vistatype_lp` and the tests; comparison with the VBA routines in `word/src/vba/LPandBrlMacros.bas` (135 `Lp_` and `Sh_` routines classified).
- Live execution of each function against hidden Writer documents through UNO (LibreOffice 24.2.7, Python 3.12, headless).
- `ruff`/`pyflakes` and a `zensical build` of this site.

## Results

Bugs by severity: critical 3, high 14, medium 10, low 3.

VBA coverage: 52 not-ported, 24 out-of-scope, 22 partial, 17 ported-broken, 4 ported-unverified-live, 10 ported-working, 6 pure-only.

### Bugs

| Id | Severity | Problem | Status |
|---|---|---|---|
| BUG-001 | critical | apply_large_print and run_large_print_conversion always raise in a live LibreOffice | complete |
| BUG-002 | critical | set_table_border_weights removes table borders instead of thickening them | complete |
| BUG-003 | critical | Every table-replacement function fails live because table.getAnchor() is unusable | complete |
| BUG-004 | high | reflow_writer_table passes rows and columns to TextTable.initialize in the wrong order | complete |
| BUG-005 | high | '\n' inserted through insertString/setString is a soft line break, not a paragraph break; '\u000b' inserts nothing | complete |
| BUG-006 | high | resize_images_to_page, resize_images_to_page_style and set_images_inline never find a graphic | complete |
| BUG-007 | high | ParaKeepWithNext is not a Writer property; keep-with-next helpers raise and leave partial changes | complete |
| BUG-008 | high | convert_small_caps_to_uppercase never converts anything (CaseMap is a constants group) | complete |
| BUG-009 | high | Hyperlink conversion only handles TextField.URL fields, which Writer does not use for hyperlinks | complete |
| BUG-010 | high | Word style names used as Writer style names: 'Normal', 'TOC 1..5', 'Text Body' do not exist | complete |
| BUG-011 | high | normalize_paragraph_styles reassigns nothing | complete |
| BUG-012 | high | Points converted to 1/100 mm with a factor of 100 (should be ~35.28) | complete |
| BUG-013 | high | remove_unused_custom_styles deletes nothing; its latent logic is also unsafe | complete |
| BUG-014 | high | Body-only enumeration misses tables, headers/footers, frames and footnotes; some functions crash when a table is present | complete |
| BUG-018 | high | clean_toc_text rewrites the entire document, not a selected TOC | complete |
| BUG-022 | high | macros.py cannot be loaded as a LibreOffice Python script | complete |
| BUG-028 | high | Unit tests and CI exercise only fakes, which hide the live failures above | blocked |
| BUG-015 | medium | format_print_page_number_paragraphs is not idempotent | complete |
| BUG-016 | medium | cleanup_text_artifacts does not reproduce Lp_Fix_Common_File_Errors | complete |
| BUG-017 | medium | remove_spaces_before_punctuation uses a different character set than Sh_Remove_Spaces_Before_Punctuation | complete |
| BUG-019 | medium | find_toc_page_number treats ordinary words as Roman-numeral page numbers | complete |
| BUG-020 | medium | convert_writer_lists_to_text drops character formatting | complete |
| BUG-021 | medium | Fill-in functions do not match Lp_Type_Counted_Fill_In_Lines / Lp_Type_Fill_In_Line_To_Margin | complete |
| BUG-024 | medium | remove_headers_and_footers is documented as reversible visibility suppression, but disabling discards the content | complete |
| BUG-025 | medium | remove_empty_paragraphs(preserve_multiple=True) is a silent no-op and the default removes every empty paragraph | complete |
| BUG-029 | medium | run_large_print_conversion does not call the legacy normalizers and uses a different heading scheme | complete |
| BUG-032 | low | Two definitions of _border_line; the later one overrode the correct one | complete |
| BUG-031 | high | format_tagged_reference_page_paragraphs deletes all text after each $pg paragraph | complete |
| BUG-030 | medium | remove_hyperlink_formatting only edits two character styles and leaves the hyperlinks | complete |
| BUG-023 | low | set_selected_text_size's empty-selection guard never triggers | complete |
| BUG-026 | low | Result counts report matches, not changes | complete |
| BUG-027 | low | 'Sequence' is used in annotations but never imported; unused imports | complete |

### Common root causes

- **Constants groups used as enums** (`LineSpacingMode`, `CaseMap`): `uno.Enum` raises; use `uno.getConstantByName`.
- **Wrong or Word-only names**: `ParaKeepWithNext`, `IsUserDefined`, styles `Normal`, `TOC 1`, `Text Body`, `TextField.URL`.
- **Assumptions about the object model**: tables have no usable anchor, graphics are not in the body enumeration, `\n` is a soft line break, hyperlinks are character attributes.
- **Body-only traversal**: text in table cells, headers, frames and footnotes is never visited, and some functions crash when a table is present.
- **Mocks that agree with the bug**: the fakes accept the wrong property names, argument order and style names.

## What works live

| Function | Live result |
|---|---|
| `normalize_legacy_hyphens`, `normalize_legacy_dashes` | Match the VBA rules (`a — b` becomes `a—b`) |
| `remove_tabs_before_after_paragraph_marks`, `replace_manual_line_breaks`, `replace_underlined_tabs_with_underscores` | Work on body paragraphs |
| `fill_empty_table_cells`, `fill_empty_cells_in_document` | Fill empty cells correctly |
| `set_table_header_row` | Sets `RepeatHeadline` and `HeaderRowCount` |
| `convert_superscript_ordinals_to_text` | Works in body paragraphs (not in table cells) |
| `convert_writer_lists_to_text` | Converts simple numbered lists (loses character formatting) |
| `set_legacy_heading_styles`, `set_legacy_style_character_spacing`, `set_legacy_unified_style_font_sizes`, `set_legacy_list_paragraph_indents` | Apply the legacy values to the styles that exist |
| `page_style_content_area_hmm`, `remove_hyperlink_formatting` (character styles only) | Work as described |
| `format_toc_page_numbers` with a real style name (`Contents 1`) and no tables | Works |

## Gaps against the VBA

!!! success "Port pass 1 (2026-12-22)"
    51 of the 56 gap routines are now ported (see [ported legacy routines](api/legacy-ports.md)) and live-tested. Still open: `Lp_Format_Exercise_Lv_1_and_Lv_2` and `Lp_Selected_File_CleanUp`; partly ported: `Lp_AutoTag_Page_Numbers`, `Lp_Attach_The_Template`. The counts below describe the original audit.

52 VBA routines have no Python counterpart and 6 exist only as pure text helpers. The prioritised list, including the large-print cleanup steps the Word pipeline runs but the port omits (italics to dashed underline, text boxes and frames, white text, strong to bold, paragraph space errors, template attachment), is in the `gaps` and `vba_coverage` sections of the JSON file.

## Re-running the audit

```bash
sudo apt install libreoffice-writer python3-uno
cd LibreOffice
python audit/live_probe.py          # starts its own headless soffice
python audit/summarize_remediation.py   # validates bug_remediation.json
```

A passing line means the behavior is correct. When a bug is fixed its check must flip to PASS before the item is marked complete in `bug_remediation.json` and recorded in the [changelog](https://github.com/mrhunsaker/vistatype-lp-for-libreoffice/blob/main/LibreOffice/CHANGELOG.md).

## Limits of this audit

- Only LibreOffice 24.2.7 on Linux was available. The plan's 26.8.x baseline and Windows were not tested.
- The Python script provider was not installed, so the macro-loading failure (BUG-022) was confirmed by emulating the loader and must be re-verified end to end.
- Fixtures were small synthetic documents; DOCX-imported documents were checked only for hyperlinks.
