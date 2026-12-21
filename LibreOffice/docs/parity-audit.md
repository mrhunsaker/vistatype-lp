# Parity audit (2026-12-21)

This page records the first audit that ran the port against a **real LibreOffice Writer** instead of mocks, and compared every Word/VBA routine with its Python counterpart. The machine-readable version, written as a prompt for the bug-fixing work, is [`bug_remediation.json`](https://github.com/mrhunsaker/vistatype-lp-for-libreoffice/blob/main/LibreOffice/bug_remediation.json).

!!! warning "Headline"
    The unit tests (104) all pass, but they use fake documents. Against LibreOffice 24.2 the live checks in `audit/live_probe.py` pass **0 of 28** at audit time. The default conversion pipeline (`run_large_print_conversion`) cannot run at all, and several operations silently do nothing or remove content. Treat every row marked "Initial implementation" in the status documents as **unverified until its issue below is closed**.

## How the audit was done

- Static read of `python/vistatype_lp` and the tests; comparison with the VBA routines in `src/vba/LPandBrlMacros.bas` (135 `Lp_` and `Sh_` routines classified).
- Live execution of each function against hidden Writer documents through UNO (LibreOffice 24.2.7, Python 3.12, headless).
- `ruff`/`pyflakes` and a `zensical build` of this site.

## Results

Bugs by severity: critical 3, high 14, medium 10, low 3.

VBA coverage: 52 not-ported, 24 out-of-scope, 22 partial, 17 ported-broken, 4 ported-unverified-live, 10 ported-working, 6 pure-only.

### Bugs

| Id | Severity | Problem | Status |
|---|---|---|---|
| BUG-001 | critical | apply_large_print and run_large_print_conversion always raise in a live LibreOffice | open |
| BUG-002 | critical | set_table_border_weights removes table borders instead of thickening them | open |
| BUG-003 | critical | Every table-replacement function fails live because table.getAnchor() is unusable | open |
| BUG-004 | high | reflow_writer_table passes rows and columns to TextTable.initialize in the wrong order | open |
| BUG-005 | high | '\n' inserted through insertString/setString is a soft line break, not a paragraph break; '\u000b' inserts nothing | open |
| BUG-006 | high | resize_images_to_page, resize_images_to_page_style and set_images_inline never find a graphic | open |
| BUG-007 | high | ParaKeepWithNext is not a Writer property; keep-with-next helpers raise and leave partial changes | open |
| BUG-008 | high | convert_small_caps_to_uppercase never converts anything (CaseMap is a constants group) | open |
| BUG-009 | high | Hyperlink conversion only handles TextField.URL fields, which Writer does not use for hyperlinks | open |
| BUG-010 | high | Word style names used as Writer style names: 'Normal', 'TOC 1..5', 'Text Body' do not exist | open |
| BUG-011 | high | normalize_paragraph_styles reassigns nothing | open |
| BUG-012 | high | Points converted to 1/100 mm with a factor of 100 (should be ~35.28) | open |
| BUG-013 | high | remove_unused_custom_styles deletes nothing; its latent logic is also unsafe | open |
| BUG-014 | high | Body-only enumeration misses tables, headers/footers, frames and footnotes; some functions crash when a table is present | open |
| BUG-018 | high | clean_toc_text rewrites the entire document, not a selected TOC | open |
| BUG-022 | high | macros.py cannot be loaded as a LibreOffice Python script | open |
| BUG-028 | high | Unit tests and CI exercise only fakes, which hide the live failures above | open |
| BUG-015 | medium | format_print_page_number_paragraphs is not idempotent | open |
| BUG-016 | medium | cleanup_text_artifacts does not reproduce Lp_Fix_Common_File_Errors | open |
| BUG-017 | medium | remove_spaces_before_punctuation uses a different character set than Sh_Remove_Spaces_Before_Punctuation | open |
| BUG-019 | medium | find_toc_page_number treats ordinary words as Roman-numeral page numbers | open |
| BUG-020 | medium | convert_writer_lists_to_text drops character formatting | open |
| BUG-021 | medium | Fill-in functions do not match Lp_Type_Counted_Fill_In_Lines / Lp_Type_Fill_In_Line_To_Margin | open |
| BUG-024 | medium | remove_headers_and_footers is documented as reversible visibility suppression, but disabling discards the content | open |
| BUG-025 | medium | remove_empty_paragraphs(preserve_multiple=True) is a silent no-op and the default removes every empty paragraph | open |
| BUG-029 | medium | run_large_print_conversion does not call the legacy normalizers and uses a different heading scheme | open |
| BUG-030 | medium | remove_hyperlink_formatting only edits two character styles and leaves the hyperlinks | open |
| BUG-023 | low | set_selected_text_size's empty-selection guard never triggers | open |
| BUG-026 | low | Result counts report matches, not changes | open |
| BUG-027 | low | 'Sequence' is used in annotations but never imported; unused imports | open |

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
