# Conversion API

The implementation lives in `python/vistatype_lp/conversions.py`. All functions below are exported from the package unless noted otherwise. UNO-facing operations accept Writer objects; pure helpers accept Python values.

## Text cleanup

| Function | Purpose |
|---|---|
| `cleanup_text_artifacts(doc)` | Run the standard text-artifact cleanup sequence. |
| `remove_multiple_spaces(doc)` | Collapse repeated spaces. |
| `remove_tab_space_combinations(doc)` | Remove adjacent space/tab combinations. |
| `remove_tabs_before_after_paragraph_marks(doc)` | Remove tabs at paragraph boundaries. |
| `replace_tabs_with_single_space(doc)` | Replace tabs with spaces. |
| `replace_manual_line_breaks(doc)` | Normalize manual line breaks. |
| `delete_zero_width_spaces(doc)` | Remove zero-width formatting characters. |
| `replace_nonbreaking_spaces(doc)` | Replace nonbreaking spaces where allowed. |
| `remove_spaces_before_punctuation(doc)` | Remove spaces before configured punctuation. |
| `normalize_hyphen_spacing(doc)` | Normalize hyphen spacing. |
| `normalize_dash_spacing(doc)` | Normalize dash spacing. |
| `normalize_legacy_hyphens(doc)` | Apply legacy hyphen cleanup rules. |
| `normalize_legacy_dashes(doc, dash)` | Apply legacy en/em dash cleanup rules. |
| `collapse_repeated_underscores(doc)` | Collapse repeated underscore runs. |
| `delete_square_bullet_characters(doc)` | Remove legacy square bullet glyphs. |
| `replace_compact_fractions(doc)` | Expand compact Unicode fraction glyphs. |

## Hyperlinks and character formatting

| Function | Purpose |
|---|---|
| `convert_hyperlinks_to_text(doc)` | Retain internal link labels and replace external link labels with their target address. |
| `convert_hyperlinks_to_addresses(doc)` | Replace hyperlink labels with target addresses. |
| `remove_hyperlink_formatting(doc)` | Remove hyperlink visual formatting. |
| `convert_small_caps_to_uppercase(doc)` | Materialize small-caps text as uppercase characters. |
| `convert_superscript_ordinals_to_text(doc)` | Convert superscript ordinal suffixes to ordinary text. |
| `replace_underlined_tabs_with_underscores(doc)` | Replace tabs in underlined text portions with underscores. |

## Paragraphs and pagination

| Function | Purpose |
|---|---|
| `normalize_paragraph_styles(doc)` | Map legacy body styles to the Writer default paragraph style. |
| `remove_empty_paragraphs(doc)` | Delete empty paragraphs. |
| `is_blank_paragraph_mark_text(value)` | Pure test for a blank paragraph mark using legacy whitespace semantics. |
| `collapse_multiple_blank_paragraphs(paragraphs)` | Purely collapse adjacent blank-paragraph runs to one. |
| `set_paragraph_keep_with_next(paragraph, enabled)` | Set Keep With Next on one paragraph. |
| `toggle_paragraph_keep_with_next(paragraph)` | Toggle Keep With Next. |
| `toggle_paragraph_space_after(paragraph, normal_space_after)` | Toggle paragraph-after spacing and Keep With Next. |
| `fix_paragraph_spacing(doc)` | Apply configured paragraph-spacing corrections. |

## Fill-in content

| Function | Purpose |
|---|---|
| `insert_fill_in_line(doc, cursor, character_count=40, line_count=1, separator="\\n")` | Insert fixed-width underscore response lines. |
| `insert_fill_in_to_margin(doc, cursor, ...)` | Insert fill-in content intended to reach the right margin. |
| `insert_counted_fill_in_line(doc, cursor, ...)` | Insert a counted set of fill-in lines. |

## Tables and lists

| Function | Purpose |
|---|---|
| `fill_empty_table_cells(table, replacement="—")` | Writer table empty-cell filling helper using trimmed cell text. |
| `legacy_table_cell_is_empty(value)` | Purely applies the legacy Word raw-cell-length predicate (ordinary-space trim, length below three) to a supplied raw cell-range string, including its markers. |
| `legacy_table_header_cell_is_empty(value)` | Models the legacy first-cell header check by removing Word cell/paragraph markers and NBSPs, then testing remaining text after ordinary-space trim. |
| `fill_empty_cells_in_table(doc, table, replacement="—")` | Fill empty cells in one Writer table. |
| `fill_empty_cells_in_document(doc, replacement="—")` | Apply empty-cell filling to document tables. |
| `set_table_header_row(table, row_index=0, repeat_header=True)` | Mark a table header row for repeating. |
| `set_table_border_weights(doc, base_font_size)` | Set table border weights for the selected large-print size. |
| `transpose_writer_table(doc, table)` | Transpose a rectangular unmerged Writer table; text-only. |
| `transpose_first_table(doc)` | Apply transpose to the first table. |
| `convert_table_to_accessible_list(doc, table, separator=" — ")` | Flatten a simple table into row-oriented paragraphs. |
| `convert_horizontal_lists_to_vertical(doc)` | Convert one-row unmerged tables to vertical text. |
| `reflow_table_cells(values, requested_columns, empty_value="")` | Pure row-major pseudo-column reflow. |
| `reflow_writer_table(doc, table, requested_columns)` | Replace a Writer table with a new text-only reflowed table. |
| `table_cells_to_column_text(values)` | Pure row-major table-cell to paragraph text conversion. |
| `writer_table_to_column_text(doc, table)` | Replace a simple table with paragraph text; does not apply page columns. |
| `prepare_header_prefixed_table_list(rows, separator=" ")` | Pure header-prefix transformation for row/column-header table-to-list conversion. |
| `build_table_transcriber_note(conversion, empty_cell_replacement=None)` | Build the exact legacy note text for list conversion or transposition, optionally disclosing em-dash or `N/A` cell replacement. Does not insert or style a Writer paragraph. |
| `prepare_final_column_group_paragraphs(paragraphs)` | Purely apply the legacy final-column blank-line grouping rule to paragraph strings; does not apply Writer styles or handle cell-end markers. |
| `normalize_legacy_list_item_text(value)` | Normalize materialized legacy list item text. |
| `materialize_list_label(label, item_text, separator=" ")` | Combine a rendered list label with item text. |
| `materialize_list_items(items, separator=" ")` | Purely materialize a sequence of rendered list labels and text. |
| `convert_writer_lists_to_text(doc)` | Materialize Writer automatic list labels as text; experimental. |

## TOC and reference-page helpers

| Function | Purpose |
|---|---|
| `clean_toc_text(doc)` | Normalize TOC markers and spacing. |
| `find_toc_page_number(text)` | Find a trailing TOC page-number token. |
| `format_toc_page_numbers(doc, toc_style="TOC 1")` | Format detected TOC page numbers. |
| `normalize_print_page_number_text(value)` | Pure print-page marker normalization. |
| `format_print_page_number_paragraphs(doc, style_name="Print Pg Num")` | Format matching print-page paragraphs. |
| `normalize_reference_page_candidate(value)` | Normalize a possible reference-page token. |
| `is_reference_page_candidate(value)` | Conservative candidate predicate; not an authoritative classifier. |
| `tag_reference_page_text(value)` | Add a manual `$pg` tag to a recognized candidate. |
| `find_reference_page_candidates(paragraph_texts)` | Return a non-destructive candidate review list. |
| `inspect_reference_page_tags(paragraph_texts)` | Report existing tag placement and empty tags. |
| `remove_empty_reference_page_tags(paragraph_texts)` | Purely remove empty leading tags. |
| `format_tagged_reference_page_text(value)` | Build duplicated print-page marker text. |
| `format_tagged_reference_page_paragraphs(doc, style_name="Print Pg Num")` | Apply the basic Writer print-page paragraph layout. |

## Table text cleanup

| Function | Purpose |
|---|---|
| `clean_table_cell_text(value)` | Purely normalize plain cell text: tabs and manual line feeds become spaces, repeated ordinary spaces collapse, and trailing paragraph terminators are removed. NBSPs are preserved. Formatting and embedded objects are outside its scope. |
| `clean_writer_table_text(table)` | Apply the pure cleanup helper to each cell of a simple rectangular, unmerged Writer table; return the number of changed cells. Shape is validated before writes. This is for plain-text cells only and does not guarantee rollback after a runtime write failure or preserve rich cell content. |


## ABBYY/OCR cleanup and graphics

| Function | Purpose |
|---|---|
| `abbyy_style_replacement(style_name)` | Pure style-name mapping for common ABBYY output. |
| `fix_abbyy_text_and_headers(doc)` | Replace known ABBYY paragraph styles. |
| `resize_images_to_page(doc, ...)` | Resize graphics down to page bounds. |
| `resize_images_to_page_style(doc, ...)` | Resize graphics using page-style dimensions. |
| `set_images_inline(doc)` | Set graphics to inline/as-character anchoring. |

## General conversion orchestration

| Function | Purpose |
|---|---|
| `run_large_print_conversion(doc, ...)` | Apply the non-destructive/default large-print conversion pipeline. |

**Important:** This reference describes the current intended behavior. For implementation caveats and runtime validation status, see [port status](../port-status.md) and [the detailed inventory](https://github.com/mrhunsaker/vistatype-lp-for-libreoffice/blob/main/LibreOffice/PORT_STATUS.md).


## Behavior notes (fix pass 1, 2026-12-22)

- `cleanup_text_artifacts(doc, spaced_dashes=False, replace_tabs=False, convert_links=False)` follows the order of `Lp_Fix_Common_File_Errors`; header/footer removal is not part of it.
- `clean_toc_text(doc, paragraphs=None)` works only on the given TOC paragraphs or the current selection.
- `convert_small_caps_to_uppercase` changes formatting (small caps off, all caps on), not the stored text.
- `convert_hyperlinks_to_text`, `convert_hyperlinks_to_addresses(doc, relink=True)` and `remove_hyperlink_formatting` operate on hyperlink text attributes in every text story.
- `remove_spaces_before_punctuation(doc, include_comma_and_parentheses=False)` implements the Word rule set.
- `remove_unused_custom_styles(doc, keep=None, reassign_used=True)` deletes user-defined styles not on the VistaType keep-list; paragraphs using a deleted style fall back to the default style.
- `remove_headers_and_footers` is destructive: Writer discards header/footer text when it is switched off.
- `remove_empty_paragraphs(doc, preserve_multiple=True)` collapses runs of blank paragraphs to one; new helpers `fix_paragraph_space_errors`, `toggle_space_after_font_size`, `collapse_blank_paragraphs`.
- `insert_fill_in_to_margin(doc, cursor, line_count, character_count, measure=True)` measures the real line; `insert_fill_in_line` types single-underlined underscores after a non-underlined space.
- `format_toc_page_numbers(doc, "TOC 1")` resolves the name to the Writer style and raises `ValueError` when none exists.

## Fonts and direct formatting

| Function | Purpose |
|---|---|
| `apply_large_print_font(doc, font_name=LARGE_PRINT_FONT, reset_direct=True)` | Set the font on all paragraph styles except Preformatted; optionally clear hand-applied fonts, keeping symbol fonts. |
| `reset_direct_font_sizes(text)` | Clear hand-applied sizes in body text and table cells. |
