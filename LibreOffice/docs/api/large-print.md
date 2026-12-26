# Large-print layout API

The implementation lives in `python/vistatype_lp/large_print.py`.

| Function | Purpose |
|---|---|
| `apply_large_print(doc, ...)` | Apply large-print page/layout settings. Default font: Atkinson Hyperlegible Next. |
| `set_large_print_styles(doc, ...)` | Create or update the large-print paragraph and character styles. |
| `set_selected_text_size(selection, size)` | Set the selected text size. |
| `inspect_document(doc)` | Return a document inspection summary. |

Related layout specifications exported from `conversions.py`:

| Function | Purpose |
|---|---|
| `legacy_list_first_line_indent_hmm(base_font_size)` | Convert the supported legacy list indentation tier to Writer hundredths of a millimeter. |
| `set_legacy_list_paragraph_indents(doc, base_font_size)` | Apply the legacy first-line indent to List Paragraph style. |
| `legacy_character_spacing_hmm(base_font_size)` | Convert legacy body/list character spacing to Writer units. |
| `set_legacy_style_character_spacing(doc, base_font_size)` | Apply legacy character spacing to Normal and List Paragraph. |
| `legacy_heading_character_spacing_hmm(base_font_size)` | Convert heading character-spacing tiers. |
| `set_legacy_heading_styles(doc, base_font_size)` | Apply heading size, weight, baseline, and spacing properties. |
| `set_legacy_unified_style_font_sizes(doc, base_font_size)` | Apply the legacy unified style font-size table. |
| `legacy_box_paragraph_border_spec(base_font_size)` | Return pure border geometry for legacy box paragraph styles. |
| `legacy_print_page_border_spec(base_font_size)` | Return pure border geometry for Print Pg Num. |

UNO style-property behavior and imported DOCX style mapping require live Writer validation.
