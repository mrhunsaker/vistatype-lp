# LibreOffice Large-Print Port Status

This inventory tracks functional parity against the Word/VBA large-print macros.
"Implemented" means a Python/UNO function exists; it does not mean live Writer
integration has been verified. No item in this file should be treated as
production-validated until the Windows/Linux test matrix is completed.

## Reference-page tagging (partial)

The port now includes pure helpers to normalize a candidate token, conservatively
recognize common standalone Arabic/alphanumeric/Roman-number shapes, manually
prefix a recognized token with $pg, and count existing tags. Automatic tagging
is deliberately not implemented as a bulk Writer rewrite: the Word macro depends
on Word wildcard matching, temporary paragraph insertion around graphics and
tables, and review of false-positive candidates. The pure detector must be used
as a review aid, not as an authoritative classifier. Writer cursor insertion,
paragraph boundaries, graphics/table adjacency, and the interactive validation
workflow still require design and live UNO verification. A Writer adapter now
applies the `Print Pg Num` paragraph style to nonempty `$pg`-tagged paragraphs
and removes the marker. It does not yet recreate the Word macro's hidden `pn`
marker construction, color/font treatment, tab-stop calculations, or validation
interface; these need dedicated implementation and live UNO tests.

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
| Fill-in content | `insert_fill_in_line`, `insert_fill_in_to_margin`, `insert_counted_fill_in_line` | Initial fixed-width underscore implementation; pagination fidelity pending |
| Headers and footers | `remove_headers_and_footers` | Initial implementation |
| Blank paragraphs | `remove_empty_paragraphs` | Initial implementation |
| Full conversion orchestration | `run_large_print_conversion` | Initial implementation |

## Not yet ported from the Word implementation

The following areas still require dedicated UNO implementations and fixture
documents before the port can claim broad functional parity:

- Template attachment, template detection, and VistaType style-definition
  import/export.
- Reference print-page-number creation, automatic tagging, manual tagging,
  validation, and pagination-aware formatting beyond the initial paragraph marker layout.
- Exact italic-to-dashed-underline behavior and text-color normalization.
- OCR/ABBYY-specific header and paragraph repairs, including nuanced punctuation
  and dash rules beyond the initial general cleanup functions.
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

- No LibreOffice headless or GUI runtime was available in this development
  session, so the Python test suite and UNO calls have not been executed.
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
