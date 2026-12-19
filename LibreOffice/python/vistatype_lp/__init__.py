# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""Native LibreOffice Writer large-print tools."""

__version__ = "0.2.0"

from .large_print import apply_large_print, inspect_document, set_selected_text_size
from .conversions import (
    fill_empty_cells_in_document,
    fill_empty_table_cells,
    insert_fill_in_line,
    insert_fill_in_to_margin,
    insert_counted_fill_in_line,
    transpose_first_table,
    transpose_writer_table,
    cleanup_text_artifacts,
    convert_horizontal_lists_to_vertical,
    convert_hyperlinks_to_addresses,
    convert_hyperlinks_to_text,
    convert_small_caps_to_uppercase,
    convert_superscript_ordinals_to_text,
    delete_zero_width_spaces,
    delete_square_bullet_characters,
    fix_paragraph_spacing,
    fill_empty_cells_in_document,
    fill_empty_table_cells,
    normalize_paragraph_styles,
    normalize_dash_spacing,
    normalize_hyphen_spacing,
    remove_empty_paragraphs,
    remove_headers_and_footers,
    remove_hyperlink_formatting,
    remove_multiple_spaces,
    remove_spaces_before_punctuation,
    remove_tab_space_combinations,
    remove_tabs_before_after_paragraph_marks,
    replace_manual_line_breaks,
    replace_nonbreaking_spaces,
    replace_compact_fractions,
    replace_tabs_with_single_space,
    resize_images_to_page,
    run_large_print_conversion,
    set_images_inline,
    set_large_print_styles,
    set_table_border_weights,
    insert_fill_in_line,
    insert_fill_in_to_margin,
    transpose_first_table,
    transpose_writer_table,
)

__all__ = [name for name in globals() if not name.startswith("_")]
