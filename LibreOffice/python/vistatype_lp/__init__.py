# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""Native LibreOffice Writer large-print tools."""

__version__ = "0.3.0"

from .large_print import apply_large_print, inspect_document, set_selected_text_size
from .conversions import (
    cleanup_text_artifacts,
    abbyy_style_replacement,
    fix_abbyy_text_and_headers,
    convert_horizontal_lists_to_vertical,
    convert_hyperlinks_to_addresses,
    convert_hyperlinks_to_text,
    convert_small_caps_to_uppercase,
    convert_superscript_ordinals_to_text,
    delete_square_bullet_characters,
    delete_zero_width_spaces,
    fill_empty_cells_in_document,
    fill_empty_cells_in_table,
    convert_table_to_accessible_list,
    set_table_header_row,
    fill_empty_table_cells,
    fix_paragraph_spacing,
    insert_counted_fill_in_line,
    insert_fill_in_line,
    insert_fill_in_to_margin,
    normalize_dash_spacing,
    normalize_hyphen_spacing,
    normalize_paragraph_styles,
    remove_empty_paragraphs,
    remove_headers_and_footers,
    remove_hyperlink_formatting,
    clean_toc_text,
    format_toc_page_numbers,
    format_print_page_number_paragraphs,
    normalize_print_page_number_text,
    normalize_reference_page_candidate,
    is_reference_page_candidate,
    tag_reference_page_text,
    count_reference_page_tags,
    format_tagged_reference_page_paragraphs,
    format_tagged_reference_page_text,
    find_reference_page_candidates,
    normalize_publisher_page_markers,
    inspect_reference_page_tags,
    remove_empty_reference_page_tags,
    remove_multiple_spaces,
    remove_spaces_before_punctuation,
    remove_tab_space_combinations,
    remove_tabs_before_after_paragraph_marks,
    replace_compact_fractions,
    replace_manual_line_breaks,
    replace_nonbreaking_spaces,
    replace_tabs_with_single_space,
    replace_underlined_tabs_with_underscores,
    resize_images_to_page,
    run_large_print_conversion,
    set_images_inline,
    set_large_print_styles,
    set_table_border_weights,
    transpose_first_table,
    transpose_writer_table,
)

__all__ = [name for name in globals() if not name.startswith("_")]
