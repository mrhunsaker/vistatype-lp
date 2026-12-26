# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""One-step preparation: everything except choosing the page size."""
from typing import Any

from .conversions import resize_images_to_page, run_large_print_conversion, set_table_header_row
from .legacy_ports import autotag_page_numbers, refresh_document
from .writer_util import has_property
from .page_layout import set_tab_stops, text_width_hmm
from .palette import show_image_descriptions

# Not a macro file: an empty tuple keeps these functions out of Tools > Macros. Run macros.py.
g_exportedScripts = ()

_PAGE_PROPERTIES = ("IsLandscape", "Width", "Height", "LeftMargin", "RightMargin", "TopMargin",
                    "BottomMargin", "PageStyleLayout", "GutterMargin")


def _page_geometry(doc: Any) -> list:
    pages = doc.getStyleFamilies().getByName("PageStyles")
    saved = []
    for name in pages.getElementNames():
        page = pages.getByName(name)
        saved.append((page, [(key, page.getPropertyValue(key)) for key in _PAGE_PROPERTIES
                             if has_property(page, key)]))
    return saved


def prepare_document(doc: Any, size: float) -> dict[str, Any]:
    """Tag page numbers, convert, show picture descriptions and repeat table headers.

    Page size, margins and binding stay exactly as they were.
    """
    pages = _page_geometry(doc)
    result: dict[str, Any] = {"page_numbers_tagged": autotag_page_numbers(doc)["tagged"]}
    converted = run_large_print_conversion(doc, base_font_size=size)
    result["page_number_bars"] = converted.get("page_number_bars", 0)
    result["picture_descriptions_added"] = show_image_descriptions(doc)
    tables = doc.getTextTables()
    for name in tables.getElementNames():
        set_table_header_row(tables.getByName(name))
    result["tables"] = len(tables.getElementNames())

    for page, values in pages:
        for key, value in values:
            page.setPropertyValue(key, value)
    standard = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
    width = text_width_hmm(standard)
    set_tab_stops(doc, width)
    height = standard.Height - standard.TopMargin - standard.BottomMargin
    resize_images_to_page(doc, width / 2540 - 0.05, height / 2540 - 0.25)
    for name in tables.getElementNames():
        if tables.getByName(name).Width > width:
            tables.getByName(name).HoriOrient = 6  # fill the space between the margins
    refresh_document(doc)
    return result
