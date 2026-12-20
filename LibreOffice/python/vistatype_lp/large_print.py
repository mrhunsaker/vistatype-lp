# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later

"""Large-print document operations using LibreOffice's in-process UNO runtime."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

@dataclass(frozen=True)
class PagePreset:
    name: str
    width_in: float
    height_in: float
    top_in: float = 0.65
    bottom_in: float = 0.65
    left_in: float = 0.75
    right_in: float = 0.75

PAGE_PRESETS = {
    "letter": PagePreset("US Letter", 8.5, 11.0),
    "legal": PagePreset("US Legal", 8.5, 14.0),
    "a4": PagePreset("A4", 8.2677, 11.6929),
}

def inches_to_hundredth_mm(value: float) -> int:
    return round(value * 2540)

def validate_font_size(points: float) -> float:
    value = float(points)
    if not 12 <= value <= 72:
        raise ValueError("Base font size must be between 12 and 72 points.")
    return value

def _property_names(obj: Any) -> set[str]:
    try:
        return {p.Name for p in obj.getPropertySetInfo().getProperties()}
    except Exception:
        return set()

def _set_if_supported(obj: Any, name: str, value: Any) -> bool:
    if name not in _property_names(obj):
        return False
    obj.setPropertyValue(name, value)
    return True

def _get_or_create_paragraph_style(styles: Any, name: str, parent: str = "Default Paragraph Style") -> Any:
    if styles.hasByName(name):
        return styles.getByName(name)
    style = styles.createInstance()
    styles.insertByName(name, style)
    if parent and styles.hasByName(parent):
        _set_if_supported(style, "ParentStyle", parent)
    return style

def _line_spacing(percent: int) -> Any:
    try:
        import uno
        spacing = uno.createUnoStruct("com.sun.star.style.LineSpacing")
        spacing.Mode = uno.Enum("com.sun.star.style.LineSpacingMode", "PROP")
        spacing.Height = percent
        return spacing
    except Exception as exc:
        raise RuntimeError("UNO runtime is required to apply line spacing.") from exc

def apply_large_print(doc: Any, font_size: float = 18, page_preset: str = "letter", font_name: str = "Liberation Sans", line_spacing_percent: int = 120, paragraph_spacing_pt: float | None = None) -> dict[str, Any]:
    """Apply large-print defaults to Writer paragraph styles and current page style."""
    size = validate_font_size(font_size)
    if page_preset not in PAGE_PRESETS:
        raise ValueError("Unknown page preset: " + str(page_preset))
    if not 100 <= int(line_spacing_percent) <= 200:
        raise ValueError("Line spacing must be between 100 and 200 percent.")
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    for style_name in ("Default Paragraph Style", "Text Body"):
        if styles.hasByName(style_name):
            style = styles.getByName(style_name)
            _set_if_supported(style, "CharFontName", font_name)
            _set_if_supported(style, "CharHeight", size)
            _set_if_supported(style, "ParaLineSpacing", _line_spacing(int(line_spacing_percent)))
            if paragraph_spacing_pt is not None:
                _set_if_supported(style, "ParaBottomMargin", round(float(paragraph_spacing_pt) * 35.2777778))
    for style_name, multiplier in (("Heading 1", 1.45), ("Heading 2", 1.25), ("Heading 3", 1.12)):
        if styles.hasByName(style_name):
            style = styles.getByName(style_name)
            _set_if_supported(style, "CharFontName", font_name)
            _set_if_supported(style, "CharHeight", min(72, round(size * multiplier, 1)))
    page_name = doc.getCurrentController().getViewCursor().getPropertyValue("PageStyleName")
    page_style = doc.getStyleFamilies().getByName("PageStyles").getByName(page_name)
    preset = PAGE_PRESETS[page_preset]
    for prop, inches in (("Width", preset.width_in), ("Height", preset.height_in), ("TopMargin", preset.top_in), ("BottomMargin", preset.bottom_in), ("LeftMargin", preset.left_in), ("RightMargin", preset.right_in)):
        _set_if_supported(page_style, prop, inches_to_hundredth_mm(inches))
    return {"font_size": size, "font_name": font_name, "page_preset": preset.name, "line_spacing_percent": int(line_spacing_percent)}

def inspect_document(doc: Any) -> dict[str, Any]:
    styles = doc.getStyleFamilies().getByName("ParagraphStyles")
    normal = styles.getByName("Default Paragraph Style")
    page_name = doc.getCurrentController().getViewCursor().getPropertyValue("PageStyleName")
    page = doc.getStyleFamilies().getByName("PageStyles").getByName(page_name)
    return {"default_font": normal.getPropertyValue("CharFontName"), "default_font_size": normal.getPropertyValue("CharHeight"), "page_style": page_name, "page_width_in": page.getPropertyValue("Width") / 2540, "page_height_in": page.getPropertyValue("Height") / 2540}

def set_selected_text_size(doc: Any, font_size: float) -> int:
    size = validate_font_size(font_size)
    selection = doc.getCurrentController().getSelection()
    if selection.getCount() == 0:
        raise ValueError("Select text before applying a selection-only size change.")
    changed = 0
    for index in range(selection.getCount()):
        item = selection.getByIndex(index)
        item.setPropertyValue("CharHeight", size)
        changed += len(item.getString())
    return changed
