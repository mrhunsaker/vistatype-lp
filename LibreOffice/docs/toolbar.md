# Toolbar extension

The extension adds a **VistaType Large Print** toolbar to Writer with seven bright pink buttons. Each opens a
dialog of related macros: pick one and press **Run**.

| Button icon | Dialog |
|---|---|
| Large A with an arrow | Convert |
| Broom | Text cleanup |
| Paragraph mark | Paragraph and styles |
| Page with a picture | Page and graphics |
| Lines with page numbers | Contents and page numbers |
| Grid | Tables and lists |
| Wrench | Tools: fill-in lines, links, template, reports |

For table entries, click inside the table before pressing the button.

## Behavior

A command that finishes shows "Done."; report commands show their findings. Problems such as "Click inside a table first." appear in a message box. The dialogs are modal.

## Using it

1. Work on a copy of the document.
2. If you want a different page size, open **Page and graphics** and run a **Page size** command.
3. Open **Convert** and run **Do everything at** your size.
4. Check the reported page numbers, tables, pictures and page breaks.

Every command is described in the [command reference](macros.md). See [building](building.md) and
[installing](installing.md).

## Icons

`python3 extension/make_icons.py` (needs Pillow) redraws the PNG files in `extension/icons/`.
