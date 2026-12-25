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

## Build and install

From the `LibreOffice` directory, with LibreOffice closed:

```bash
python3 extension/build_extension.py
rm -rf ~/.config/libreoffice/4/user/Scripts/python/vistatype_lp
unopkg add --force dist/vistatype-lp.oxt
```

Use the `unopkg` of the LibreOffice you run, for example `/opt/libreoffice26.8/program/unopkg`. Removing the
hand-copied folder avoids running two different versions. The extension does not list its macros under
My Macros. To uninstall: `unopkg remove org.vistatype.largeprint`.

If the toolbar is hidden, turn it on under View > Toolbars > VistaType Large Print.

## Icons

`python3 extension/make_icons.py` (needs Pillow) redraws the PNG files in `extension/icons/`.
