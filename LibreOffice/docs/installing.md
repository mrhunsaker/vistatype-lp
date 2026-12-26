# Installing

## 1. Font

Install [Atkinson Hyperlegible Next](https://fonts.google.com/specimen/Atkinson+Hyperlegible+Next) (the files in
the download's `static` folder), then restart LibreOffice. Linux: copy them to `~/.local/share/fonts` and run
`fc-cache -f`. Windows: select them, right-click, Install.

## 2. Extension

Close every LibreOffice window, including the Start Center. From `LibreOffice/`:

```bash
unopkg add --force built-extension/vistatype-lp.oxt
unopkg list org.vistatype.largeprint
```

Use the `unopkg` of the LibreOffice you run (for example `/opt/libreoffice26.8/program/unopkg`; on Windows
`"C:\Program Files\LibreOffice\program\unopkg.com"`). Or use Tools > Extensions > Add in Writer.

If you earlier copied `vistatype_lp` into the profile's `Scripts/python` folder, delete that copy.

## Update and remove

`add --force` replaces the installed version. To remove: `unopkg remove org.vistatype.largeprint`.

## Problems

| Symptom | Cause and fix |
|---|---|
| Java "restricted method" warnings | Harmless; from LibreOffice itself. |
| `KeyError: 'vistatype-lp.oxt'` | Installed from a renamed file. Remove, restore the name, add again. |
| Old version still listed | An older download was installed, or LibreOffice was still open. |
| No toolbar | View > Toolbars > VistaType Large Print. |
