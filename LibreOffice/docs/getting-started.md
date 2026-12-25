# Installation and development

## Runtime

The package targets the Python interpreter bundled with LibreOffice and its UNO bridge. A normal system Python installation may not be able to import `uno`.

The current source package is in `python/vistatype_lp`. The recommended install is the [toolbar extension](toolbar.md). The manual copy below is an alternative; do not use both.

Install the [Atkinson Hyperlegible Next](https://fonts.google.com/specimen/Atkinson+Hyperlegible+Next) font and restart LibreOffice. Conversions apply it, and warn when it is missing.

## Installing the macros (manual)

Copy the whole `vistatype_lp` folder into your user profile's `Scripts/python` directory (Tools > Options > LibreOffice > Paths shows the profile; on Linux `~/.config/libreoffice/4/user/Scripts/python/`). The Python script provider must be installed (`libreoffice-script-provider-python` on Debian/Ubuntu). The macros then appear under Tools > Macros > Run Macro > My Macros > vistatype_lp > macros. This route is tested against LibreOffice's real Python script provider (`tests/test_live_macros.py`). Each macro is one Undo step, but Writer discards its undo history when styles change, so a full conversion cannot be undone: save a copy first.

On Linux, close LibreOffice and run this from the `LibreOffice` directory to install or update:

```bash
dest="$HOME/.config/libreoffice/4/user/Scripts/python"
mkdir -p "$dest"
rm -rf "$dest/vistatype_lp" "$dest/vistatype-lp"
cp -r python/vistatype_lp "$dest/"
```

For a toolbar with dialogs, install the [extension](toolbar.md) instead of copying the folder.

The `ApplyLargePrint` and `RunLargePrintConversion` macros do the same thing. They replace hand-applied
font sizes in body text and tables with the style sizes, and show no message when they finish. Work on a
copy of the document. All menu entries are listed in [macros.md](macros.md).

The folder must be named `vistatype_lp` (underscore). Run macros only from `macros`; the other files are
internal and offer no macros. An error such as "attempted relative import with no known parent package"
means an internal file was run directly: reinstall as above.

## Run unit tests

From the `LibreOffice` directory:

```bash
python3 -m unittest discover -s tests -v
```

On Windows PowerShell:

```powershell
python -m unittest discover -s tests -v
```

The test suite includes pure helper tests and mocked UNO adapter tests. It does not replace integration tests in LibreOffice.

## Build the documentation

Install the documentation dependencies and build from this directory:

```bash
python -m pip install -r requirements-docs.txt
zensical build
```

Preview locally with:

```bash
zensical serve
```

The site is generated in `site/`, which is a build artifact and should not be committed.

## GitHub Pages

The site URL is `https://mrhunsaker.github.io/vistatype-lp-for-libreoffice/`. The repository-root workflow `.github/workflows/docs.yml` builds this documentation with Zensical on every change under `LibreOffice/` and, on `main`, deploys it to GitHub Pages. Pages must be set to **GitHub Actions** as its build and deployment source in the repository settings.
