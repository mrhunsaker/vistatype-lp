# Installation and development

## Runtime

The package targets the Python interpreter bundled with LibreOffice and its UNO bridge. A normal system Python installation may not be able to import `uno`.

The current source package is in `python/vistatype_lp`. Extension packaging is not yet implemented.

## Installing the macros (manual)

Copy the whole `vistatype_lp` folder into your user profile's `Scripts/python` directory (Tools > Options > LibreOffice > Paths shows the profile; on Linux `~/.config/libreoffice/4/user/Scripts/python/`). The Python script provider must be installed (`libreoffice-script-provider-python` on Debian/Ubuntu). The macros then appear under Tools > Macros > Run Macro > My Macros > vistatype_lp > macros. This route is tested against LibreOffice's real Python script provider (`tests/test_live_macros.py`). Each macro is one Undo step, but Writer discards its undo history when styles change, so a full conversion cannot be undone: save a copy first.

## Run unit tests

From the `LibreOffice` directory:

```bash
PYTHONPATH=python python -m unittest discover -s tests -v
```

On Windows PowerShell:

```powershell
$env:PYTHONPATH = "python"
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
