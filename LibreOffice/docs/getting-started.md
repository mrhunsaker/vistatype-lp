# Installation and development

## Runtime

The package targets the Python interpreter bundled with LibreOffice and its UNO bridge. A normal system Python installation may not be able to import `uno`.

The current source package is in `python/vistatype_lp`. Extension packaging and macro registration are not yet implemented.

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
