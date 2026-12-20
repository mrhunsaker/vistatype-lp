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

The intended site URL is `https://mrhunsaker.github.io/vistatype-lp/`. GitHub Pages deployment requires a repository-root GitHub Actions workflow or an equivalent Pages build configuration. The LibreOffice port keeps its files under `LibreOffice/`; therefore the deployment workflow must be added at repository root as repository-level infrastructure before publishing. Configure Pages to use GitHub Actions after that workflow is present.
