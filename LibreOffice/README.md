# VistaType Large Print for LibreOffice

This directory contains the first native LibreOffice Writer implementation. The original Microsoft Word/VBA implementation remains unchanged.

## Scope of this increment

- Large-print document defaults (18 pt and 24 pt entry points).
- US Letter, US Legal, and A4 page presets with configurable margins.
- Font and proportional line-spacing configuration through Writer paragraph styles.
- Selection-only font-size operation and a read-only settings inspector.
- Pure-Python helper tests that do not require LibreOffice.

Braille and Duxbury workflows are intentionally out of scope.

## Runtime

Designed for the Python interpreter bundled with a current LibreOffice installation and the in-process UNO scripting model. No third-party Python packages are required. The package directory `python/vistatype_lp` must be made available to LibreOffice's Python macro runtime; extension packaging and registration are subsequent work.

## Development tests

From this directory run:

    PYTHONPATH=python python -m unittest discover -s tests -v

On Windows PowerShell:

    $env:PYTHONPATH = "python"
    python -m unittest discover -s tests -v

These tests validate pure helpers only. Actual Writer behavior must also be tested inside LibreOffice on Windows and Linux.

## Behavior and limitations

- Existing direct character formatting is not forcibly overwritten. Applying large-print defaults updates paragraph styles and page layout; imported documents with extensive direct formatting need a separately designed, explicitly invoked normalization pass.
- Page geometry is applied to the current page style. Multi-section documents and documents with multiple page styles require a later page-style policy.
- This increment does not install menus, toolbars, keyboard shortcuts, or an `.oxt` package yet.
- UNO integration has not yet been validated on Windows/Linux.

See [IMPLEMENTATION_PLAN.md](IMPLEMENTATION_PLAN.md) for the staged plan.
