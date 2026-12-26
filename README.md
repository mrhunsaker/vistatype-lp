# VistaType Large Print for LibreOffice and Apache OpenOffice

VistaType helps prepare documents in large print for readers with low vision. This repository contains the original Microsoft Word implementation and ports for LibreOffice Writer and Apache OpenOffice.

**For most users of this repository, the LibreOffice Writer extension is the primary starting point.** It provides a native toolbar, a one-step large-print conversion workflow, individual cleanup and formatting commands, page-layout presets, and a substantial user and developer documentation set.

- **Documentation site:** https://mrhunsaker.github.io/vistatype-lp-for-libreoffice/
- **LibreOffice user guide:** [HTML/Markdown guide](LibreOffice/docs/user-guide.md) · [ODT guide](LibreOffice/docs/VistaType-Users-Guide.odt)
- **LibreOffice project overview:** [LibreOffice/README.md](LibreOffice/README.md)

## What is included

| Folder | Purpose |
|---|---|
| [`LibreOffice/`](LibreOffice/) | Native LibreOffice Writer extension, Python/UNO conversion code, toolbar and dialogs, tests, templates, build scripts, and user/developer documentation. |
| [`word/`](word/) | Original Microsoft Word/VBA project, including source, forms, ribbon, template, `.dotm`, installer, and build tools. The Word version builds from this folder. |
| [`OpenOffice/`](OpenOffice/) | Experimental Apache OpenOffice build of the shared code. |

The LibreOffice port is based closely on Jerry Whittaker's original VistaType LP implementation for Microsoft Word. The Word routines, page sizes, colors, and formatting rules remain an important behavioral reference. The Word product has been in production use since 2015 ([vistatypelp.org](https://vistatypelp.org/)); the LibreOffice port is newer and should be evaluated against the validation notes below.

## LibreOffice Writer

### Features

The LibreOffice extension is designed to prepare Writer documents for large-print reading. Its main capabilities include:

- **Large-print conversion:** apply a selected size from 14–42 pt, with larger heading sizes and large-print paragraph styles.
- **One-step preparation:** tag likely print-page-number lines, run the conversion and cleanup pipeline, apply table banding, show picture descriptions as captions, repeat table header rows, and refresh contents/fields.
- **Text cleanup:** normalize tabs, spaces, hyphens and dashes; expand compact fractions; remove zero-width spaces; normalize punctuation spacing; handle small caps, italics, ABBYY styles, and other common artifacts.
- **Page layout:** choose Letter paper margins and bound-book layouts, plus portrait and landscape presets for supported iPad/tablet dimensions.
- **Accessible visual styling:** use Atkinson Hyperlegible Next, colored heading and paragraph styles, yellow caption/description backgrounds, and high-contrast table treatments.
- **Tables, graphics, and document structure:** resize oversized graphics, work with table borders and banding, repeat table headers, and provide a growing set of table/list and pagination utilities.
- **Individual commands:** run specific operations from seven toolbar dialogs instead of applying the full conversion.

The extension uses the VistaType color and style system derived from the Word template. Table banding is direct cell formatting; if rows are added after conversion, run the relevant table-formatting command again.

### Quick start: build and install

Requirements: Python 3 and LibreOffice Writer. The extension build itself does not require additional software.

From the repository root:

```bash
cd LibreOffice
python3 extension/build_extension.py
```

This creates `LibreOffice/built-extension/vistatype-lp.oxt`. Close LibreOffice before installing:

```bash
unopkg add --force built-extension/vistatype-lp.oxt
unopkg list org.vistatype.largeprint
```

Use the `unopkg` executable belonging to the LibreOffice installation you intend to use. The extension can also be installed through **Tools → Extensions → Add**. Keep the package filename exactly `vistatype-lp.oxt`; the toolbar's buttons depend on it.

Install the **Atkinson Hyperlegible Next** font from [Google Fonts](https://fonts.google.com/specimen/Atkinson+Hyperlegible+Next) or the Braille Institute, then restart LibreOffice. The extension can still run without the font, but Writer will substitute another font.

### First document workflow

1. Open the document and use **File → Save As** to make a working copy. A full conversion changes styles and Writer discards its undo history; it cannot be reliably reversed with **Edit → Undo**.
2. Open the **VistaType Large Print** toolbar. If it is hidden, enable it under **View → Toolbars → VistaType Large Print**.
3. If needed, choose a page size and margins in **Page and graphics**.
4. Select **Convert → Do everything at** your target size (18–42 pt in 2 pt increments).
5. Review the converted document carefully, especially headings, tables, pictures, page breaks, and detected page-number lines. Save the result.

The one-step preparation command tags lines that contain only a likely page number, applies the conversion and cleanup, shows picture descriptions as captions, repeats table header rows, and updates contents and fields. It does **not** choose or change page geometry. A line containing only a number can be mistaken for a print page number, so review the tags; page numbers inside table cells are not tagged automatically.

### What conversion changes

A full conversion applies Atkinson Hyperlegible Next to paragraph styles and eligible body/table text, sets the selected body size and larger heading sizes, removes many direct-formatting overrides, applies 120% body line spacing, formats tagged `$pg` lines as pink print-page-number bars, applies the VistaType color/style system and yellow/white table bands, and reduces oversized pictures.

If you have not selected a page preset, the conversion uses US Letter with 0.65-inch top/bottom and 0.75-inch side margins. Conversion does not remove headers or footers, turn tables or lists into other forms, or remove links. Some content in frames, headers, footers, and footnotes may retain manually applied font settings. Check the [user guide](LibreOffice/docs/user-guide.md) for the complete behavior and caveats.

### Page layouts, colors, and print page numbers

- Letter presets provide 1-inch, 0.75-inch, and 0.5-inch margins, with bound versions that mirror inside/outside margins and add binding space.
- Tablet presets include portrait and landscape page layouts for several current and older iPad sizes.
- Heading levels 2–5 use the VistaType brown, green, violet, and blue colors. Captions and picture descriptions use black text on yellow; print page-number bars use pink.
- Type a marker such as `$pg 12` where a print page begins, or use the page-number tagging commands. Conversion turns tagged lines into pink bars with searchable page-number text.

Changing page size can refit page-number bars and contents tabs, shrink pictures, and narrow wide tables. Review page breaks and table layouts after changing page dimensions.

## Documentation

The [documentation site](https://mrhunsaker.github.io/vistatype-lp-for-libreoffice/) is the detailed reference for installation, use, development, architecture, and validation.

| Topic | Documentation |
|---|---|
| Start here | [Getting started](LibreOffice/docs/getting-started.md) |
| User workflow and formatting | [User guide](LibreOffice/docs/user-guide.md) |
| Build and install | [Building](LibreOffice/docs/building.md) · [Installing](LibreOffice/docs/installing.md) |
| Toolbar dialogs | [Toolbar reference](LibreOffice/docs/toolbar.md) |
| Macro commands | [Command reference](LibreOffice/docs/macros.md) |
| Development and code layout | [Developer guide](LibreOffice/docs/developer.md) |
| Design and runtime model | [Architecture](LibreOffice/docs/architecture.md) |
| Conversion functions | [Conversion API](LibreOffice/docs/api/conversions.md) |
| Table/list behavior and limitations | [Table conversion audit](LibreOffice/docs/guides/table-conversions.md) |
| Tests and validation | [Testing guide](LibreOffice/docs/testing.md) · [Manual test](LibreOffice/docs/manual-test.md) |
| Port coverage and known issues | [Port status](LibreOffice/docs/port-status.md) · [Parity audit](LibreOffice/docs/parity-audit.md) |
| Release history | [LibreOffice changelog](LibreOffice/CHANGELOG.md) |

### Build and test the LibreOffice extension

Run these commands from `LibreOffice/`:

```bash
python3 extension/build_extension.py
python3 -m unittest discover -s tests -v
```

The first command writes `built-extension/vistatype-lp.oxt`. The unit suite includes mock-based tests and live integration tests. Live tests require a working LibreOffice/UNO runtime and are skipped otherwise; **check the test output and skip count** rather than treating a green unit-test run alone as proof of live Writer compatibility.

Additional developer commands and requirements (including template, icons, documentation, and site builds) are in the [developer guide](LibreOffice/docs/developer.md).

### Validation status and known limitations

The project is actively developed. Source-code presence does not, by itself, mean that a command is production-ready or validated against real Writer documents.

The December 2026 audit and follow-up work report:

- The live audit was run against LibreOffice 24.2.7 on Linux. Following the documented fix and port passes, the live probe reports **29/29 checks passing**.
- The port pass added 51 of 56 previously identified VBA gap routines. Two routines remain unported (`Lp_Format_Exercise_Lv_1_and_Lv_2` and `Lp_Selected_File_CleanUp)); page-number auto-tagging and template attachment are partly ported.
- The CI workflow for the live LibreOffice checks is present under `LibreOffice/ci/`, but still needs to be copied into `.github/workflows/` to run as a repository workflow.
- Windows behavior and broad DOCX/ODT real-world document coverage have not been established by the cited audit. Some table/list conversions intentionally handle only simple text tables and do not preserve every image, embedded object, nested table, or rich formatting feature.

Use the [port status](LibreOffice/docs/port-status.md), [parity audit](LibreOffice/docs/parity-audit.md), [table conversion audit](LibreOffice/docs/guides/table-conversions.md), and [testing guide](LibreOffice/docs/testing.md) for the detailed scope and current validation evidence. The documentation site and changelog are the authoritative places to check as implementation status changes.

## Differences from the Word implementation

The LibreOffice port is not a line-for-line copy of the Word product. Among the documented differences, it does not include the Word braille/Duxbury (DBT) workflows, uses Atkinson Hyperlegible Next, applies yellow caption/description backgrounds and direct cell table banding, includes tablet page presets, and presents commands through seven toolbar dialogs. Some Word workflows remain partial or unported; consult the [parity audit](LibreOffice/docs/parity-audit.md).

## Apache OpenOffice

The `OpenOffice/` folder contains an experimental build of the shared code. Its build translates the sources for the Apache OpenOffice Python 2.7 environment. It is not the primary supported user path; see [LibreOffice developer notes](LibreOffice/docs/developer.md) for compatibility constraints and the OpenOffice folder for its own build and test instructions.

## Microsoft Word: original implementation

The original Microsoft Word project is in [`word/`](word/). It contains the VBA sources, forms, ribbon, template, `.dotm`, installer, and build tools. Build from that folder:

```bash
cd word
make
```

The `.dotm` can only be compiled by Word, so `make build` and `make installer` drive a Windows computer with Word over SSH (copy `build.config.example` to `build.config`). `make ribbon`, `make qat`, and `make read` run on Linux. See [`word/README.md`](word/README.md) and [`word/DEVELOPMENT.md`](word/DEVELOPMENT.md).

## License

### Word VBA scripts and implementation

[GNU General Public License v3.0](LICENSE) · © 2015–2026 Jerry Whittaker.

### LibreOffice and OpenOffice scripts and implementation

[GNU General Public License v3.0](LICENSE) · © 2026 Michael Ryan Hunsaker, M.Ed., Ph.D.
