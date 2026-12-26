# VistaType Large Print: LibreOffice and Apache OpenOffice

Tools for producing large-print books for readers with low vision, for Writer.

**The LibreOffice version is based closely on Jerry Whittaker’s original VistaType LP, written in VBA for
Microsoft Word.** Its routines, page sizes, colors and rules are ported from that code, which remains here in
full and is the reference for how things should behave. VistaType LP has been in production use since 2015
([vistatypelp.org](https://vistatypelp.org/)). The port is newer and has not had that production use.

| Folder | What it is |
|---|---|
| [`word/`](word/) | The original Microsoft Word project: VBA sources, forms, ribbon, template, `.dotm`, installer and build tools. **Everything for the Word version builds from this folder.** |
| [`LibreOffice/`](LibreOffice/) | The LibreOffice Writer extension, tests and documentation. |
| [`OpenOffice/`](OpenOffice/) | The Apache OpenOffice build of the same code. Experimental. |

## LibreOffice: build and install

```bash
cd LibreOffice
python3 extension/build_extension.py                  # writes built-extension/vistatype-lp.oxt
unopkg add --force built-extension/vistatype-lp.oxt   # with LibreOffice closed
```

Install the [Atkinson Hyperlegible Next](https://fonts.google.com/specimen/Atkinson+Hyperlegible+Next) font
too. See the [user guide](LibreOffice/docs/user-guide.md) ([ODT](LibreOffice/docs/VistaType-Users-Guide.odt)),
[installing](LibreOffice/docs/installing.md) and the [command reference](LibreOffice/docs/macros.md).

## Where the port differs from the Word version

It is not a line-for-line copy. It has no braille (DBT) tools, uses Atkinson Hyperlegible Next, puts captions
and descriptions on yellow, applies table banding to cells, offers current iPad page sizes, and groups commands
into seven toolbar dialogs. Not every Word feature has been ported; see
[the parity audit](LibreOffice/docs/parity-audit.md).

## Word: build

Run `make` inside `word/`. The `.dotm` can only be compiled by Word, so `make build` and `make installer` drive
a Windows computer with Word over SSH (copy `build.config.example` to `build.config`). `make ribbon`,
`make qat` and `make read` run on Linux. See [`word/README.md`](word/README.md) and
[`word/DEVELOPMENT.md`](word/DEVELOPMENT.md).

## License

### Word VBA scripts and implementation

[GNU General Public License v3.0](LICENSE) · © 2015–2026 Jerry Whittaker.

### LibreOffice and OpenOffice scripts and implementation
[GNU General Public License v3.0](LICENSE) · © 2026- Michael Ryan Hunsaker, M.Ed., Ph.D.
