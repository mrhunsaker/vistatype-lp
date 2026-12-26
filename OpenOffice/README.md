# VistaType Large Print for Apache OpenOffice

**Experimental. It has not been run inside Apache OpenOffice.**

The same commands, toolbar and dialogs as the [LibreOffice version](../LibreOffice/), which is based closely on
the original Word/VBA [VistaType LP](../word/).

Apache OpenOffice 4.1 runs Python 2.7, while the sources are Python 3. So this folder does not hold a second
copy of the code: `build_extension.py` translates the LibreOffice sources while building.

## Build

With Python 3.9 or later, from the repository root:

```bash
python3 OpenOffice/build_extension.py      # writes OpenOffice/built-extension/vistatype-lp.oxt
```

## Install

Close OpenOffice, including the Quickstarter. Then use Tools > Extension Manager > Add, or:

```bash
/opt/openoffice4/program/unopkg add --force OpenOffice/built-extension/vistatype-lp.oxt
```

(Windows: `"C:\Program Files (x86)\OpenOffice 4\program\unopkg.com"`.) Keep the file name
`vistatype-lp.oxt`; the toolbar buttons depend on it. Install the Atkinson Hyperlegible Next font too.

## Use

As in LibreOffice: see the [user guide](../LibreOffice/docs/user-guide.md) and
[command reference](../LibreOffice/docs/macros.md). Work on a copy of your document.

## Known differences

- OpenOffice has no binding-margin setting, so bound layouts add it to the inside (left) margin of mirrored
  pages.
- Borders use the older border type, which has no line style.
- Anything else OpenOffice does not support will show as an error message when a command runs.

## What has been checked

- The translated code compiles with Python 2.7.15, and 81 unit tests that need no office pass under it.
- The translated code, run under Python 3 against **LibreOffice** 24.2, passes the LibreOffice test suite.
- Not checked: installation, toolbar, dialogs or any command in Apache OpenOffice itself. Please report the
  full text of any error.

## Tests

```bash
PYTHON2=/path/to/python2.7 python3 -m unittest discover -s OpenOffice/tests -v
```

Without `PYTHON2` (or `python2.7` on the path) the Python 2 run is skipped.


## Native Apache OpenOffice Basic implementation

A separate native-Basic port is being developed in [OOBasicVersion](OOBasicVersion/). It does not share runtime code with the Python 2.7 implementation described above. Its initial status, build instructions, and parity tracker are documented in [OOBasicVersion/README.md](OOBasicVersion/README.md) and [OOBasicVersion/PARITY.md](OOBasicVersion/PARITY.md).

The Basic implementation is partial and has not yet been validated inside Apache OpenOffice. Its packaging uses Python 3 only as a build-time tool; the extension macros themselves are Apache OpenOffice Basic.
