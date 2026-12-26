#!/usr/bin/env python3
"""Build a native-Basic OXT. Python is used only as a development-time packager."""
from pathlib import Path
from xml.sax.saxutils import escape
import zipfile

ROOT = Path(__file__).resolve().parent
REPO = ROOT.parents[1]
OUT = ROOT / "built-extension" / "vistatype-lp-basic.oxt"
BASIC = ROOT / "Basic"

def xba(module_name: str, source: str) -> bytes:
    body = escape(source)
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n'
            '<script:module xmlns:script="http://openoffice.org/2000/script" '
            f'script:name="{module_name}" script:language="StarBasic">\n'
            f'{body}\n</script:module>\n').encode("utf-8")

def library_files(library: str, module_file: Path):
    module_name = "Module1"
    script_xlb = ('<?xml version="1.0" encoding="UTF-8"?>\n'
                  '<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">\n'
                  '<library:library xmlns:library="http://openoffice.org/2000/library" '
                  f'library:name="{library}" library:readonly="false" library:passwordprotected="false">\n'
                  f'<library:element library:name="{module_name}"/>\n</library:library>\n')
    module_xlb = ('<?xml version="1.0" encoding="UTF-8"?>\n'
                  '<!DOCTYPE library:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n'
                  '<library:module xmlns:library="http://openoffice.org/2000/library" '
                  f'library:name="{module_name}" library:readonly="false"/>\n')
    return {
        f"Basic/{library}/script.xlb": script_xlb.encode("utf-8"),
        f"Basic/{library}/dialog.xlb": ('<?xml version="1.0" encoding="UTF-8"?>\n'
          '<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">\n'
          f'<library:library xmlns:library="http://openoffice.org/2000/library" library:name="{library}"/>\n').encode("utf-8"),
        f"Basic/{library}/{module_name}.xba": xba(module_name, module_file.read_text(encoding="utf-8")),
    }

def main():
    files = {
        "description.xml": (ROOT / "extension/description.xml").read_bytes(),
        "Addons.xcu": (ROOT / "extension/Addons.xcu").read_bytes(),
        "WriterWindowState.xcu": (ROOT / "extension/WriterWindowState.xcu").read_bytes(),
        "META-INF/manifest.xml": (ROOT / "extension/META-INF/manifest.xml").read_bytes(),
    }
    mapping = {
        "VistaTypeCore": "VistaTypeCore.bas",
        "VistaTypeConversions": "VistaTypeConversions.bas",
        "VistaTypePalette": "VistaTypePalette.bas",
        "VistaTypeLayout": "VistaTypeLayout.bas",
        "VistaTypeCommands": "VistaTypeCommands.bas",
        "VistaTypeUI": "VistaTypeUI.bas",
    }
    for library, filename in mapping.items():
        files.update(library_files(library, BASIC / filename))
    # Reuse the exact LibreOffice icons rather than redrawing or approximating them.
    icon_root = REPO / "LibreOffice" / "extension" / "icons"
    for icon in sorted(icon_root.glob("*.png")):
        files["icons/" + icon.name] = icon.read_bytes()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in sorted(files.items()):
            zf.writestr(name, data)
    print(OUT)

if __name__ == "__main__":
    main()
