# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Build VistaType-Users-Guide.odt from user-guide.md. Needs pandoc and soffice.

    python3 docs/build_user_guide.py      (from the LibreOffice directory)
"""
import importlib.util
import os
import subprocess
import sys
import tempfile

import uno
from com.sun.star.beans import PropertyValue

DOCS = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(DOCS)
sys.path.insert(0, os.path.join(ROOT, "python"))
spec = importlib.util.spec_from_file_location("probe", os.path.join(ROOT, "audit", "live_probe.py"))
P = importlib.util.module_from_spec(spec)
spec.loader.exec_module(P)

from vistatype_lp.conversions import apply_large_print_font  # noqa: E402

SIZES = {"Title": 30, "Subtitle": 24, "Heading 1": 26, "Heading 2": 22, "Contents 1": 16, "Contents 2": 16}


def main():
    target = os.path.join(DOCS, "VistaType-Users-Guide.odt")
    with tempfile.TemporaryDirectory() as folder:
        draft = os.path.join(folder, "draft.odt")
        subprocess.run(["pandoc", "user-guide.md", "--toc", "--toc-depth=2", "-o", draft], cwd=DOCS, check=True)
        process, profile = P.start_soffice(2180)
        try:
            P.Ctx.desktop = P.connect(2180)
            doc = P.Ctx.desktop.loadComponentFromURL(uno.systemPathToFileUrl(draft), "_blank", 0, ())
            apply_large_print_font(doc)
            styles = doc.getStyleFamilies().getByName("ParagraphStyles")
            styles.getByName("Standard").CharHeight = 16
            for name in styles.getElementNames():
                if name in SIZES:
                    styles.getByName(name).CharHeight = SIZES[name]
            page = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
            page.Width, page.Height = 21590, 27940
            page.LeftMargin = page.RightMargin = page.TopMargin = page.BottomMargin = 1905
            page.FooterIsOn = True
            page.FooterText.setString("")  # pandoc's default footer would repeat the number
            number = doc.createInstance("com.sun.star.text.textfield.PageNumber")
            number.NumberingType = 4
            number.SubType = uno.Enum("com.sun.star.text.PageNumberType", "CURRENT")
            page.FooterText.insertTextContent(page.FooterText.getEnd(), number, False)
            for index in range(doc.getDocumentIndexes().getCount()):
                doc.getDocumentIndexes().getByIndex(index).update()
            doc.storeToURL(uno.systemPathToFileUrl(target), (PropertyValue(Name="FilterName", Value="writer8"),))
            doc.storeToURL(uno.systemPathToFileUrl(os.path.join(tempfile.gettempdir(), "guide.pdf")),
                           (PropertyValue(Name="FilterName", Value="writer_pdf_Export"),))
            doc.close(True)
        finally:
            P.stop_soffice(process, profile)
    print(target)


if __name__ == "__main__":
    main()
