# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Rebuild python/vistatype_lp/LargePrintTemplate.ott. Run from LibreOffice/ (needs soffice)."""
import importlib.util
import os
import sys

import uno
from com.sun.star.beans import PropertyValue

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "python"))
spec = importlib.util.spec_from_file_location("probe", os.path.join(ROOT, "audit", "live_probe.py"))
P = importlib.util.module_from_spec(spec)
spec.loader.exec_module(P)

from vistatype_lp.conversions import run_large_print_conversion  # noqa: E402


def main():
    target = os.path.join(ROOT, "python", "vistatype_lp", "LargePrintTemplate.ott")
    process, profile = P.start_soffice(2190)
    try:
        P.Ctx.desktop = P.connect(2190)
        doc = P.new_doc()
        run_large_print_conversion(doc, base_font_size=18)
        doc.storeToURL(uno.systemPathToFileUrl(target),
                       (PropertyValue(Name="FilterName", Value="writer8_template"),))
        doc.close(True)
    finally:
        P.stop_soffice(process, profile)
    print(target)


if __name__ == "__main__":
    main()
