# VistaType Large Print for Apache OpenOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Build built-extension/vistatype-lp.oxt for Apache OpenOffice 4.1 (Python 2.7).

Run from anywhere with Python 3.9+: python3 OpenOffice/build_extension.py
The sources are the LibreOffice ones; nothing here is a second copy to maintain.
"""
import glob
import os
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SOURCE = os.path.join(os.path.dirname(HERE), "LibreOffice")
sys.path.insert(0, HERE)

from backport import COMPAT, backport  # noqa: E402

TARGET = os.path.join(HERE, "built-extension", "vistatype-lp.oxt")
PACKAGE = "Scripts/python/pythonpath/vistatype_lp/"
AS_IS = ("description.xml", "META-INF/manifest.xml", "Addons.xcu", "WriterWindowState.xcu")


def read(*parts):
    with open(os.path.join(SOURCE, *parts), encoding="utf-8") as handle:
        return handle.read()


def files():
    """Every file in the package: name -> bytes."""
    result = {}
    for name in AS_IS:
        result[name] = read("extension", name).encode("utf-8")
    for icon in sorted(glob.glob(os.path.join(SOURCE, "extension", "icons", "*.png"))):
        with open(icon, "rb") as handle:
            result["icons/" + os.path.basename(icon)] = handle.read()
    for path in sorted(glob.glob(os.path.join(SOURCE, "python", "vistatype_lp", "*.py"))):
        name = os.path.basename(path)
        result[PACKAGE + name] = backport(read("python", "vistatype_lp", name)).encode("utf-8")
    result[PACKAGE + "_compat.py"] = COMPAT.encode("utf-8")
    with open(os.path.join(SOURCE, "python", "vistatype_lp", "LargePrintTemplate.ott"), "rb") as handle:
        result[PACKAGE + "LargePrintTemplate.ott"] = handle.read()
    toolbar = read("extension", "Scripts", "python", "toolbar.py")
    result["Scripts/python/toolbar.py"] = backport(toolbar, compat="vistatype_lp._compat").encode("utf-8")
    return result


def build(target=TARGET):
    os.makedirs(os.path.dirname(target), exist_ok=True)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as package:
        for name, data in files().items():
            package.writestr(name, data)
    return target


if __name__ == "__main__":
    print(build())
