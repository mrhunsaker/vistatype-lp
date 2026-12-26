# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""The toolbar extension: grouping of macros and contents of the package."""
import os
import re
import sys
import tempfile
import unittest
import zipfile
from xml.dom import minidom

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
for folder in ("python", "docs", "extension", os.path.join("extension", "Scripts", "python")):
    sys.path.insert(0, os.path.join(ROOT, folder))

import build_extension  # noqa: E402
import toolbar  # noqa: E402


class ExtensionTests(unittest.TestCase):
    def test_every_macro_is_in_exactly_one_dialog(self):
        listed = [name for group in toolbar.GROUPS for name in toolbar.group_macros(group)]
        everything = [f.__name__ for f in toolbar.macros.g_exportedScripts]
        self.assertEqual(sorted(listed), sorted(everything))

    def test_package_contents(self):
        with tempfile.TemporaryDirectory() as folder:
            with zipfile.ZipFile(build_extension.build(os.path.join(folder, "x.oxt"))) as package:
                names = set(package.namelist())
                for name in names:
                    if name.endswith((".xml", ".xcu")):
                        minidom.parseString(package.read(name))
                addons = package.read("Addons.xcu").decode()
        self.assertIn("Scripts/python/pythonpath/vistatype_lp/macros.py", names)
        for icon in re.findall(r"%origin%/(icons/\w+\.png)", addons):
            self.assertIn(icon, names)
        buttons = set(re.findall(r"toolbar\.py\$(\w+)", addons))
        self.assertEqual(buttons, set(toolbar.GROUPS))
        self.assertEqual(buttons, {f.__name__ for f in toolbar.g_exportedScripts})

    def test_every_command_is_documented_and_the_docs_are_current(self):
        import command_reference
        documented = [row[1] for _title, rows in command_reference.commands() for row in rows]
        self.assertEqual(sorted(documented),
                         sorted(f.__name__ for f in toolbar.macros.g_exportedScripts))
        for name, text in command_reference.render().items():
            with open(os.path.join(ROOT, "docs", name), encoding="utf-8") as handle:
                self.assertEqual(handle.read(), text, "run python3 docs/command_reference.py")


if __name__ == "__main__":
    unittest.main()
