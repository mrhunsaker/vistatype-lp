# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Only macros.py may offer scripts in Tools > Macros."""
import ast
import glob
import os
import unittest

PACKAGE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "python", "vistatype_lp")


def exported(path):
    """Names in the module-level g_exportedScripts, which is what LibreOffice reads."""
    with open(path, encoding="utf-8") as handle:
        for node in ast.parse(handle.read()).body:
            if isinstance(node, ast.Assign) and any(
                    getattr(t, "id", "") == "g_exportedScripts" for t in node.targets):
                return [value.id for value in node.value.elts]
    return None  # missing: LibreOffice would list every function


class MacroListingTests(unittest.TestCase):
    def test_only_macros_module_exports_scripts(self):
        for path in glob.glob(os.path.join(PACKAGE, "*.py")):
            with self.subTest(module=os.path.basename(path)):
                if os.path.basename(path) == "macros.py":
                    self.assertTrue(exported(path))
                else:
                    self.assertEqual(exported(path), [])

    def test_every_public_macro_is_listed(self):
        path = os.path.join(PACKAGE, "macros.py")
        with open(path, encoding="utf-8") as handle:
            public = [node.name for node in ast.parse(handle.read()).body
                      if isinstance(node, ast.FunctionDef) and node.name[0].isupper()]
        self.assertEqual(sorted(exported(path)), sorted(public))

    def test_every_size_from_18_to_42_is_offered(self):
        names = set(exported(os.path.join(PACKAGE, "macros.py")))
        for prefix in ("ApplyLargePrint", "SetLargePrintStyles", "SetSelectedText"):
            for size in range(18, 43, 2):
                self.assertIn("%s%dpt" % (prefix, size), names)


if __name__ == "__main__":
    unittest.main()
