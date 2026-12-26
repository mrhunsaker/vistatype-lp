# VistaType Large Print for Apache OpenOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""The OpenOffice package: contents, translation, and Python 2.7 when it is available."""
import ast
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import build_extension  # noqa: E402
from backport import backport  # noqa: E402

PYTHON2 = os.environ.get("PYTHON2") or shutil.which("python2.7")


class BuildTests(unittest.TestCase):
    def test_package_has_every_module_and_no_annotations(self):
        with tempfile.TemporaryDirectory() as folder:
            with zipfile.ZipFile(build_extension.build(os.path.join(folder, "x.oxt"))) as package:
                names = set(package.namelist())
                for name in names:
                    if not name.endswith(".py"):
                        continue
                    tree = ast.parse(package.read(name))
                    self.assertFalse([n for n in ast.walk(tree) if isinstance(n, (ast.JoinedStr, ast.AnnAssign))],
                                     name)
                    self.assertIn("g_exportedScripts", package.read(name).decode("utf-8"), name)
        source = os.path.join(build_extension.SOURCE, "python", "vistatype_lp")
        for name in os.listdir(source):
            if name.endswith((".py", ".ott")):
                self.assertIn(build_extension.PACKAGE + name, names)

    def test_translation_rules(self):
        code = backport('def f(*a, flag: bool = True) -> str:\n    x: str = f"{flag!r}-{a}"\n    return str(x)\n')
        self.assertNotIn("->", code)
        self.assertIn("'{0!r}-{1}'.format(flag, a)", code)
        self.assertIn("_keywords.pop('flag', True)", code)
        self.assertIn("py_str(x)", code)

    @unittest.skipUnless(PYTHON2, "set PYTHON2 to a Python 2.7 interpreter")
    def test_runs_under_python_2(self):
        self.assertEqual(subprocess.call([sys.executable, os.path.join(HERE, "run_py2_tests.py")],
                                         env=dict(os.environ, PYTHON2=PYTHON2)), 0)


if __name__ == "__main__":
    unittest.main()
