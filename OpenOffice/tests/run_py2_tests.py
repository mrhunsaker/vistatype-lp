# VistaType Large Print for Apache OpenOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Translate the package and its UNO-free tests, then run them with Python 2.7.

    PYTHON2=/path/to/python2.7 python3 OpenOffice/tests/run_py2_tests.py
"""
import io
import os
import re
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
OO = os.path.dirname(HERE)
sys.path.insert(0, OO)

import build_extension  # noqa: E402
from backport import backport  # noqa: E402

TESTS = ("test_conversions.py", "test_large_print.py", "test_style_names.py")

# Names Python 3's unittest has and Python 2's spells differently.
RUNNER = '''import sys, unittest
unittest.TestCase.assertRaisesRegex = unittest.TestCase.assertRaisesRegexp
unittest.TestCase.assertCountEqual = unittest.TestCase.assertItemsEqual
if not hasattr(unittest.TestCase, "subTest"):
    import contextlib

    @contextlib.contextmanager
    def subTest(self, msg=None, **params):
        yield
    unittest.TestCase.subTest = subTest
import types
if not hasattr(types, "SimpleNamespace"):
    class SimpleNamespace(object):
        def __init__(self, **values):
            self.__dict__.update(values)
    types.SimpleNamespace = SimpleNamespace
suite = unittest.defaultTestLoader.discover("tests")
sys.exit(not unittest.TextTestRunner(verbosity=1).run(suite).wasSuccessful())
'''


def stage(folder):
    with zipfile.ZipFile(build_extension.build(os.path.join(folder, "x.oxt"))) as package:
        package.extractall(folder)
    os.mkdir(os.path.join(folder, "tests"))
    for name in TESTS:
        source = build_extension.read("tests", name)
        with io.open(os.path.join(folder, "tests", name), "w", encoding="utf-8") as handle:
            code = backport(source, compat="vistatype_lp._compat")
            # Python 2 wants a byte string as the name of a class made with type().
            handle.write(re.sub(r"\btype\('(\w+)'", r"type(b'\1'", code))
    with open(os.path.join(folder, "runner.py"), "w") as handle:
        handle.write(RUNNER)
    return os.path.join(folder, "Scripts", "python", "pythonpath")


def main():
    python2 = os.environ.get("PYTHON2", "python2.7")
    with tempfile.TemporaryDirectory() as folder:
        package_path = stage(folder)
        return subprocess.call([python2, "runner.py"], cwd=folder,
                               env=dict(os.environ, PYTHONPATH=package_path))


if __name__ == "__main__":
    sys.exit(main())
