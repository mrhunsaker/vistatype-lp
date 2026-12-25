# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Run the macros through LibreOffice's real Python script provider (BUG-022).

Uses a throw-away user profile, installs the package into its
``Scripts/python`` folder, and invokes the macros by script URI exactly as
Tools > Macros would. Skipped when the script provider is not installed.
"""
import os
import re
import shutil
import subprocess
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))


def _has_script_provider():
    """Look beside the soffice on PATH too (e.g. /opt/libreoffice26.8/program)."""
    soffice = shutil.which("soffice")
    folders = ["/usr/lib/libreoffice/program", "/opt/libreoffice/program",
               "C:/Program Files/LibreOffice/program"]
    if soffice:
        folders.append(os.path.dirname(os.path.realpath(soffice)))
    return any(os.path.exists(os.path.join(folder, "pythonscript.py")) for folder in folders)


PROVIDER = _has_script_provider()
try:
    import uno
    HAVE = shutil.which("soffice") is not None and PROVIDER
except ImportError:
    HAVE = False

PORT = 2092


@unittest.skipUnless(HAVE, "needs python3-uno, soffice and the Python script provider")
class MacroLoadingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.profile = tempfile.mkdtemp(prefix="vt_profile_")
        scripts = os.path.join(cls.profile, "user", "Scripts", "python")
        os.makedirs(scripts)
        shutil.copytree(os.path.join(HERE, "..", "python", "vistatype_lp"),
                        os.path.join(scripts, "vistatype_lp"),
                        ignore=shutil.ignore_patterns("__pycache__"))
        cls.proc = subprocess.Popen(
            ["soffice", "--headless", "--invisible", "--norestore", "--nologo",
             "-env:UserInstallation=" + uno.systemPathToFileUrl(cls.profile),
             "--accept=socket,host=localhost,port=%d;urp;" % PORT],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local)
        import time
        for _ in range(240):
            try:
                cls.ctx = resolver.resolve(
                    "uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % PORT)
                break
            except Exception:
                time.sleep(0.5)
        smgr = cls.ctx.ServiceManager
        cls.desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", cls.ctx)
        cls.factory = smgr.createInstanceWithContext(
            "com.sun.star.script.provider.MasterScriptProviderFactory", cls.ctx)

    @classmethod
    def tearDownClass(cls):
        try:
            cls.desktop.terminate()
        except Exception:
            pass
        try:
            cls.proc.wait(timeout=30)
        except Exception:
            cls.proc.kill()
        shutil.rmtree(cls.profile, ignore_errors=True)

    def run_macro(self, doc, name):
        provider = self.factory.createScriptProvider(doc)
        uri = "vnd.sun.star.script:vistatype_lp/macros.py$%s?language=Python&location=user" % name
        return provider.getScript(uri).invoke((), (), ())[0]

    def test_macros_load_and_change_the_document(self):
        doc = self.desktop.loadComponentFromURL("private:factory/swriter", "_blank", 0, ())
        try:
            doc.getText().setString("hello  world")
            info = self.run_macro(doc, "InspectLargePrintSettings")
            self.assertIn("default_font_size", str(info))
            self.run_macro(doc, "ApplyLargePrint18pt")
            default = doc.getStyleFamilies().getByName("ParagraphStyles").getByName(
                "Standard")
            self.assertEqual(default.CharHeight, 18.0)
            self.assertEqual(doc.getText().getString(), "hello world")
            # Styles were changed, and Writer drops its undo history when that happens.
        finally:
            doc.close(True)

    def test_text_only_macro_is_one_undo_step(self):
        doc = self.desktop.loadComponentFromURL("private:factory/swriter", "_blank", 0, ())
        try:
            doc.getText().setString("a  b")
            self.run_macro(doc, "CleanupLargePrintText")
            manager = doc.getUndoManager()
            self.assertEqual(doc.getText().getString(), "a b")
            self.assertEqual(manager.getCurrentUndoActionTitle(), "VistaType Large Print: clean up text")
            manager.undo()
            self.assertEqual(doc.getText().getString(), "a  b")
        finally:
            doc.close(True)

    def test_every_menu_entry_runs(self):
        """Each entry runs on the manual test document, or fails for a known reason."""
        with open(os.path.join(HERE, "..", "python", "vistatype_lp", "macros.py"),
                  encoding="utf-8") as handle:
            names = re.findall(r"\w+", handle.read().split("g_exportedScripts = (")[1])
        expected = {  # macro: text of the error it should raise on this document
            **{"SetSelectedText%dpt" % size: "Select text" for size in range(18, 43, 2)},
            "TocCleanText": "Select the entire table of contents",
            "ListsToText": "rendered list label",  # bulleted items have no label text
            "TemplateAttachAndConvert": "does not exist",  # empty template folder
        }
        url = uno.systemPathToFileUrl(os.path.join(HERE, "fixtures", "macro-test.odt"))
        for name in names:
            with self.subTest(macro=name):
                doc = self.desktop.loadComponentFromURL(url, "_blank", 0, ())
                try:
                    doc.getCurrentController().getFrame().activate()
                    if name.startswith("Table"):
                        cell = doc.getTextTables().getByIndex(0).getCellByName("B2")
                        doc.getCurrentController().getViewCursor().gotoRange(cell.getStart(), False)
                    if name in expected:
                        with self.assertRaisesRegex(Exception, expected[name]):
                            self.run_macro(doc, name)
                    else:
                        self.run_macro(doc, name)
                finally:
                    doc.close(True)


if __name__ == "__main__":
    unittest.main()
