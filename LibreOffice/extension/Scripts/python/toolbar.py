# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Toolbar buttons of the extension: each opens a dialog of related macros."""
import re
import traceback

from vistatype_lp import macros
from vistatype_lp.writer_util import show_message_box

PREFIX = "VistaType: "

# button -> (dialog title, test for the macro names that belong to it)
GROUPS = {
    "Convert": ("Convert", r"(PrepareDocument|ApplyLargePrint|RunLargePrintConversion)\d"),
    "Cleanup": ("Text cleanup", r"Cleanup"),
    "Styles": ("Paragraph and styles",
               r"Paragraph|Styles|NormalizeLargePrintStyles|SetLargePrintStyles|SetSelectedText"),
    "Page": ("Page and graphics", r"Page|Graphics|ResizeLargePrintGraphics"),
    "Contents": ("Contents and page numbers", r"Toc|RefPages"),
    "Tables": ("Tables and lists", r"Table|Lists|FillEmptyLargePrintTableCells|TransposeFirst"),
    "Tools": ("Tools", r"Insert|Links|Template|Report|InspectLargePrintSettings"),
}

# These show their own message box.
REPORTS = ("InspectLargePrintSettings", "RefPagesValidate", "RefPagesFindCandidates",
           "RefPagesCount", "TableCheckIntegrity", "ReportCompatibility")


def group_macros(group):
    """Macro names in one dialog, in the order macros.py lists them."""
    pattern = re.compile(GROUPS[group][1])
    return [f.__name__ for f in macros.g_exportedScripts if pattern.match(f.__name__)]


def label(name):
    """A readable list entry: the macro's description, else its name in words."""
    text = getattr(macros, name).__doc__
    if not text:
        text = re.sub(r"(?<=[a-z])(?=[A-Z0-9])", " ", name)
    return text.strip().rstrip(".")


def _service(name):
    context = XSCRIPTCONTEXT.getComponentContext()  # noqa: F821 - injected by LibreOffice
    return context.ServiceManager.createInstanceWithContext(name, context)


def _message(title, text):
    window = XSCRIPTCONTEXT.getDocument().getCurrentController().getFrame().getContainerWindow()  # noqa: F821
    show_message_box(window, PREFIX + title, text)


def build_dialog(group):
    """Create (but do not show) the dialog for one group."""
    model = _service("com.sun.star.awt.UnoControlDialogModel")
    model.PositionX, model.PositionY = 80, 40
    model.Width, model.Height, model.Title = 220, 190, PREFIX + GROUPS[group][0]

    def add(kind, name, x, y, width, height, **properties):
        control = model.createInstance("com.sun.star.awt.UnoControl%sModel" % kind)
        control.PositionX, control.PositionY = x, y
        control.Width, control.Height = width, height
        for key, value in properties.items():
            setattr(control, key, value)
        model.insertByName(name, control)

    add("ListBox", "list", 6, 6, 208, 158, StringItemList=tuple(map(label, group_macros(group))),
        SelectedItems=(0,))
    add("Button", "run", 110, 170, 50, 14, Label="~Run", PushButtonType=1, DefaultButton=True)
    add("Button", "close", 164, 170, 50, 14, Label="~Close", PushButtonType=2)

    dialog = _service("com.sun.star.awt.UnoControlDialog")
    dialog.setModel(model)
    frame = XSCRIPTCONTEXT.getDocument().getCurrentController().getFrame()  # noqa: F821
    dialog.createPeer(_service("com.sun.star.awt.Toolkit"), frame.getContainerWindow())
    return dialog


def run_macro(name):
    """Run one macro and report success or the reason it could not run."""
    macros.XSCRIPTCONTEXT = XSCRIPTCONTEXT  # noqa: F821 - only this script is given it
    try:
        getattr(macros, name)()
    except ValueError as problem:  # expected: nothing selected, not in a table, ...
        _message(label(name), str(problem))
    except Exception:  # noqa: BLE001 - show it rather than a silent failure
        _message(label(name), traceback.format_exc(limit=3))
    else:
        if name not in REPORTS and not name.startswith("PrepareDocument"):
            _message(label(name), "Done.")


def _open(group):
    dialog = build_dialog(group)
    try:
        if dialog.execute() != 1:  # 1 = Run; 0 = Close or Escape
            return
        position = dialog.getControl("list").getSelectedItemPos()
    finally:
        dialog.dispose()
    if position >= 0:
        run_macro(group_macros(group)[position])


def Convert(*args):
    _open("Convert")


def Cleanup(*args):
    _open("Cleanup")


def Styles(*args):
    _open("Styles")


def Page(*args):
    _open("Page")


def Contents(*args):
    _open("Contents")


def Tables(*args):
    _open("Tables")


def Tools(*args):
    _open("Tools")


g_exportedScripts = (Convert, Cleanup, Styles, Page, Contents, Tables, Tools)
