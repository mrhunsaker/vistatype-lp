# VistaType Large Print for LibreOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Live UNO audit probes for the Writer port.

Each check exercises one function in ``vistatype_lp`` against a REAL Writer
document and reports PASS when the behavior is correct. Check ids match the
``id`` fields in ``LibreOffice/bug_remediation.json``. A fixed bug must flip
from FAIL to PASS here before it is marked complete in that file.

Usage (from the LibreOffice directory)::

    python audit/live_probe.py                 # starts/stops its own soffice
    python audit/live_probe.py --port 2002     # reuse a running listener
    python audit/live_probe.py --only BUG-001 BUG-003
    python audit/live_probe.py --json out.json

Requires LibreOffice plus a Python that can ``import uno`` (on Debian/Ubuntu:
``apt install libreoffice-writer python3-uno``). The probes only create
temporary hidden documents; they never touch user files.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "python"))

try:
    import uno
    from com.sun.star.beans import PropertyValue
except ImportError:  # pragma: no cover
    sys.exit("This script needs a Python with the 'uno' module (see docstring).")

from vistatype_lp import conversions as C  # noqa: E402
from vistatype_lp import large_print as L  # noqa: E402

CHECKS = []


def check(check_id, title):
    def deco(fn):
        CHECKS.append((check_id, title, fn))
        return fn
    return deco


# ---------------------------------------------------------------- helpers --
def connect(port):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local)
    url = "uno:socket,host=localhost,port=%d;urp;StarOffice.ComponentContext" % port
    last = None
    for _ in range(240):  # a cold CI runner needs up to a minute to create its first profile
        try:
            ctx = resolver.resolve(url)
            return ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", ctx)
        except Exception as exc:  # noqa: BLE001
            last = exc
            time.sleep(0.5)
    raise RuntimeError("Cannot connect to soffice: %s" % last)


def _pv(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


class Ctx:
    desktop = None


def start_soffice(port):
    """Start a headless soffice with its own throw-away profile (never the user's profile).

    A private profile also avoids the single-instance hand-off: a second soffice
    using the same profile joins the first one and exits.
    """
    profile = tempfile.mkdtemp(prefix="vt_profile_")
    proc = subprocess.Popen(
        ["soffice", "--headless", "--invisible", "--norestore", "--nologo",
         "-env:UserInstallation=" + uno.systemPathToFileUrl(profile),
         "--accept=socket,host=localhost,port=%d;urp;" % port],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return proc, profile


def stop_soffice(proc, profile):
    """Terminate the instance, wait for it to exit and delete its profile."""
    try:
        Ctx.desktop.terminate()
    except Exception:  # noqa: BLE001
        pass
    try:
        proc.wait(timeout=30)
    except Exception:  # noqa: BLE001
        proc.kill()
    shutil.rmtree(profile, ignore_errors=True)


def new_doc():
    return Ctx.desktop.loadComponentFromURL(
        "private:factory/swriter", "_blank", 0, (_pv("Hidden", True),))


def fill(doc, texts):
    text = doc.getText()
    cur = text.createTextCursor()
    cur.gotoEnd(False)
    for i, t in enumerate(texts):
        text.insertString(cur, t, False)
        if i < len(texts) - 1:
            text.insertControlCharacter(cur, 0, False)  # real paragraph break


def body(doc):
    out, e = [], doc.getText().createEnumeration()
    while e.hasMoreElements():
        out.append(e.nextElement())
    return out


def para_texts(doc):
    return [p.getString() for p in body(doc)
            if p.supportsService("com.sun.star.text.Paragraph")]


def add_table(doc, values):
    rows, cols = len(values), len(values[0])
    tbl = doc.createInstance("com.sun.star.text.TextTable")
    tbl.initialize(rows, cols)
    cur = doc.getText().createTextCursor()
    cur.gotoEnd(False)
    doc.getText().insertTextContent(cur, tbl, False)
    for r in range(rows):
        for c in range(cols):
            tbl.getCellByPosition(c, r).setString(values[r][c])
    return tbl


def style_exists(doc, family, name):
    return doc.getStyleFamilies().getByName(family).hasByName(name)


def add_style(doc, name, family="ParagraphStyles"):
    fam = doc.getStyleFamilies().getByName(family)
    if not fam.hasByName(name):
        kind = ("com.sun.star.style.ParagraphStyle"
                if family == "ParagraphStyles" else "com.sun.star.style.CharacterStyle")
        fam.insertByName(name, doc.createInstance(kind))


# ----------------------------------------------------------------- checks --
@check("BUG-001", "apply_large_print runs (LineSpacingMode is a constants group)")
def _(doc):
    fill(doc, ["x"])
    L.apply_large_print(doc, 18)
    return True, "ok"


@check("BUG-002", "set_table_border_weights leaves visible borders of the legacy width")
def _(doc):
    t = add_table(doc, [["a", "b"], ["c", "d"]])
    C.set_table_border_weights(doc, 18)
    b = t.TableBorder2
    ok = b.TopLine.LineStyle == 0 and b.TopLine.LineWidth == 79
    return ok, "top line style=%s width=%s (want 0/79)" % (b.TopLine.LineStyle, b.TopLine.LineWidth)


@check("BUG-003", "table replacement functions (transpose/accessible list/column text) work")
def _(doc):
    fill(doc, ["before"])
    t = add_table(doc, [["a", "b", "c"], ["d", "e", "f"]])
    try:
        C.transpose_writer_table(doc, t)
    except Exception as exc:  # noqa: BLE001
        return False, "transpose_writer_table raised %s" % type(exc).__name__
    return doc.getTextTables().getCount() == 1, "tables=%d" % doc.getTextTables().getCount()


@check("BUG-004", "reflow_writer_table builds rows x columns in the right order")
def _(doc):
    fill(doc, ["before"])
    t = add_table(doc, [["a", "b", "c", "d", "e", "f"]])
    try:
        n = C.reflow_writer_table(doc, t, 3)
    except Exception as exc:  # noqa: BLE001
        return False, "raised %s" % type(exc).__name__
    return (n.Rows.getCount(), n.Columns.getCount()) == (2, 3), "%dx%d" % (n.Rows.getCount(), n.Columns.getCount())


@check("BUG-005", "multi-line fill-in produces separate paragraphs")
def _(doc):
    cur = doc.getText().createTextCursor()
    C.insert_fill_in_line(doc, cur, 5, 3)
    return len(para_texts(doc)) == 3, "paragraphs=%d (want 3)" % len(para_texts(doc))


@check("BUG-006", "image functions see graphics in the document")
def _(doc):
    import base64, tempfile
    png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
    path = os.path.join(tempfile.gettempdir(), "vt_probe.png")
    open(path, "wb").write(png)
    fill(doc, ["x"])
    g = doc.createInstance("com.sun.star.text.TextGraphicObject")
    g.GraphicURL = uno.systemPathToFileUrl(path)
    g.Width, g.Height = 40000, 50000
    cur = doc.getText().createTextCursor()
    cur.gotoEnd(False)
    doc.getText().insertTextContent(cur, g, False)
    n = C.resize_images_to_page(doc)
    return n == 1, "resized=%d (want 1)" % n


@check("BUG-007", "keep-with-next helpers work (property is ParaKeepTogether)")
def _(doc):
    fill(doc, ["p"])
    p = body(doc)[0]
    try:
        C.set_paragraph_keep_with_next(p, True)
    except Exception as exc:  # noqa: BLE001
        return False, "raised %s" % type(exc).__name__
    return True, "ok"


@check("BUG-008", "small caps are turned off and all caps turned on (as the VBA does)")
def _(doc):
    fill(doc, ["Hello world"])
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(5, True)
    c.setPropertyValue("CharCaseMap", 4)  # SMALLCAPS
    n = C.convert_small_caps_to_uppercase(doc)
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(5, True)
    case = c.getPropertyValue("CharCaseMap")
    return n == 1 and case == 1, "changed=%d CharCaseMap=%s (want 1 = UPPERCASE)" % (n, case)


@check("BUG-009", "hyperlinks stored as HyperLinkURL character attributes are converted")
def _(doc):
    fill(doc, ["Click here now"])
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(6, False)
    c.goRight(4, True)
    c.setPropertyValue("HyperLinkURL", "https://example.org/x")
    n = C.convert_hyperlinks_to_text(doc)
    return n >= 1 and "example.org" in para_texts(doc)[0], "changed=%d text=%r" % (n, para_texts(doc))


@check("BUG-010", "Word style names resolve to real Writer styles (Normal, TOC 1, Text Body)")
def _(doc):
    from vistatype_lp.writer_util import resolve_paragraph_style as resolve
    resolved = {n: resolve(doc, n) for n in ("Normal", "TOC 1", "Text Body")}
    add_style(doc, "Body text (1)")
    fill(doc, ["hello"])
    body(doc)[0].setPropertyValue("ParaStyleName", "Body text (1)")
    C.fix_abbyy_text_and_headers(doc)
    now = body(doc)[0].getPropertyValue("ParaStyleName")
    ok = all(resolved.values()) and now != "Body text (1)"
    return ok, "resolved=%s; abbyy paragraph style now %r" % (resolved, now)


@check("BUG-011", "normalize_paragraph_styles reassigns alias-styled paragraphs")
def _(doc):
    fill(doc, ["one", "two"])
    for p in body(doc):
        p.setPropertyValue("ParaStyleName", "Text body")
    r = C.normalize_paragraph_styles(doc, 18)
    return r["paragraphs_reassigned"] == 2, "reassigned=%d (want 2)" % r["paragraphs_reassigned"]


@check("BUG-012", "6 pt paragraph spacing becomes ~212 (1/100 mm), not 600")
def _(doc):
    fill(doc, ["one"])
    C.fix_paragraph_spacing(doc, space_after_pt=6)
    v = body(doc)[0].ParaBottomMargin
    return abs(v - 212) <= 2, "ParaBottomMargin=%d (want ~212)" % v


@check("BUG-013", "remove_unused_custom_styles deletes an unused custom style, keeps LP styles")
def _(doc):
    for n in ("Foo Custom", "Text Blue", "1 point"):
        add_style(doc, n)
    C.remove_unused_custom_styles(doc)
    fam = doc.getStyleFamilies().getByName("ParagraphStyles")
    gone = not fam.hasByName("Foo Custom")
    kept = fam.hasByName("Text Blue") and fam.hasByName("1 point")
    return gone and kept, "custom removed=%s, LP styles kept=%s" % (gone, kept)


@check("BUG-014", "functions tolerate tables and reach text inside table cells")
def _(doc):
    t = add_table(doc, [["1st", "x"]])
    cell = t.getCellByPosition(0, 0)
    c = cell.createTextCursor()
    c.gotoStart(False)
    c.goRight(1, False)
    c.goRight(2, True)
    c.setPropertyValue("CharEscapement", 33)
    C.convert_superscript_ordinals_to_text(doc)
    c = cell.createTextCursor()
    c.gotoStart(False)
    c.goRight(1, False)
    c.goRight(2, True)
    esc = c.getPropertyValue("CharEscapement")
    try:
        C.format_toc_page_numbers(doc, "Contents 1")
        crashed = False
    except Exception:  # noqa: BLE001
        crashed = True
    return esc == 0 and not crashed, "cell escapement=%s, toc crashed on table=%s" % (esc, crashed)


@check("BUG-015", "format_print_page_number_paragraphs is idempotent")
def _(doc):
    add_style(doc, "Print Pg Num")
    fill(doc, ["pn23 "])
    body(doc)[0].setPropertyValue("ParaStyleName", "Print Pg Num")
    C.format_print_page_number_paragraphs(doc)
    once = para_texts(doc)[0]
    C.format_print_page_number_paragraphs(doc)
    twice = para_texts(doc)[0]
    return once == twice, "once=%r twice=%r" % (once, twice)


@check("BUG-016", "cleanup pipeline keeps tabs in Print Pg Num/TOC paragraphs and removes dash spaces like VBA")
def _(doc):
    fill(doc, ["Intro\t5", "a \u2014 b"])
    C.cleanup_text_artifacts(doc)
    t = para_texts(doc)
    return "\t" in t[0] and t[1] == "a\u2014b", "paragraphs=%r" % t


@check("BUG-017", "punctuation cleanup matches VBA set (space after opening quote, before closing quote)")
def _(doc):
    fill(doc, ["say \u201c hi \u201d now", "[ x ]"])
    C.remove_spaces_before_punctuation(doc)
    t = para_texts(doc)
    return t == ["say \u201chi\u201d now", "[x]"], "paragraphs=%r" % t


@check("BUG-018", "clean_toc_text cleans only the TOC paragraphs it is given")
def _(doc):
    fill(doc, ["Body \u2013 text *kept*", "Intro \u2026 5"])
    toc = [body(doc)[1]]
    try:
        C.clean_toc_text(doc)  # no scope and no selection: must refuse
        refused = False
    except ValueError:
        refused = True
    C.clean_toc_text(doc, toc)
    t = para_texts(doc)
    ok = refused and t[0] == "Body \u2013 text *kept*" and t[1] == "Intro 5"
    return ok, "refused without scope=%s, paragraphs=%r" % (refused, t)


@check("BUG-019", "roman-numeral page detection does not match ordinary words")
def _(doc):
    hits = [s for s in ("Chapter Mix", "Summary Li") if C.find_toc_page_number(s)]
    return not hits, "false positives: %s" % hits


@check("BUG-020", "list-to-text keeps character formatting (bold)")
def _(doc):
    fill(doc, ["one bold word"])
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(4, False)
    c.goRight(4, True)
    c.setPropertyValue("CharWeight", 150.0)
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.gotoEnd(True)
    c.setPropertyValue("NumberingStyleName", "Numbering 123")
    C.convert_writer_lists_to_text(doc)
    weights, e = [], body(doc)[0].createEnumeration()
    while e.hasMoreElements():
        weights.append(e.nextElement().CharWeight)
    return 150.0 in weights, "portion weights=%s" % weights


@check("BUG-021", "fill-in line uses single-underlined underscores like VBA")
def _(doc):
    cur = doc.getText().createTextCursor()
    C.insert_fill_in_line(doc, cur, 5, 1)
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.gotoEnd(True)
    c.collapseToEnd()
    c.goLeft(5, True)
    u = c.getPropertyValue("CharUnderline")
    return u == 1, "CharUnderline of the underscores=%s (want 1)" % u


@check("BUG-022", "macros.py loads the way LibreOffice loads scripts (no __file__ while it runs)")
def _(doc):
    macros = os.path.abspath(os.path.join(HERE, "..", "python", "vistatype_lp", "macros.py"))
    # LibreOffice compiles with the real path as filename and defines __file__ only AFTER exec().
    code = (
        "import types\n"
        "src=open(%r,encoding='utf-8').read()\n"
        "m=types.ModuleType('ooo_script_framework'); m.XSCRIPTCONTEXT=object()\n"
        "exec(compile(src,%r,'exec'),m.__dict__)\n"
        "assert callable(m.ApplyLargePrint18pt)\n"
    ) % (macros, macros)
    env = {k: v for k, v in os.environ.items() if k != "PYTHONPATH"}
    run = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, env=env)
    tail = (run.stderr.strip().splitlines() or ["ok"])[-1]
    return run.returncode == 0, tail + " (see tests/test_live_macros.py for the real script provider)"


@check("BUG-023", "set_selected_text_size rejects an empty selection")
def _(doc):
    fill(doc, ["hello"])
    try:
        L.set_selected_text_size(doc, 24)
    except ValueError:
        return True, "raised ValueError"
    return False, "no error with nothing selected"


@check("BUG-024", "remove_headers_and_footers behaves as documented (content is discarded, as in VBA)")
def _(doc):
    ps = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
    ps.HeaderIsOn = True
    ps.HeaderText.setString("HEADER")
    n = C.remove_headers_and_footers(doc)
    off = not ps.HeaderIsOn
    ps.HeaderIsOn = True
    gone = ps.HeaderText.getString() == ""
    return n >= 1 and off and gone, "disabled=%s, text after re-enable=%r" % (off, ps.HeaderText.getString())


@check("BUG-025", "remove_empty_paragraphs(preserve_multiple=True) collapses runs to one blank")
def _(doc):
    fill(doc, ["a", "", "", "b"])
    C.remove_empty_paragraphs(doc, preserve_multiple=True)
    return para_texts(doc) == ["a", "", "b"], "paragraphs=%r" % para_texts(doc)


@check("BUG-026", "cleanup counts report only real changes")
def _(doc):
    fill(doc, ["a \u2014 b"])
    r = C.normalize_dash_spacing(doc)
    return r == 0, "reported %d changes on already-normalized text" % r


@check("BUG-027", "type hints in conversions.py resolve")
def _(doc):
    import typing
    try:
        typing.get_type_hints(C.reflow_table_cells)
    except NameError as exc:
        return False, str(exc)
    return True, "ok"


@check("BUG-031", "format_tagged_reference_page_paragraphs only rewrites the tagged paragraph")
def _(doc):
    add_style(doc, "Print Pg Num")
    fill(doc, ["$pg23", "body one", "body two"])
    C.format_tagged_reference_page_paragraphs(doc)
    t = para_texts(doc)
    return len(t) == 3 and t[1:] == ["body one", "body two"], "paragraphs=%r" % t


@check("BUG-030", "remove_hyperlink_formatting also removes the link itself (Sh_Remove_Hyperlinks)")
def _(doc):
    fill(doc, ["Click here"])
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(6, False)
    c.goRight(4, True)
    c.setPropertyValue("HyperLinkURL", "https://example.org/x")
    C.remove_hyperlink_formatting(doc)
    c = doc.getText().createTextCursor()
    c.gotoStart(False)
    c.goRight(6, False)
    c.goRight(4, True)
    url = c.getPropertyValue("HyperLinkURL")
    return url == "", "HyperLinkURL still %r" % url


# ------------------------------------------------------------------ main --
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=0, help="reuse a running listener")
    ap.add_argument("--only", nargs="*", help="check ids to run")
    ap.add_argument("--json", help="write results to this file")
    args = ap.parse_args()

    proc = profile = None
    port = args.port or 2002
    if not args.port:
        proc, profile = start_soffice(port)
    results = []
    try:
        Ctx.desktop = connect(port)
        for cid, title, fn in CHECKS:
            if args.only and cid not in args.only:
                continue
            doc = new_doc()
            try:
                ok, detail = fn(doc)
            except Exception as exc:  # noqa: BLE001
                ok, detail = False, "EXC %s: %s" % (type(exc).__name__, str(exc)[:160])
            finally:
                try:
                    doc.close(True)
                except Exception:  # noqa: BLE001
                    pass
            results.append({"id": cid, "title": title, "pass": bool(ok), "detail": detail})
            print("%-8s %s  %s\n         %s" % (cid, "PASS" if ok else "FAIL", title, detail))
    finally:
        if proc:
            stop_soffice(proc, profile)
    passed = sum(r["pass"] for r in results)
    print("\n%d/%d checks pass" % (passed, len(results)))
    if args.json:
        with open(args.json, "w", encoding="utf-8") as fh:
            json.dump(results, fh, indent=2)
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
