# VistaType Large Print for Apache OpenOffice
# Copyright (C) 2015-2026 Jerry Whittaker
# SPDX-License-Identifier: GPL-3.0-or-later
"""Translate the LibreOffice Python 3 sources to Python 2.7 (OpenOffice 4.1).

Run with Python 3.9 or later. Only the constructs this code base uses are
handled; anything else that Python 2 lacks is rejected, so it cannot slip by.
"""
import ast

HEADER = '''# -*- coding: utf-8 -*-
# Generated from the LibreOffice sources by OpenOffice/backport.py. Do not edit.
# Copyright (C) 2015-2026 Jerry Whittaker. SPDX-License-Identifier: GPL-3.0-or-later
'''
FUTURE = "from __future__ import absolute_import, division, print_function, unicode_literals\n"

# Imported into every module: Python 3 behavior for text, rounding and regular expressions.
COMPAT = '''# -*- coding: utf-8 -*-
"""Python 2.7 stand-ins for the Python 3 behavior the port relies on."""
from __future__ import absolute_import, division, print_function, unicode_literals

import re as _re
import sys

# Not a macro file: keeps these out of the macro lists.
g_exportedScripts = ()

PY2 = sys.version_info[0] == 2

if PY2:
    py_str = unicode  # noqa: F821
    _builtin_round = round

    def round(number, digits=None):  # Python 3 returns an int without digits
        if digits is None:
            return int(_builtin_round(number))
        return _builtin_round(number, digits)

    class _Re(object):
        """The re module with Unicode matching on by default, plus fullmatch."""

        def __getattr__(self, name):
            return getattr(_re, name)

        def compile(self, pattern, flags=0):
            return _Pattern(pattern, flags | _re.UNICODE)

        def match(self, pattern, string, flags=0):
            return self._get(pattern, flags).match(string)

        def search(self, pattern, string, flags=0):
            return self._get(pattern, flags).search(string)

        def fullmatch(self, pattern, string, flags=0):
            return self._get(pattern, flags).fullmatch(string)

        def sub(self, pattern, repl, string, count=0, flags=0):
            return self._get(pattern, flags).sub(repl, string, count)

        def subn(self, pattern, repl, string, count=0, flags=0):
            return self._get(pattern, flags).subn(repl, string, count)

        def split(self, pattern, string, maxsplit=0, flags=0):
            return self._get(pattern, flags).split(string, maxsplit)

        def findall(self, pattern, string, flags=0):
            return self._get(pattern, flags).findall(string)

        def finditer(self, pattern, string, flags=0):
            return self._get(pattern, flags).finditer(string)

        def _get(self, pattern, flags):
            if isinstance(pattern, _Pattern):
                return pattern
            return _Pattern(pattern, flags | _re.UNICODE)

    class _Pattern(object):
        def __init__(self, pattern, flags):
            self._compiled = _re.compile(pattern, flags)
            self._full = _re.compile("(?:%s)\\\\Z" % pattern, flags)

        def __getattr__(self, name):
            return getattr(self._compiled, name)

        def fullmatch(self, string):
            return self._full.match(string)

    re = _Re()
else:  # lets the translated code be tested under Python 3 too
    py_str = str
    round = round
    re = _re
'''


class Backport(ast.NodeTransformer):
    def __init__(self):
        self.uses = set()

    def visit_ImportFrom(self, node):
        if node.module in ("__future__", "typing", "dataclasses"):
            return None
        return node

    def visit_Import(self, node):
        if [alias.name for alias in node.names] == ["re"]:
            self.uses.add("re")
            return None
        return node

    def _function(self, node):
        args = node.args
        for arg in args.posonlyargs + args.args + args.kwonlyargs:
            arg.annotation = None
        for arg in (args.vararg, args.kwarg):
            if arg:
                arg.annotation = None
        if args.kwonlyargs:  # Python 2 has no keyword-only arguments
            if args.vararg:  # f(*a, flag=True) becomes f(*a, **kw)
                if args.kwarg or any(default is None for default in args.kw_defaults):
                    raise SyntaxError("unsupported keyword-only arguments: " + node.name)
                args.kwarg = ast.arg("_keywords")
                node.body[:0] = [ast.Assign(
                    targets=[ast.Name(arg.arg, ast.Store())], lineno=0,
                    value=ast.Call(ast.Attribute(ast.Name("_keywords", ast.Load()), "pop", ast.Load()),
                                   [ast.Constant(arg.arg), default], []))
                    for arg, default in zip(args.kwonlyargs, args.kw_defaults)]
            else:
                for arg, default in zip(args.kwonlyargs, args.kw_defaults):
                    if default is None and args.defaults:
                        raise SyntaxError("required keyword-only argument: " + node.name)
                    args.args.append(arg)
                    if default is not None:
                        args.defaults.append(default)
            args.kwonlyargs, args.kw_defaults = [], []
        node.returns = None
        self.generic_visit(node)
        return node

    visit_FunctionDef = _function

    def visit_AnnAssign(self, node):
        if node.value is None:
            return None
        self.generic_visit(node)
        return ast.Assign(targets=[node.target], value=node.value, lineno=0)

    def visit_Raise(self, node):
        node.cause = None
        self.generic_visit(node)
        return node

    def visit_Expr(self, node):
        if isinstance(node.value, ast.YieldFrom):
            item = "_item"
            return ast.For(target=ast.Name(item, ast.Store()), iter=self.visit(node.value.value),
                           body=[ast.Expr(ast.Yield(ast.Name(item, ast.Load())))], orelse=[], lineno=0)
        self.generic_visit(node)
        return node

    def visit_JoinedStr(self, node):
        """f"a {x!r:>4}" becomes "a {0!r:>4}".format(x)."""
        template, values = "", []
        for part in node.values:
            if isinstance(part, ast.Constant):
                template += part.value.replace("{", "{{").replace("}", "}}")
                continue
            spec = ""
            if part.format_spec is not None:
                if not all(isinstance(p, ast.Constant) for p in part.format_spec.values):
                    raise SyntaxError("nested f-string format at line %s" % node.lineno)
                spec = ":" + "".join(p.value for p in part.format_spec.values)
            conversion = "" if part.conversion == -1 else "!" + chr(part.conversion)
            template += "{%d%s%s}" % (len(values), conversion, spec)
            values.append(self.visit(part.value))
        return ast.Call(ast.Attribute(ast.Constant(template), "format", ast.Load()), values, [])

    def visit_Name(self, node):
        if node.id == "str":
            self.uses.add("py_str")
            node.id = "py_str"
        elif node.id == "round":
            self.uses.add("round")
        return node

    def visit_Attribute(self, node):
        self.generic_visit(node)
        if node.attr == "casefold":
            node.attr = "lower"
        return node

    def visit_ClassDef(self, node):
        self.generic_visit(node)
        if not node.bases:
            node.bases = [ast.Name("object", ast.Load())]
        return node


def _namedtuple(node):
    """A frozen dataclass of annotated fields becomes a namedtuple with defaults."""
    names, defaults, methods = [], [], []
    for statement in node.body:
        if isinstance(statement, ast.AnnAssign):
            names.append(statement.target.id)
            if statement.value is not None:
                defaults.append(ast.unparse(statement.value))
        elif isinstance(statement, ast.FunctionDef):
            methods.append(statement)
    source = "class %s(__import__(str('collections')).namedtuple(str('%s'), [%s])):\n    __slots__ = ()\n" % (
        node.name, node.name, ", ".join("str('%s')" % name for name in names))
    new = ast.parse(source).body[0]
    new.body += [Backport().visit(method) for method in methods]
    tail = ast.parse("%s.__new__.__defaults__ = (%s)" % (node.name, "".join(d + ", " for d in defaults)))
    return [new] + tail.body


def backport(source, compat="._compat"):
    """Return ``source`` rewritten for Python 2.7. ``compat`` is how to import the stand-ins."""
    tree = ast.parse(source)
    body = []
    for statement in tree.body:  # dataclasses are top-level only
        if isinstance(statement, ast.ClassDef) and any(
                "dataclass" in ast.unparse(d) for d in statement.decorator_list):
            body += _namedtuple(statement)
        else:
            body.append(statement)
    tree.body = body
    worker = Backport()
    tree = worker.visit(tree)
    for node in ast.walk(tree):
        if isinstance(node, (ast.Nonlocal, ast.NamedExpr, ast.YieldFrom, ast.AsyncFunctionDef, ast.JoinedStr)):
            raise SyntaxError("not translated: %s at line %s" % (type(node).__name__, node.lineno))
    ast.fix_missing_locations(tree)
    code = ast.unparse(tree)
    future = FUTURE
    if ast.get_docstring(tree) is not None:  # the docstring must stay first
        doc, code = ast.unparse(tree.body[0]), ast.unparse(ast.Module(tree.body[1:], []))
        future = doc + "\n" + FUTURE
    uses = sorted(worker.uses)
    imports = "from %s import %s\n" % (compat, ", ".join(uses)) if uses else ""
    # macros.py runs as a loose script: import only after it has set up sys.path.
    setup = "\n_ensure_package_on_path()\n"
    if imports and setup in code:
        code = code.replace(setup, setup + "from vistatype_lp._compat import %s\n" % ", ".join(uses), 1)
        imports = ""
    return HEADER + future + imports + code + "\n"
