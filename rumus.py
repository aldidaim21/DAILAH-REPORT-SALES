"""
Hitung rumus Excel sederhana (IF, IFERROR, OR, AND, SUM, AVERAGE, + - * / ^ & dan perbandingan).

Dipakai supaya report yang diunduh langsung menampilkan angka di HP: pratinjau WhatsApp/Drive tidak menghitung rumus,
hanya menampilkan hasil yang tersimpan di file. Rumus yang tidak didukung dilewati; Excel tetap menghitungnya sendiri.
"""
from __future__ import annotations

import io

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.utils import range_boundaries


class XlError(Exception):
    """Hasil error Excel (#DIV/0!, #VALUE!) - bisa ditangkap IFERROR."""


class Unsupported(Exception):
    pass


PREC = [("=", "<>", "<", ">", "<=", ">="), ("&",), ("+", "-"), ("*", "/"), ("^",)]


def _n(v) -> float:
    if v is None:
        return 0
    if isinstance(v, (int, float)):
        return v
    try:
        return float(v)
    except (TypeError, ValueError) as e:
        raise XlError from e


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v).upper()
    return f"{v:.15g}" if isinstance(v, float) else str(v)


def _binary(op, a, b):
    if op == "&":
        return _s(a) + _s(b)
    if op in PREC[0]:
        a = ("" if isinstance(b, str) else 0) if a is None else a
        b = ("" if isinstance(a, str) else 0) if b is None else b
        ka, kb = ((isinstance(x, bool), isinstance(x, str), x.lower() if isinstance(x, str) else x) for x in (a, b))
        return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]
    a, b = _n(a), _n(b)
    if op == "/":
        if b == 0:
            raise XlError
        return a / b
    return {"+": lambda: a + b, "-": lambda: a - b, "*": lambda: a * b, "^": lambda: a ** b}[op]()


class Book:
    def __init__(self, data: bytes):
        self.wb = openpyxl.load_workbook(io.BytesIO(data))
        self.memo = {}

    def cell(self, sheet, col, row):
        key = (sheet, col, row)
        if key not in self.memo:
            self.memo[key] = Unsupported()  # penjaga rumus melingkar
            c = self.wb[sheet].cell(row, col)
            try:
                if c.data_type != "f":
                    v = XlError() if c.data_type == "e" else c.value
                elif isinstance(c.value, str):
                    v = _Parser(self, sheet, c.value).run()
                    v = 0 if v is None else v
                else:
                    v = Unsupported()
            except (XlError, Unsupported) as e:
                v = e
            except Exception:  # noqa: BLE001 - rumus aneh: biarkan Excel yang menghitung
                v = Unsupported()
            self.memo[key] = v
        v = self.memo[key]
        if isinstance(v, Exception):
            raise v
        return v

    def results(self) -> dict:
        """sheet -> {sel: hasil} untuk semua rumus yang berhasil dihitung."""
        out = {}
        for ws in self.wb.worksheets:
            for c in [c for row in ws.iter_rows() for c in row if c.data_type == "f"]:
                try:
                    out.setdefault(ws.title, {})[c.coordinate] = self.cell(ws.title, c.column, c.row)
                except (XlError, Unsupported):
                    pass
        return out


class _Parser:
    """Rumus -> fungsi tanpa argumen (malas), sehingga IF/IFERROR hanya menghitung cabang yang dipakai."""

    def __init__(self, book, sheet, formula):
        self.book, self.sheet = book, sheet
        self.t = [t for t in Tokenizer(formula).items if t.type != "WHITE-SPACE"]
        self.i = 0

    def run(self):
        f = self.expr(0)
        if self.i != len(self.t):
            raise Unsupported
        return f()

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else None

    def expr(self, level):
        if level == len(PREC):
            return self.unary()
        left = self.expr(level + 1)
        while (t := self.peek()) and t.type == "OPERATOR-INFIX" and t.value in PREC[level]:
            self.i += 1
            left = (lambda op, a, b: lambda: _binary(op, a(), b()))(t.value, left, self.expr(level + 1))
        return left

    def unary(self):
        t = self.peek()
        if t is None:
            raise Unsupported
        self.i += 1
        if t.type == "OPERATOR-PREFIX":
            f = self.unary()
            return (lambda: -_n(f())) if t.value == "-" else f
        if t.type == "PAREN" and t.subtype == "OPEN":
            f = self.expr(0)
            self.i += 1
        elif t.type == "FUNC" and t.subtype == "OPEN":
            f = self.func(t.value[:-1].upper())
        elif t.type == "OPERAND":
            f = self.operand(t)
        else:
            raise Unsupported
        while (p := self.peek()) and p.type == "OPERATOR-POSTFIX":
            self.i += 1
            f = (lambda g: lambda: _n(g()) / 100)(f)
        return f

    def operand(self, t):
        if t.subtype == "NUMBER":
            v = float(t.value) if any(x in t.value for x in ".eE") else int(t.value)
            return lambda: v
        if t.subtype == "TEXT":
            s = t.value[1:-1].replace('""', '"')
            return lambda: s
        if t.subtype == "LOGICAL":
            return lambda: t.value.upper() == "TRUE"
        if t.subtype != "RANGE":
            raise Unsupported
        sheet, _, ref = t.value.rpartition("!")
        sheet = sheet.strip("'").replace("''", "'") or self.sheet
        c1, r1, c2, r2 = range_boundaries(ref)
        if None in (c1, r1, c2, r2) or sheet not in self.book.wb.sheetnames:
            raise Unsupported

        def get():
            if (c1, r1) != (c2, r2):
                raise Unsupported
            return self.book.cell(sheet, c1, r1)
        get.cells = lambda: [self.book.cell(sheet, c, r) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        return get

    def func(self, name):
        args = []
        while (t := self.peek()) and not (t.type == "FUNC" and t.subtype == "CLOSE"):
            if t.type == "SEP":
                self.i += 1
                continue
            args.append(self.expr(0))
        self.i += 1

        def nums():
            out = []
            for a in args:
                if hasattr(a, "cells"):  # teks & sel kosong di dalam range diabaikan, seperti Excel
                    out += [v for v in a.cells() if isinstance(v, (int, float)) and not isinstance(v, bool)]
                else:
                    out.append(_n(a()))
            return out

        def average():
            v = nums()
            if not v:
                raise XlError
            return sum(v) / len(v)

        def iferror():
            try:
                return args[0]()
            except XlError:
                return args[1]()
        table = {"SUM": lambda: sum(nums()), "AVERAGE": average, "IFERROR": iferror,
                 "IF": lambda: args[1]() if _n(args[0]()) else (args[2]() if len(args) > 2 else False),
                 "OR": lambda: any([_n(a()) for a in args]), "AND": lambda: all([_n(a()) for a in args])}
        if name not in table:
            raise Unsupported
        return table[name]
