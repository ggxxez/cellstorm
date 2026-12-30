"""Excel formula text -> syntax tree.

References are stored relative to the cell that holds the formula, as Excel's R1C1 notation does. A formula
filled down a column therefore parses once and gives the same tree in every row.

Nodes are plain tuples:
    ("num", 1.5)  ("str", "a")  ("bool", True)  ("err", "#N/A")  ("missing",)
    ("ref", sheet, row, col)               row and col are Axis pairs (is_absolute, value)
    ("range", sheet, row1, col1, row2, col2)
    ("name", "growth")  ("external",)      the second is a reference to another workbook
    ("neg", x)  ("pos", x)  ("pct", x)  ("paren", x)
    ("bin", "+", a, b)  ("call", "SUM", (args...))
"""
from __future__ import annotations

import re

MAX_ROW, MAX_COL = 1_048_576, 16_384


class Unsupported(Exception):
    """The workbook uses something this compiler does not reproduce. Refusing beats guessing."""


ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")

_SHEET = r"(?:(?:'(?:[^']|'')+'|[^\W\d][\w.]*|\[\d+\][\w.]*)!)"
_CELL = r"\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}"
_TOKEN = re.compile(
    rf"""(?P<space>\s+)
    |(?P<str>"(?:[^"]|"")*")
    |(?P<err>\#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A))
    |(?P<sheet>{_SHEET})?(?:
        (?P<range>{_CELL}:{_CELL}(?![\w(.]))
       |(?P<cell>{_CELL}(?![\w(.!:]))
       |(?P<cols>\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}(?![\w(.]))
       |(?P<rows>\$?[1-9]\d*:\$?[1-9]\d*(?![\w(.]))
       |(?P<referr>\#REF!))
    |(?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
    |(?P<func>[^\W\d][\w.]*)\(
    |(?P<name>[^\W\d][\w.\\?]*(?![\w!(\[]))
    |(?P<op><=|>=|<>|[-+*/^&=<>(),%])""",
    re.X,
)
_CELL_PARTS = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
_LEVEL = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


def column_number(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def column_letters(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _axis(dollar: str, value: int, home: int) -> tuple[bool, int]:
    return (True, value) if dollar else (False, value - home)


def _cell(text: str, row: int, col: int):
    dc, letters, dr, digits = _CELL_PARTS.fullmatch(text).groups()
    return _axis(dr, int(digits), row), _axis(dc, column_number(letters), col)


class _Parser:
    def __init__(self, text: str, row: int, col: int):
        self.tokens, self.i, at = [], 0, 0
        while at < len(text):
            m = _TOKEN.match(text, at)
            if not m or m.end() == at:
                raise Unsupported(f"syntax near {text[at:at + 20]!r}")
            at = m.end()
            sheet = m["sheet"]
            kind = m.lastgroup if m.lastgroup != "sheet" else None
            body = m[kind]
            if kind == "space":
                # A space between two references is Excel's intersection operator.
                if self.tokens and self.tokens[-1][0] in ("ref", "name") and re.match(r"[\w$'(]", text[at:at + 1] or " "):
                    raise Unsupported("range intersection")
                continue
            if sheet is not None:
                if "[" in sheet:
                    self.tokens.append(("ref", ("external",)))
                    continue
                sheet = sheet[:-1]
                if sheet.startswith("'"):
                    sheet = sheet[1:-1].replace("''", "'")
                    if ":" in sheet:
                        raise Unsupported("reference across several sheets")
                sheet = sheet.casefold()
            if kind == "cell":
                self.tokens.append(("ref", ("ref", sheet, *_cell(body, row, col))))
            elif kind == "range":
                a, b = body.split(":")
                self.tokens.append(("ref", ("range", sheet, *_cell(a, row, col), *_cell(b, row, col))))
            elif kind == "cols":
                a, b = (_axis("$" if p[0] == "$" else "", column_number(p.strip("$")), col) for p in body.split(":"))
                self.tokens.append(("ref", ("range", sheet, (True, 1), a, (True, MAX_ROW), b)))
            elif kind == "rows":
                a, b = (_axis("$" if p[0] == "$" else "", int(p.strip("$")), row) for p in body.split(":"))
                self.tokens.append(("ref", ("range", sheet, a, (True, 1), b, (True, MAX_COL))))
            elif kind == "referr":
                self.tokens.append(("err", "#REF!"))
            else:
                self.tokens.append((kind, body))

    def peek(self):
        return self.tokens[self.i] if self.i < len(self.tokens) else ("end", "")

    def take(self):
        t = self.peek()
        self.i += 1
        return t

    def parse(self):
        node = self.expression(0)
        if self.peek()[0] != "end":
            raise Unsupported(f"syntax near {self.peek()[1]!r}")
        return node

    def expression(self, above: int):
        left = self.prefix()
        while self.peek()[0] == "op" and _LEVEL.get(self.peek()[1], 0) > above:
            op = self.take()[1]
            left = ("bin", op, left, self.expression(_LEVEL[op]))  # all binary operators group to the left
        return left

    def prefix(self):
        # Unlike most languages, Excel's unary minus binds tighter than ^, so -2^2 is 4.
        if self.peek() == ("op", "-"):
            self.take()
            return ("neg", self.prefix())
        if self.peek() == ("op", "+"):
            self.take()
            return ("pos", self.prefix())
        node = self.primary()
        while self.peek() == ("op", "%"):
            self.take()
            node = ("pct", node)
        return node

    def primary(self):
        kind, body = self.take()
        if kind == "num":
            return ("num", float(body))
        if kind == "ref":
            return body
        if kind == "str":
            return ("str", body[1:-1].replace('""', '"'))
        if kind == "err":
            return ("err", body)
        if kind == "name":
            up = body.upper()
            return ("bool", up == "TRUE") if up in ("TRUE", "FALSE") else ("name", body.casefold())
        if kind == "func":
            return ("call", body.upper().removeprefix("_XLFN.").removeprefix("_XLWS."), tuple(self.arguments()))
        if (kind, body) == ("op", "("):
            node = self.expression(0)
            if self.take() != ("op", ")"):
                raise Unsupported("a union of ranges or a missing bracket")
            return ("paren", node)
        raise Unsupported(f"syntax near {body!r}" if body else "a formula that ends early")

    def arguments(self):
        if self.peek() == ("op", ")"):
            self.take()
            return
        while True:
            if self.peek() in (("op", ","), ("op", ")")):
                yield ("missing",)
            else:
                yield self.expression(0)
            end = self.take()
            if end == ("op", ")"):
                return
            if end != ("op", ","):
                raise Unsupported(f"syntax near {end[1]!r}")


def parse(text: str, row: int, col: int):
    """Parse a formula (without its leading =) that sits at the given 1-based row and column."""
    try:
        return _Parser(text, row, col).parse()
    except RecursionError:
        raise Unsupported("very deep nesting") from None


def walk(node):
    """Every node of the tree, parents first."""
    stack = [node]
    while stack:
        n = stack.pop()
        yield n
        if n[0] == "call":
            stack.extend(reversed(n[2]))
        elif n[0] == "bin":
            stack += [n[3], n[2]]
        elif n[0] in ("neg", "pos", "pct", "paren"):
            stack.append(n[1])
