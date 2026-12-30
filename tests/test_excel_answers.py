"""Excel's own answers to 14,942 formulas. Every number a formula reads is a changing input, so nothing is precomputed."""
import collections
import gzip
import pathlib
import re

import numpy as np
import pytest

from cellstorm.compiler import Graph
from cellstorm.engine import Native, decode
from cellstorm.formula import Unsupported, column_number, parse
from cellstorm.reader import Cell, ExcelError, Sheet, Workbook

DATA = pathlib.Path(__file__).parent / "data" / "excel_answers.tsv.gz"
ROWS = [line.split("\t") for line in gzip.decompress(DATA.read_bytes()).decode().split("\n")[:-1]]
SIZE = 500


def at(a):
    letters, digits = re.fullmatch(r"([A-Z]+)(\d+)", a).groups()
    return int(digits), column_number(letters)


def on_sheet(tree, prefix):
    """The same formula with its references moved to sheets of its own."""
    kind = tree[0]
    if kind in ("ref", "range"):
        return kind, f"{prefix}{tree[1] or 's'}", *tree[2:]
    if kind == "call":
        return kind, tree[1], tuple(on_sheet(x, prefix) for x in tree[2])
    if kind in ("neg", "pos", "pct", "paren"):
        return kind, on_sheet(tree[1], prefix)
    if kind != "bin":
        return tree
    spine = []  # one row adds up a thousand cells, which nests a thousand deep on the left
    while tree[0] == "bin":
        spine.append(tree)
        tree = tree[2]
    out = on_sheet(tree, prefix)
    for _, op, _, right in reversed(spine):
        out = "bin", op, out, on_sheet(right, prefix)
    return out


VALUE = {"n": float, "b": lambda v: v == "TRUE", "s": str, "e": ExcelError}


@pytest.mark.parametrize("start", range(0, len(ROWS), SIZE))
def test_same_answer_as_excel(start):
    book, inputs, outputs, wanted = Workbook(), [], [], []
    for i, (name, home, formula, given, answer) in enumerate(ROWS[start:start + SIZE]):
        prefix = f"{i}|"
        row, col = at(name.rpartition("@")[2])

        def sheet(title, prefix=prefix):
            return book.sheets.setdefault(prefix + title.casefold(), Sheet(title))
        try:
            cell = Cell(None, on_sheet(parse(formula, row, col), prefix))
        except Unsupported as e:
            cell = Cell(None, ("err", "#VALUE!"), str(e))
        for part in given.split("\x1f") if given else []:
            title, address, kind, value = re.fullmatch(r"'?(.*?)'?!([A-Z]+\d+)=(\w):(.*)", part, re.DOTALL).groups()
            r, c = at(address)
            s = sheet(title)
            s.cells[r, c], s.rows, s.cols = Cell(VALUE[kind](value)), max(s.rows, r), max(s.cols, c)
            if kind == "n":
                inputs.append((prefix + title.casefold(), r, c))
        s = sheet(home)
        s.cells[row, col], s.rows, s.cols = cell, max(s.rows, row), max(s.cols, col)
        outputs.append((prefix + home.casefold(), row, col))
        wanted.append(float(answer[2:]) if answer[0] == "n" else answer == "b:TRUE")
    inputs = list(dict.fromkeys(inputs))
    native = Native(Graph(book, inputs), outputs)
    raw = native(np.array([[book.sheets[s].cells[r, c].value] for s, r, c in inputs]), 1)
    score = collections.Counter()
    for key, line, want, row in zip(outputs, raw, wanted, ROWS[start:]):
        if key in native.plan.refused:
            score["refused"] += 1
            continue
        got = decode(line, native.code.meta[key], native.code.table)[0]
        if got == "#UNSUPPORTED!":
            score["refused"] += 1
            continue
        assert type(got) is type(want), (row, got)
        # Excel's PMT cannot be reproduced to the last bit by any known rule; everything else must be exact.
        assert got == want or "PMT" in row[2] and abs(got - want) < 1e-13 * abs(want), (row, got)
        score["right"] += 1
    print(dict(score))
    assert score["right"] >= 0.6 * sum(score.values()), score
