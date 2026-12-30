"""Shake a workbook's inputs and report where its answers break, jump or do not react.

Each finding names one input value that anyone can type into Excel to see the problem.
"""
from __future__ import annotations

import math
import time
from dataclasses import dataclass

import numpy as np

from .compiler import Graph
from .engine import Model, Native, decode, verify
from .formula import Unsupported, walk
from .runtime import CODES, ERROR_BITS, REFUSED

POINTS = 2048
JOINT = 65_536


@dataclass
class Finding:
    kind: str  # error, jump, flip, overwritten, unused
    cell: str  # the output, or the suspicious cell
    text: str
    witness: dict  # input address -> value; the other inputs keep the value in the file
    before: object = None
    after: object = None
    size: float = 0.0  # of a jump, relative
    distance: float = 0.0  # from the value in the file, relative


def constants(book):
    """Cells that hold a plain number."""
    return [(s, r, c) for s, sheet in book.sheets.items() for (r, c), x in sheet.cells.items()
            if x.formula is None and type(x.value) is float]


def caption(book, key) -> str:
    """The text that names a cell: the nearest filled cell to its left, if that is a text."""
    sheet, row, col = key
    cells = book.sheets[sheet].cells
    for c in range(col - 1, max(0, col - 6), -1):
        cell = cells.get((row, c))
        if cell and cell.value not in (None, ""):
            is_name = cell.formula is None and isinstance(cell.value, str) and any(ch.isalpha() for ch in cell.value)
            return " ".join(cell.value.split())[:60] if is_name else ""
    return ""


def formulas(book):
    return [(s, r, c) for s, sheet in book.sheets.items() for (r, c), x in sheet.cells.items() if x.formula is not None]


def reads(book):
    """For each formula, the cells it reads; formulas that cannot be followed are left out."""
    graph, out = Graph(book, []), {}
    for key in formulas(book):
        cell = graph.cell(key)
        if cell.problem is None:
            try:
                out[key] = set(graph.reads(cell.formula, key))
            except Unsupported:
                pass
    return out


def results(book, uses):
    """Formulas whose result no other formula reads, and the named formulas on the same sheets."""
    read = set().union(*uses.values()) if uses else set()
    last = {k for k in uses if k not in read}
    sheets = {k[0] for k in last}
    return [k for k in uses if k in last or k[0] in sheets and caption(book, k)]


def upstream(uses, outputs):
    seen, stack = set(), list(outputs)
    while stack:
        for d in uses.get(stack.pop(), ()):
            if d not in seen:
                seen.add(d)
                stack.append(d)
    return seen


def compile_what_works(book, inputs, outputs):
    """A Model of the outputs that can be compiled, and the reasons for the others."""
    report = verify(book, inputs, outputs)
    wrong = {k for k, *_ in report.differ}
    plan = Graph(book, inputs).plan(outputs)
    report.refused = {**plan.refused, **report.refused}
    bad = {k for k in outputs if k in report.refused or k in wrong or upstream(plan.uses, [k]) & wrong}
    kept = [k for k in outputs if k not in bad]
    if not kept:
        raise Unsupported(next((why for _, why in report.refused.values()), "no output matches the values in the file"))
    model = Model(book, inputs, kept, check=False)
    model.checked, model.unchecked = report.agree, report.unsaved
    return model, report


def sweep(value: float, spread: float) -> np.ndarray:
    """Values around the one in the file, in order. Small whole numbers, such as years, stay whole."""
    if value == int(value) and abs(value) < 1000:
        reach = max(3, int(abs(value) * spread))
        return np.arange(value - reach if value > reach or value < 0 else 0.0, value + reach + 1)
    low, high = sorted((value * (1 - spread), value * (1 + spread)))
    # People type round numbers, and some trouble (a division by exactly zero) sits on one.
    unit = 10.0 ** (math.floor(math.log10(high - low)) - 2)
    round_numbers = np.round(np.arange(math.ceil(low / unit), math.floor(high / unit) + 1) * unit, 15)
    return np.unique(np.concatenate([np.linspace(low, high, POINTS), round_numbers, [value]]))


class Hunter:
    def __init__(self, model: Model, spread: float = 0.5, seed: int = 0):
        self.m, self.spread, self.random = model, spread, np.random.default_rng(seed)
        self.native: Native = model.native
        self.base = model.base
        self.home = self.at({})
        self.scenarios = self.shaken = 0

    def at(self, changes: dict) -> np.ndarray:
        columns = self.base[:, None].copy()
        for i, x in changes.items():
            columns[i] = x
        return self.native(columns, 1)[:, 0]

    def along(self, i: int, xs: np.ndarray) -> np.ndarray:
        columns = np.repeat(self.base[:, None], len(xs), axis=1)
        columns[i] = xs
        self.scenarios += len(xs)
        return self.native(columns, 1)

    def show(self, j: int, value) -> object:
        meta = self.native.code.meta[self.m.outputs[j]]
        return decode(np.array([value]), meta, self.native.code.table)[0]

    def broken(self, raw: np.ndarray) -> np.ndarray:
        """Where a value is an Excel error."""
        bits = np.ascontiguousarray(raw).view(np.uint64)
        is_error = bits & np.uint64(0x7FFE << 48) == np.uint64(0x7FF8 << 48)
        return (raw != raw) & is_error & ~self.refused(raw)

    def refused(self, raw: np.ndarray) -> np.ndarray:
        """Where the compiler met a case it does not reproduce. That is its limit, not the workbook's fault."""
        return np.ascontiguousarray(raw).view(np.uint64) == np.uint64(ERROR_BITS | CODES[REFUSED])

    def name(self, key) -> str:
        """Address and caption."""
        text = caption(self.m.book, key)
        return f"{self.m.name(key)} ({text})" if text else self.m.name(key)

    def closest(self, i, good: float, bad: float, differs):
        """Narrow [good, bad] to neighbouring numbers (or whole numbers) across which `differs` changes."""
        whole = self.base[i] == int(self.base[i]) and abs(self.base[i]) < 1000
        for _ in range(12):
            xs = np.linspace(good, bad, 65)
            if whole:
                xs = np.unique(np.round(xs))
                xs = xs if bad > good else xs[::-1]
            flags = differs(self.along(i, xs))
            hits = np.flatnonzero(flags)
            if not len(hits) or hits[0] == 0:
                break
            good, bad = xs[hits[0] - 1], xs[hits[0]]
            if whole or abs(bad - good) <= 4 * np.spacing(max(abs(good), abs(bad))):
                break
        return float(good), float(bad)

    def tidy(self, i, good: float, bad: float, differs) -> float:
        """The shortest decimal just past the edge that still shows the change."""
        away = math.ceil if bad > good else math.floor
        for digits in range(2, 17):
            unit = 10.0 ** (math.floor(math.log10(abs(bad))) + 1 - digits) if bad else 1.0
            x = float(f"{away(bad / unit) * unit:.{digits}g}")
            if abs(x - bad) <= abs(bad) * 0.01 and differs(self.along(i, np.array([x])))[0]:
                return x
        return bad

    # --- one input at a time ---------------------------------------------------------------------------------------

    def one_by_one(self, seconds: float):
        found, moved, end = [], np.zeros(len(self.base), bool), time.monotonic() + seconds
        ok = ~self.broken(self.home)
        for i, value in enumerate(self.base):
            if time.monotonic() > end:
                moved[i:] = True
                break
            self.shaken += 1
            if value == 0:
                moved[i] = True  # there is no natural scale to shake it by
                continue
            xs = sweep(value, self.spread)
            ys = self.along(i, xs)
            here = int(np.searchsorted(xs, value))
            same = (ys == ys[:, [here]]) | (ys != ys) & (ys[:, [here]] != ys[:, [here]])
            moved[i] = not same.all()
            broken = self.broken(ys)
            found += self._errors(i, xs, broken, ok, here)
            found += self._jumps(i, xs, ys, broken, here)
        return found, moved

    def _errors(self, i, xs, broken, ok, here):
        groups = {}
        for j in np.flatnonzero(ok & broken.any(axis=1)):
            hits = np.flatnonzero(broken[j])
            near = hits[np.argmin(np.abs(hits - here))]
            groups.setdefault(int(near), []).append(int(j))
        out = []
        for near, js in groups.items():
            j = js[-1]

            def differs(raw, j=j):
                return self.broken(raw[j])
            step = 1 if near > here else -1
            good, bad = self.closest(i, xs[near - step], xs[near], differs)
            x = self.tidy(i, good, bad, differs)
            after = self.at({i: x})[j]
            out.append(self._finding("error", i, j, x, after, others=len(js) - 1))
        return out

    def _jumps(self, i, xs, ys, broken, here):
        out = {}
        whole = self.base[i] == int(self.base[i]) and abs(self.base[i]) < 1000
        for j in range(len(ys)):
            y = ys[j]
            if broken[j].any() or self.refused(y).any() or len(xs) < 8:
                continue
            numeric = (y == y).all()
            if not numeric or len(np.unique(y)) <= 3:
                key = np.ascontiguousarray(y).view(np.uint64)
                change = np.flatnonzero(key[1:] != key[:-1])
                kind = "flip"
            elif whole:
                continue  # a step of a whole number moves everything
            else:
                d = np.abs(np.diff(y))
                usual = np.median(d)
                big = d > 25 * usual + 1e-9 * np.abs(y).max()
                big &= d > 0.002 * np.abs(y).max()
                change, kind = np.flatnonzero(big), "jump"
                if len(change) > 8:
                    continue  # a staircase, such as a count of months
            if not len(change):
                continue
            at = change[np.argmin(np.abs(change + 0.5 - here))] if kind == "flip" else change[np.argmax(np.abs(np.diff(y))[change])]
            a, b = (at, at + 1) if at >= here else (at + 1, at)
            ya, yb = y[a], y[b]
            if kind == "flip":
                def differs(raw, j=j, ya=ya):
                    v = np.ascontiguousarray(raw[j]).view(np.uint64)
                    return v != np.array([ya]).view(np.uint64)[0]
            else:
                def differs(raw, j=j, ya=ya, yb=yb):
                    return np.abs(raw[j] - yb) < np.abs(raw[j] - ya)
            good, bad = self.closest(i, xs[a], xs[b], differs)
            before, after = self.at({i: good})[j], self.at({i: bad})[j]
            if kind == "jump" and not abs(after - before) > 0.5 * abs(yb - ya):
                continue  # steep, but continuous
            x = bad if whole else self.tidy(i, good, bad, differs)
            size = abs(after - before) / max(abs(before), abs(after)) if kind == "jump" else 0.0
            f = self._finding(kind, i, j, x, after, good=good, edge=bad, before=before, size=size)
            mark = (kind, float(f"{x:.6g}"))
            if mark not in out or out[mark].size < size or kind == "flip":
                out[mark] = f
        return list(out.values())

    def _finding(self, kind, i, j, x, after, others=0, good=None, edge=None, before=None, size=0.0):
        name, cell = self.name(self.m.inputs[i]), self.name(self.m.outputs[j])
        was = self.show(j, self.home[j] if before is None else before)
        now = self.show(j, after)
        if kind == "error":
            more = f" (and {others} more cell{'s' if others > 1 else ''})" if others else ""
            text = f"{name} = {number(x, True)}{self.distance(i, x)} gives {now} in {cell}{more}"
        elif kind == "flip":
            text = f"{name} = {number(x, True)}{self.distance(i, x)} turns {cell} from {number(was)} to {number(now)}"
        else:
            edge = min(good, edge, key=lambda v: len(repr(v)))  # neighbouring numbers; one of them is usually round
            text = f"{cell} jumps from {number(was)} to {number(now)} when {name} passes {number(edge, True)}"
        far = abs(x / self.base[i] - 1)
        return Finding(kind, self.m.name(self.m.outputs[j]), text, {self.m.name(self.m.inputs[i]): x}, was, now, size, far)

    def distance(self, i, x) -> str:
        return f" ({x / self.base[i] - 1:+.0%} from {number(self.base[i], True)})"

    # --- everything at once ----------------------------------------------------------------------------------------

    def together(self, already: set):
        """Errors that need more than one input to move, each cut down to the fewest inputs that still cause it."""
        n = min(JOINT, max(512, 200_000_000 // (8 * (len(self.base) + len(self.home)))))
        columns = np.repeat(self.base[:, None], n, axis=1)
        for i, value in enumerate(self.base):
            if value:
                xs = sweep(value, self.spread)
                columns[i] = self.random.choice(xs, n) if len(xs) < 1000 else self.random.uniform(xs[0], xs[-1], n)
        self.scenarios += n
        raw = self.native(columns, 4)
        out = []
        for j in np.flatnonzero(~self.broken(self.home)):
            hits = np.flatnonzero(self.broken(raw[j]))
            if not len(hits) or self.m.name(self.m.outputs[j]) in already:
                continue
            changes = {i: columns[i, hits[0]] for i in range(len(self.base)) if columns[i, hits[0]] != self.base[i]}
            for i in list(changes):
                fewer = {k: v for k, v in changes.items() if k != i}
                if self.broken(self.at(fewer))[j]:
                    changes = fewer
            cell, now = self.m.name(self.m.outputs[j]), self.show(j, self.at(changes)[j])
            witness = {self.m.name(self.m.inputs[i]): float(x) for i, x in changes.items()}
            where = " and ".join(f"{self.name(self.m.inputs[i])} = {number(x, True)}" for i, x in changes.items())
            out.append(Finding("error", cell, f"{where} gives {now} in {self.name(self.m.outputs[j])}", witness, self.show(j, self.home[j]), now, distance=9.0))
            already.add(cell)
        return out


def number(x, exact=False) -> str:
    if isinstance(x, (bool, np.bool_)):
        return str(bool(x)).upper()
    if isinstance(x, str):
        return x if x.startswith("#") else f'"{x}"'
    return f"{x:,.2f}".removesuffix(".00") if abs(x) >= 1000 and not exact else f"{x:,.10g}"


def overwritten(book):
    """A number typed over a formula: its neighbours on both sides all hold one and the same formula."""
    out = []
    for s, sheet in book.sheets.items():
        for (r, c), cell in sheet.cells.items():
            if cell.formula is not None or type(cell.value) is not float:
                continue
            for dr, dc in ((1, 0), (0, 1)):
                near = [sheet.cells.get((r + k * dr, c + k * dc)) for k in (-2, -1, 1, 2)]
                trees = [x.formula if x and not x.problem else None for x in near]
                if trees[1] is not None and trees[1] == trees[2] and trees.count(trees[1]) >= 3 and _reads_cells(trees[1]):
                    out.append((s, r, c))
                    break
    return out


def _reads_cells(tree):
    return any(n[0] in ("ref", "range") for n in walk(tree))


def unused(book, uses):
    """A labelled number that no formula reads, on a sheet where most labelled numbers are read."""
    read = set().union(*uses.values()) if uses else set()
    out = []
    for s, sheet in book.sheets.items():
        named = [(s, r, c) for (r, c), x in sheet.cells.items() if x.formula is None and type(x.value) is float and caption(book, (s, r, c))]
        idle = [k for k in named if k not in read]
        if len(named) >= 4 and len(idle) <= len(named) / 4:
            out += idle
    return out


def hunt(book, inputs=None, outputs=None, spread=0.5, seed=0, seconds=30.0):
    """Look for trouble. Returns the findings, worst first, and the Hunter that ran them."""
    uses = reads(book)
    outputs = outputs or results(book, uses)
    feeding = upstream(uses, outputs)
    typed = set(overwritten(book))
    if not inputs:
        inputs = [k for k in constants(book) if k in feeding and k not in typed]
        inputs = [k for k in inputs if caption(book, k)] or inputs  # a number without a name is rarely meant to be changed
    if not inputs or not outputs:
        raise Unsupported("no numbers that feed a formula")
    model, report = compile_what_works(book, inputs, outputs)
    hunter = Hunter(model, spread, seed)
    found, moved = hunter.one_by_one(seconds)
    found += hunter.together({f.cell for f in found if f.kind == "error"})
    for key in sorted(typed):
        found.append(Finding("overwritten", model.name(key), f"{model.name(key)} is the typed number {number(book.sheets[key[0]].cells[key[1:]].value)} "
                             "in the middle of a run of identical formulas", {}))
    for key in unused(book, uses):
        found.append(Finding("unused", model.name(key), f"{hunter.name(key)} looks like an input, but no formula reads it", {}))
    whole = not report.refused and not report.differ
    if whole:
        for i in np.flatnonzero(~moved):
            found.append(Finding("unused", model.name(model.inputs[i]), f"{hunter.name(model.inputs[i])} feeds the results, but changing it alone changes none of them", {}))
    rank = {"error": 0, "overwritten": 1, "jump": 2, "flip": 3, "unused": 4}
    found.sort(key=lambda f: (rank[f.kind], f.distance if f.kind != "jump" else -f.size))
    return found, hunter, report
