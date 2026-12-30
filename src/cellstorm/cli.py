"""Command line: cellstorm check | hunt | run."""
from __future__ import annotations

import argparse
import collections
import contextlib
import csv
import re
import sys
import time

import numpy as np

from .compiler import label
from .engine import Mismatch, Model, find, verify
from .formula import Unsupported, column_letters, column_number
from .hunt import constants, formulas, hunt
from .reader import read


def spread_out(addresses):
    """Sheet!A1:A3 -> Sheet!A1, Sheet!A2, Sheet!A3."""
    for a in addresses:
        sheet, bang, area = a.rpartition("!")
        m = re.fullmatch(r"\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?", area)
        if not bang or not m:
            raise ValueError(f"{a!r} is not a cell or range; write it as Sheet!A1 or Sheet!A1:B9")
        c1, r1 = column_number(m[1]), int(m[2])
        c2, r2 = (column_number(m[3]), int(m[4])) if m[3] else (c1, r1)
        yield from (f"{sheet}!{column_letters(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1))


def check(args):
    book = read(args.workbook)
    if book.problem:
        raise Unsupported(book.problem)
    start = time.perf_counter()
    cells = formulas(book)
    report = verify(book, constants(book), cells, everything=True)
    print(f"{len(cells):,} formulas, last saved by {book.application or 'an unknown program'}")
    print(f"{report.agree:,} recomputed and equal to the saved value ({time.perf_counter() - start:.1f} s)")
    if report.unsaved:
        print(f"{report.unsaved:,} recomputed, but the file holds no value to compare with")
    if report.differ:
        print(f"{len(report.differ):,} different:")
        for key, ours, saved in report.differ[:10]:
            print(f"  {label(book, key)}: compiled {ours!r}, saved {saved!r}")
    if report.refused:
        print(f"{len(report.refused):,} not compiled:")
        for why, n in collections.Counter(why for _, why in report.refused.values()).most_common(10):
            print(f"  {n:,} because of {why}")
    return 1 if report.differ else 0


def search(args):
    book = read(args.workbook)
    if book.problem:
        raise Unsupported(book.problem)
    start = time.perf_counter()
    inputs = [find(book, a) for a in spread_out(args.input)]
    outputs = [find(book, a) for a in spread_out(args.output)]
    found, hunter, report = hunt(book, inputs, outputs, args.spread / 100, seconds=args.seconds)
    m = hunter.m
    shaken = len(m.inputs) if hunter.shaken == len(m.inputs) else f"the first {hunter.shaken} of {len(m.inputs)}"
    print(f"{hunter.scenarios:,} scenarios over {shaken} inputs and {len(m.outputs)} outputs in {time.perf_counter() - start:.1f} s")
    print(f"{m.checked:,} cells match the values saved in the file" + (f", {m.unchecked:,} have no saved value" if m.unchecked else "") + "\n")
    if report.differ:
        print(f"Left out: outputs that depend on {len(report.differ):,} cells whose saved value differs from ours, such as {m.name(report.differ[0][0])}\n")
    if report.refused:
        why = collections.Counter(why for _, why in report.refused.values()).most_common(1)[0][0]
        print(f"Left out: {len(report.refused):,} formulas, mostly because of {why}\n")
    titles = {"error": "Breaks", "overwritten": "Typed over a formula", "jump": "Jumps", "flip": "Tipping points", "unused": "Does nothing"}
    for kind, title in titles.items():
        of_kind = [f for f in found if f.kind == kind]
        if of_kind:
            print(title)
            for f in of_kind[:args.limit]:
                print(f"  {f.text}")
            if len(of_kind) > args.limit:
                print(f"  and {len(of_kind) - args.limit} more (--limit)")
            print()
    if not found:
        print("Nothing found")
    return 0


def run(args):
    with open(args.scenarios, newline="", encoding="utf-8-sig") as f:
        header = next(csv.reader(f))
        table = np.loadtxt(f, delimiter=",", ndmin=2)
    outputs = list(spread_out(args.output))
    start = time.perf_counter()
    model = Model(args.workbook, header, outputs)
    ready = time.perf_counter()
    results = model.run(table.T.copy())
    done = time.perf_counter()
    with open(args.to, "w", newline="", encoding="utf-8") if args.to else contextlib.nullcontext(sys.stdout) as f:
        out = csv.writer(f)
        out.writerow(outputs)
        out.writerows(zip(*(results.shown(o) for o in outputs)))
    print(f"{model.checked:,} cells match the saved values; compiled in {ready - start:.1f} s, "
          f"{len(table):,} scenarios in {done - ready:.2f} s", file=sys.stderr)
    if model.frozen:
        print(f"Kept at their saved value: {', '.join(model.frozen[:5])}", file=sys.stderr)
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cellstorm", description="Compile an Excel workbook to native code and run it a million times.")
    sub = p.add_subparsers(required=True)
    c = sub.add_parser("check", help="recompute every formula and compare with the values Excel saved")
    c.set_defaults(do=check)
    h = sub.add_parser("hunt", help="find inputs that break the workbook or make its answers jump")
    h.set_defaults(do=search)
    h.add_argument("--input", action="append", default=[], metavar="CELLS", help="cells to shake, such as Inputs!B1:B9 (default: every number that feeds the outputs)")
    h.add_argument("--output", action="append", default=[], metavar="CELLS",
                   help="cells to watch (default: every formula that no other formula reads, and the named ones beside them)")
    h.add_argument("--spread", type=float, default=50, metavar="PERCENT", help="how far to move each input (default 50)")
    h.add_argument("--seconds", type=float, default=30, help="stop shaking further inputs after this long (default 30)")
    h.add_argument("--limit", type=int, default=10, help="findings to print of each kind (default 10)")
    r = sub.add_parser("run", help="compute a CSV of scenarios")
    r.set_defaults(do=run)
    r.add_argument("--scenarios", required=True, metavar="CSV", help="first line: input cells such as Inputs!B3; then one scenario per line")
    r.add_argument("--output", action="append", required=True, metavar="CELLS")
    r.add_argument("--to", metavar="CSV", help="where to write the results (default: standard output)")
    for s in (c, h, r):
        s.add_argument("workbook")
    args = p.parse_args(argv)
    try:
        return args.do(args)
    except (Unsupported, Mismatch) as e:
        print(f"cellstorm: not computed: {e}", file=sys.stderr)
        return 2
    except (ValueError, OSError) as e:
        print(f"cellstorm: {e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
