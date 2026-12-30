"""Workbook -> LLVM IR.

Only cells that depend on a chosen input are compiled. Everything else is a constant, taken from the value Excel
saved in the file, so any function may appear there. Each compiled value carries the set of kinds it can have
(number, logical, text, error); a check is emitted only where a kind that needs it is possible.
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field

from .formula import MAX_COL, MAX_ROW, Unsupported, column_letters, walk
from .reader import ExcelError, Workbook
from .runtime import BOOL_BITS, CODES, ERROR_BITS, I64, LANES, REFUSED, SOURCE, TEXT_BITS, M, V, error_const, hexa, splat, splat_bits  # noqa: F401

NUM, BOOL, TEXT, ERR, BLANK, INF = 1, 2, 4, 8, 16, 32
FROZEN = {"RAND", "RANDBETWEEN", "RANDARRAY", "NOW", "TODAY"}
HIDDEN = {"INDIRECT", "OFFSET", "CELL", "INFO", "GETPIVOTDATA", "RTD"}  # may read cells that the formula does not name
CHUNK = 192  # cells per generated function


def label(book: Workbook, key) -> str:
    sheet, row, col = key
    title = book.sheets[sheet].title if sheet in book.sheets else sheet
    if not re.fullmatch(r"[A-Za-z_]\w*", title):
        title = "'" + title.replace("'", "''") + "'"
    return f"{title}!{column_letters(col)}{row}"


@dataclass(slots=True)
class Val:
    ssa: str
    kinds: int
    const: object = None  # the value, when known while compiling
    texts: frozenset = frozenset()
    mask: str | None = None  # for a logical: the same value as a vector of bits
    is_const: bool = False


def mixed(v: Val) -> bool:
    """Can the value be a number in one lane and a logical in another?"""
    return bool(v.kinds & BOOL and v.kinds & (NUM | BLANK))


@dataclass
class Plan:
    """What has to be computed, in order, and what cannot be."""

    order: list = field(default_factory=list)
    trees: dict = field(default_factory=dict)
    refused: dict = field(default_factory=dict)  # cell -> (cell where the problem is, reason)
    frozen: list = field(default_factory=list)
    uses: dict = field(default_factory=dict)


class Graph:
    """Resolves references and finds which cells depend on the inputs."""

    def __init__(self, book: Workbook, inputs):
        self.book, self.inputs = book, {k: i for i, k in enumerate(inputs)}

    def cell(self, key):
        sheet = self.book.sheets.get(key[0])
        return sheet.cells.get(key[1:]) if sheet else None

    def name(self, name, home):
        for scope in (home[0], None):
            if (scope, name) in self.book.names:
                tree = self.book.names[scope, name]
                if tree is None:
                    raise Unsupported(f"the name {name}")
                return tree
        raise Unsupported(f"unknown name {name}")

    def resolve(self, node, home):
        """The rectangle a ref or range node points to from the cell `home`: sheet, row1, col1, row2, col2."""
        sheet = node[1] or home[0]
        if sheet not in self.book.sheets:
            raise Unsupported(f"no worksheet called {sheet}")
        at = [v if absolute else v + home[1 + i % 2] for i, (absolute, v) in enumerate(node[2:])]
        if len(at) == 2:
            at *= 2
        r1, c1, r2, c2 = min(at[0], at[2]), min(at[1], at[3]), max(at[0], at[2]), max(at[1], at[3])
        if r1 < 1 or c1 < 1 or r2 > MAX_ROW or c2 > MAX_COL:
            raise Unsupported("a reference past the edge of the sheet")
        return sheet, r1, c1, r2, c2

    def filled(self, area):
        """Row and column bounds of an area, without the part past the used cells of its sheet."""
        sheet, r1, c1, r2, c2 = area
        s = self.book.sheets[sheet]
        return range(r1, min(r2, s.rows) + 1), range(c1, min(c2, s.cols) + 1)

    def reads(self, tree, home, depth=0):
        """Every non-empty cell a formula names."""
        if depth > 20:
            raise Unsupported("names that refer to each other")
        for n in walk(tree):
            if n[0] == "name":
                yield from self.reads(self.name(n[1], home), home, depth + 1)
            elif n[0] == "call" and n[1] in HIDDEN:
                raise Unsupported(f"{n[1]} can read cells it does not name")
            elif n[0] in ("ref", "range"):
                area = self.resolve(n, home)
                rows, cols = self.filled(area)
                cells = self.book.sheets[area[0]].cells
                for r in rows:
                    for c in cols:
                        if (r, c) in cells:
                            yield area[0], r, c

    def plan(self, outputs, everything=False) -> Plan:
        """everything: compute also the cells that no input can change, instead of keeping their saved value."""
        p, state, varies = Plan(), {}, set(self.inputs)
        for root in outputs:
            stack = [(root, None)]
            while stack:
                key, deps = stack.pop()
                if deps is None:
                    if key in state:
                        continue
                    cell = self.cell(key)
                    if key in self.inputs or cell is None or cell.formula is None:
                        state[key] = 2
                        continue
                    state[key], bad = 1, cell.problem
                    try:
                        found = list(dict.fromkeys(self.reads(cell.formula, key))) if not bad else []
                    except Unsupported as e:
                        found, bad = [], str(e)
                    if bad:
                        p.refused[key] = (key, bad)
                    p.uses[key], deps = found, iter(found)
                    if not bad and any(n[0] == "call" and n[1] in FROZEN for n in walk(cell.formula)):
                        p.frozen.append(key)
                for d in deps:
                    if state.get(d) == 1:
                        p.refused.setdefault(key, (key, "a circular reference"))
                    elif d not in state:
                        stack += [(key, deps), (d, None)]
                        break
                else:
                    state[key] = 2
                    # A cell that does not vary is safe only if everything it can read is known.
                    blocked = next((p.refused[d] for d in p.uses[key] if d in p.refused), None)
                    if blocked:
                        p.refused.setdefault(key, blocked)
                    if everything or any(d in varies for d in p.uses[key]) or self.cell(key).value is None:
                        varies.add(key)
                        p.trees[key] = self.cell(key).formula
                        p.order.append(key)
        return p


def excel_power(x: float, y: float) -> float | None:
    """x^y while compiling, or None where the generated code should decide."""
    try:
        if y == int(y) and abs(y) <= 1999 and x:
            n, base, acc = int(abs(y)), x, 1.0
            while n:
                acc, base, n = acc * base if n & 1 else acc, base * base if n > 1 else base, n >> 1
            return 1 / acc if y < 0 else acc
    except (OverflowError, ZeroDivisionError):
        pass
    return None


def flush_subnormals(arch: str):
    """Excel has no numbers below 2.2e-308: they are 0. IR to switch the processor to that rule, to switch back, and declarations."""
    if arch.startswith(("x86", "i686", "amd64")):
        on = "  %mode = alloca [2 x i32]\n  call void @llvm.x86.sse.stmxcsr(ptr %mode)\n  %old = load i32, ptr %mode\n" \
             "  %new = or i32 %old, 32832\n  %mode1 = getelementptr i32, ptr %mode, i64 1\n  store i32 %new, ptr %mode1\n" \
             "  call void @llvm.x86.sse.ldmxcsr(ptr %mode1)"
        off = "  call void @llvm.x86.sse.ldmxcsr(ptr %mode)"
        return on, off, "declare void @llvm.x86.sse.stmxcsr(ptr)\ndeclare void @llvm.x86.sse.ldmxcsr(ptr)"
    if arch.startswith(("aarch64", "arm64")):
        on = "  %old = call i64 @llvm.aarch64.get.fpcr()\n  %new = or i64 %old, 16777216\n  call void @llvm.aarch64.set.fpcr(i64 %new)"
        return on, "  call void @llvm.aarch64.set.fpcr(i64 %old)", "declare i64 @llvm.aarch64.get.fpcr()\ndeclare void @llvm.aarch64.set.fpcr(i64)"
    return "", "", ""


class Compiler:
    def __init__(self, graph: Graph, plan: Plan, outputs, arch: str):
        self.g, self.p, self.outputs, self.arch = graph, plan, outputs, arch
        self.order, self.trees, self.uses = plan.order, dict(plan.trees), dict(plan.uses)
        self.texts, self.classes, self.table = {}, {}, []
        self.vals, self.lines, self.n = {}, [], 0
        self.functions = []
        self.place = {}  # cell -> slot in memory
        self.shared = {}
        self._share_powers()
        self._emit_all()

    def _share_powers(self):
        """Compute a power that several cells repeat, such as (1+Rate)^(1/12) on every row, only once.

        Each one becomes a hidden cell of its own, placed before the first formula that needs it.
        """
        first, again = {}, set()
        for key in self.order:
            for n in walk(self.p.trees[key]):
                if n[0] == "bin" and n[1] == "^" and (fixed := self.absolute(n, key)):
                    if fixed in first:
                        again.add(fixed)
                    else:
                        first[fixed] = key
        before = {}
        # A power inside another one is the smaller expression and has to be computed first.
        repeated = sorted((sum(1 for _ in walk(t)), i, t) for i, t in enumerate(first) if t in again)
        for i, (_, _, tree) in enumerate(repeated):
            key = first[tree]
            hidden = ("", i, 0)
            self.shared[tree], self.trees[hidden] = hidden, tree
            self.uses[hidden] = [d for d in self.g.reads(tree, key)]
            before.setdefault(key, []).append(hidden)
        self.order = [k for key in self.order for k in (*before.get(key, ()), key)]
        if self.shared:
            for key in self.order:
                own = {self.shared.get(self.absolute(n, key)) for n in walk(self.trees[key]) if n[0] == "bin" and n[1] == "^"}
                self.uses[key] = [*self.uses[key], *(own - {None, key})]

    def absolute(self, tree, home):
        """The same expression with every reference spelled out, or None if it holds more than cells and arithmetic."""
        try:
            return self._absolute(tree, home)
        except RecursionError:
            return None

    def _absolute(self, tree, home):
        kind = tree[0]
        if kind == "num":
            return tree
        if kind == "ref":
            try:
                sheet, r, c, _, _ = self.g.resolve(tree, home)
            except Unsupported:
                return None
            return "ref", sheet, (True, r), (True, c)
        if kind in ("neg", "pos", "pct", "paren"):
            inner = self._absolute(tree[1], home)
            return inner and (kind, inner)
        if kind == "bin" and tree[1] in "+-*/^":
            a, b = self._absolute(tree[2], home), self._absolute(tree[3], home)
            return a and b and ("bin", tree[1], a, b)
        return None

    # --- emitting -------------------------------------------------------------------------------------------------

    def op(self, text: str) -> str:
        self.n += 1
        self.lines.append(f"  %t{self.n} = {text}")
        return f"%t{self.n}"

    def _emit_all(self):
        order = self.order
        chunk_of = {k: i // CHUNK for i, k in enumerate(order)}
        last = {}
        for k in order:
            for d in self.uses[k]:
                if d in chunk_of:
                    last[d] = max(last.get(d, 0), chunk_of[k])
        end = len(order) // CHUNK + 1
        for k in self.outputs:
            if k in chunk_of:
                last[k] = end
        free, slots, ending = [], 0, {}
        self.meta, self.computed = {}, []
        for start in range(0, len(order), CHUNK):
            index, self.here, self.lines = start // CHUNK, {}, []
            free += ending.pop(index - 1, [])
            for key in order[start:start + CHUNK]:
                if key in self.p.refused:
                    continue
                mark, self.loaded = len(self.lines), {}
                try:
                    self.home = key
                    v = self.result(self.root(self.trees[key]))
                except (Unsupported, RecursionError) as e:
                    if isinstance(e, RecursionError):
                        e = Unsupported("very deep nesting")
                    del self.lines[mark:]
                    if key[0] == "":  # let each formula fail for itself
                        del self.shared[self.trees[key]]
                        continue
                    self.p.refused[key] = e.args[1] if len(e.args) > 1 else (key, str(e))
                    continue
                self.here[key] = self.meta[key] = v
                self.computed.append(key)
                if last.get(key, index) > index:
                    if free:
                        self.place[key] = free.pop()
                    else:
                        self.place[key] = slots
                        slots += 1
                    ending.setdefault(last[key], []).append(self.place[key])
                    self.lines.append(f"  %p{self.place[key]}.{len(self.lines)} = getelementptr {V}, ptr %S, i64 {self.place[key]}")
                    self.lines.append(f"  store {V} {v.ssa}, ptr %p{self.place[key]}.{len(self.lines) - 1}, align 64")
            self.functions.append(self.lines)
        self.slots = slots
        self.lines, self.here, self.loaded = [], {}, {}
        for i, k in enumerate(self.outputs):
            v = self.read(k) if k not in self.p.refused else Val(error_const(REFUSED), ERR)
            v = self.finite(v)
            self.lines.append(f"  %o{i} = mul i64 {i}, %N")
            self.lines.append(f"  %oi{i} = add i64 %o{i}, %b")
            self.lines.append(f"  %op{i} = getelementptr double, ptr %out, i64 %oi{i}")
            self.lines.append(f"  store {V} {v.ssa}, ptr %op{i}, align 8")
            self.meta.setdefault(k, v)
        self.final = self.lines

    def module(self) -> str:
        width = f'"min-legal-vector-width"="{LANES * 64}" "prefer-vector-width"="{LANES * 64}"'
        source = re.sub(r"(define [^\n]*?\))([^\n)]*)\{", rf"\1\2 {width} {{", SOURCE)
        parts = [source]
        for i, lines in enumerate(self.functions):
            parts.append(f"define internal void @chunk{i}(ptr noalias %I, ptr noalias %S) noinline {width} {{\n" + "\n".join(lines) + "\n  ret void\n}")
        calls = "\n".join(f"  call void @chunk{i}(ptr %I, ptr %S)" for i in range(len(self.functions)))
        on, off, declare = flush_subnormals(self.arch)
        parts.append(declare)
        parts.append(f"""define void @run(ptr noalias %in, ptr noalias %out, ptr %S, i64 %from, i64 %to, i64 %N) {width} {{
entry:
{on}
  %I = getelementptr {V}, ptr %S, i64 {self.slots}
  %any = icmp slt i64 %from, %to
  br i1 %any, label %loop, label %end
loop:
  %b = phi i64 [ %from, %entry ], [ %b1, %work ]
  br label %feed
feed:
  %j = phi i64 [ 0, %loop ], [ %j1, %feed ]
  %a = mul i64 %j, %N
  %ai = add i64 %a, %b
  %ap = getelementptr double, ptr %in, i64 %ai
  %x = load {V}, ptr %ap, align 8
  %ip = getelementptr {V}, ptr %I, i64 %j
  store {V} %x, ptr %ip, align 64
  %j1 = add i64 %j, 1
  %fed = icmp slt i64 %j1, {len(self.g.inputs)}
  br i1 %fed, label %feed, label %work
work:
{calls}
{chr(10).join(self.final)}
  %b1 = add i64 %b, {LANES}
  %more = icmp slt i64 %b1, %to
  br i1 %more, label %loop, label %end
end:
{off}
  ret void
}}""")
        return "\n".join(parts)

    # --- values ---------------------------------------------------------------------------------------------------

    def text_id(self, s: str) -> int:
        if s not in self.texts:
            c = self.classes.setdefault(s.casefold(), len(self.classes) + 1)
            self.texts[s] = c << 16 | len(self.table)
            if len(self.table) >= 65536:
                raise Unsupported("more than 65,536 different texts")
            self.table.append(s)
        return self.texts[s]

    def const(self, x) -> Val:
        if x is None:
            return Val(splat(0.0), BLANK, None, is_const=True)
        if isinstance(x, bool):
            return Val(splat(float(x)), BOOL, x, is_const=True, mask="splat (i1 true)" if x else "zeroinitializer")
        if isinstance(x, ExcelError):
            if x not in CODES:
                raise Unsupported(f"the error value {x}")
            return Val(error_const(x), ERR, x, is_const=True)
        if isinstance(x, str):
            i = self.text_id(x)
            return Val(splat_bits(TEXT_BITS | i), TEXT, x, frozenset([i]), is_const=True)
        x = float(x)
        if not math.isfinite(x):
            return self.const(ExcelError("#NUM!"))
        return Val(splat(x if abs(x) >= 2.2250738585072014e-308 else 0.0), NUM, x, is_const=True)

    def read(self, key) -> Val:
        if key in self.here:  # computed in this function
            return self.here[key]
        if key in self.loaded:  # already fetched for this formula
            return self.loaded[key]
        if key in self.p.refused and (key in self.p.trees or key in self.p.uses):
            raise Unsupported(self.p.refused[key][1], self.p.refused[key])
        if key in self.g.inputs:
            p = self.op(f"getelementptr {V}, ptr %I, i64 {self.g.inputs[key]}")
            v = Val(self.op(f"load {V}, ptr {p}, align 64"), NUM)
        elif key in self.meta:
            m = self.meta[key]
            if m.is_const:
                return m
            p = self.op(f"getelementptr {V}, ptr %S, i64 {self.place[key]}")
            v = Val(self.op(f"load {V}, ptr {p}, align 64"), m.kinds, texts=m.texts)
        elif key in self.trees:
            raise AssertionError(f"{key} is read before it is computed")
        else:
            cell = self.g.cell(key)
            return self.const(cell.value if cell else None)
        self.loaded[key] = v
        return v

    def result(self, v: Val) -> Val:
        """What a cell shows for a formula's value: a reference to an empty cell gives 0."""
        return self.const(0.0) if v.is_const and v.kinds == BLANK else self.bits(v)

    def bits(self, v: Val) -> Val:
        """Make sure a logical also exists as numbers 1 and 0."""
        if v.ssa is None:
            v.ssa = self.op(f"uitofp {M} {v.mask} to {V}")
        return v

    def boxed(self, v: Val, kinds: int) -> Val:
        """The same value, in the form used where both numbers and logicals can occur."""
        self.bits(v)
        if not (kinds & BOOL and kinds & (NUM | BLANK) and v.kinds & BOOL) or mixed(v):
            return v
        one = self.op(f"fcmp oeq {V} {v.ssa}, {splat(1.0)}")
        both = self.op(f"select {M} {one}, {V} {splat_bits(BOOL_BITS | 1)}, {V} {splat_bits(BOOL_BITS)}")
        nan = self.op(f"fcmp uno {V} {v.ssa}, zeroinitializer")
        return Val(self.op(f"select {M} {nan}, {V} {v.ssa}, {V} {both}"), v.kinds, texts=v.texts)

    def logical(self, mask: str, err: Val | None = None) -> Val:
        if err is None:
            return Val(None, BOOL, mask=mask)
        number = self.op(f"uitofp {M} {mask} to {V}")
        bad = self.op(f"fcmp uno {V} {err.ssa}, zeroinitializer")
        return Val(self.op(f"select {M} {bad}, {V} {err.ssa}, {V} {number}"), BOOL | ERR)

    def select(self, mask: str, a: Val, b: Val) -> Val:
        kinds = a.kinds | b.kinds
        a, b = self.boxed(a, kinds), self.boxed(b, kinds)
        return Val(self.op(f"select {M} {mask}, {V} {a.ssa}, {V} {b.ssa}"), kinds, texts=a.texts | b.texts)

    def is_error(self, v: Val) -> str:
        nan = self.op(f"fcmp uno {V} {self.bits(v).ssa}, zeroinitializer")
        if v.kinds & TEXT:
            nan = self.op(f"and {M} {nan}, {self.op(f'xor {M} {self.is_text(v)}, splat (i1 true)')}")
        if mixed(v):
            nan = self.op(f"and {M} {nan}, {self.op(f'xor {M} {self.tagged(v, BOOL_BITS)}, splat (i1 true)')}")
        return nan

    def tagged(self, v: Val, tag: int) -> str:
        i = self.op(f"bitcast {V} {v.ssa} to {I64}")
        i = self.op(f"and {I64} {i}, splat (i64 {0x7FFE << 48})")
        return self.op(f"icmp eq {I64} {i}, splat (i64 {tag})")

    def is_text(self, v: Val) -> str:
        return self.tagged(v, TEXT_BITS)

    def finite(self, v: Val) -> Val:
        """An overflow is #NUM!. Sums and products carry an infinity along, so it is replaced where it could hide."""
        if not v.kinds & INF:
            return self.bits(v)
        a = self.op(f"call {V} @llvm.fabs.v{LANES}f64({V} {v.ssa})")
        big = self.op(f"fcmp oeq {V} {a}, splat (double 0x7FF0000000000000)")
        return Val(self.op(f"select {M} {big}, {V} {error_const('#NUM!')}, {V} {v.ssa}"), v.kinds & ~INF | ERR, texts=v.texts)

    def number(self, v: Val) -> Val:
        """Excel's conversion to a number in arithmetic."""
        if v.is_const:
            if v.kinds == BLANK:
                return self.const(0.0)
            if v.kinds == BOOL:
                return self.const(float(v.const))
            if v.kinds == TEXT:
                return self.const(text_to_number(v.const))
            return v
        self.bits(v)
        if v.kinds & TEXT:
            if any(not isinstance(text_to_number(self.table[t & 0xFFFF]), ExcelError) for t in v.texts):
                raise Unsupported("a text that may or may not be a number")
            v = Val(self.op(f"select {M} {self.is_text(v)}, {V} {error_const('#VALUE!')}, {V} {v.ssa}"), v.kinds & ~TEXT | ERR)
        if mixed(v):
            i = self.op(f"and {I64} {self.op(f'bitcast {V} {v.ssa} to {I64}')}, splat (i64 1)")
            x = self.op(f"uitofp {I64} {i} to {V}")
            v = Val(self.op(f"select {M} {self.tagged(v, BOOL_BITS)}, {V} {x}, {V} {v.ssa}"), v.kinds & ~BOOL)
        return Val(v.ssa, v.kinds & (ERR | INF) | NUM)

    def strict(self, v: Val) -> Val:
        return self.finite(self.number(v))

    def carry(self, out: str, *operands: Val, kinds: int = NUM) -> Val:
        """`out`, except where an operand is an error: the first such error."""
        for v in reversed(operands):
            if v.kinds & ERR:
                bad = self.op(f"fcmp uno {V} {v.ssa}, zeroinitializer")
                out = self.op(f"select {M} {bad}, {V} {v.ssa}, {V} {out}")
                kinds |= ERR
        return Val(out, kinds)

    def errors(self, *vals: Val) -> Val | None:
        """One value that is an error where any of the given ones is."""
        vals = [v for v in vals if v.kinds & ERR]
        if not vals:
            return None
        # A text or a tagged logical is a NaN too, but no error.
        vals = [Val(self.op(f"select {M} {self.is_error(v)}, {V} {v.ssa}, {V} zeroinitializer"), NUM | ERR) if v.kinds & TEXT or mixed(v) else v for v in vals]
        return self.carry("zeroinitializer", *vals)

    def when(self, mask: str, code: str, v: Val) -> Val:
        return Val(self.op(f"select {M} {mask}, {V} {error_const(code)}, {V} {v.ssa}"), v.kinds | ERR)

    # --- expressions ----------------------------------------------------------------------------------------------

    def root(self, tree) -> Val:
        """A whole formula. Only here does Excel turn a nearly cancelled + or - into exactly 0."""
        if tree[0] == "name":
            body = self.g.name(tree[1], self.home)
            if body[0] != "range":
                return self.root(body)
        if tree[0] == "bin" and tree[1] in "+-":
            return self.add(tree[1], self.eval(tree[2]), self.eval(tree[3]), snap=True)
        return self.eval(tree)

    def eval(self, n) -> Val:
        kind = n[0]
        if kind in ("num", "str", "bool"):
            return self.const(n[1])
        if kind == "err":
            return self.const(ExcelError(n[1]))
        if kind == "ref":
            sheet, r, c, _, _ = self.g.resolve(n, self.home)
            return self.read((sheet, r, c))
        if kind in ("paren", "pos"):
            return self.eval(n[1])
        if kind == "neg":
            v = self.number(self.eval(n[1]))
            if v.is_const and v.kinds == NUM:
                return self.const(-v.const)
            # Not fneg, which would also flip the sign bit of an error.
            return Val(self.op(f"fsub {V} zeroinitializer, {v.ssa}"), v.kinds)
        if kind == "pct":
            return self.arithmetic("/", self.eval(n[1]), self.const(100.0))
        if kind == "name":
            body = self.g.name(n[1], self.home)
            return self.root(body) if body[0] != "range" else self.eval(body)
        if kind == "bin":
            # A+B+C+... nests to the left, possibly thousands deep.
            spine, v = [], None
            while n[0] == "bin" and v is None:
                hidden = self.shared.get(self.absolute(n, self.home)) if n[1] == "^" and self.shared else None
                if hidden and hidden != self.home:
                    v = self.read(hidden)
                else:
                    spine.append(n)
                    n = n[2]
            v = v or self.eval(n)
            for n in reversed(spine):
                v = self.binary(n[1], v, self.eval(n[3]))
            return v
        if kind == "call":
            f = FUNCTIONS.get(n[1])
            if f is None:
                raise Unsupported(f"the function {n[1]}")
            try:
                return f(self, *n[2])
            except TypeError as e:
                if "positional argument" in str(e):
                    raise Unsupported(f"{n[1]} with {len(n[2])} arguments") from None
                raise
        if kind == "range":
            area = self.g.resolve(n, self.home)
            sheet, r1, c1, r2, c2 = area
            _, row, col = self.home
            if r1 == r2 and c1 == c2:
                return self.read(area[:3])
            # Outside array formulas, a column gives the cell in the formula's own row, and a row its own column.
            if c1 == c2:
                if r1 <= row <= r2:
                    return self.read((sheet, row, c1))
            elif r1 == r2:
                if c1 <= col <= c2:
                    return self.read((sheet, r1, col))
            raise Unsupported("a range used as a single value")
        raise Unsupported("a reference to another workbook" if kind == "external" else "an empty argument here")

    def binary(self, op, a, b) -> Val:
        if op in ("=", "<>", "<", ">", "<=", ">="):
            return self.compare(op, a, b)
        if op == "&":
            if a.is_const and b.is_const and not (a.kinds | b.kinds) & ERR:
                return self.const(as_text(a.const) + as_text(b.const))
            raise Unsupported("building a text from a changing value")
        if op == "^":
            return self.power(self.number(a), self.number(b))
        if op in "+-":
            return self.add(op, a, b, snap=False)
        return self.arithmetic(op, a, b)

    def add(self, op, a, b, snap) -> Val:
        a, b = self.number(a), self.number(b)
        out = self.arithmetic(op, a, b)
        return self.snap(a, out) if snap else out

    def snap(self, left: Val, out: Val) -> Val:
        if out.is_const:
            if out.kinds == NUM and out.const and left.const and abs(out.const) < 2.0 ** (math.frexp(left.const)[1] - 50):
                return self.const(0.0)
            return out
        i = self.op(f"bitcast {V} {left.ssa} to {I64}")
        e = self.op(f"and {I64} {i}, splat (i64 {0x7FF << 52})")
        limit = self.op(f"fmul {V} {self.op(f'bitcast {I64} {e} to {V}')}, {splat(2.0**-49)}")
        size = self.op(f"call {V} @llvm.fabs.v{LANES}f64({V} {out.ssa})")
        gone = self.op(f"fcmp olt {V} {size}, {limit}")
        return Val(self.op(f"select {M} {gone}, {V} zeroinitializer, {V} {out.ssa}"), out.kinds)

    def arithmetic(self, op, a, b) -> Val:
        a, b = self.number(a), self.number(b)
        if a.is_const and a.kinds == ERR:
            return a
        if b.is_const and b.kinds == ERR and not a.kinds & (ERR | INF):
            return b
        if a.is_const and b.is_const and a.kinds == b.kinds == NUM:
            if op != "/":
                x = a.const + b.const if op == "+" else a.const - b.const if op == "-" else a.const * b.const
                return self.const(x)
            return self.const(a.const / b.const if b.const else ExcelError("#DIV/0!"))
        kinds = NUM | INF | (a.kinds | b.kinds) & ERR
        if op != "/":
            return Val(self.op(f"{ {'+': 'fadd', '-': 'fsub', '*': 'fmul'}[op] } {V} {a.ssa}, {b.ssa}"), kinds)
        b = self.finite(b)
        out = Val(self.op(f"fdiv {V} {a.ssa}, {b.ssa}"), kinds | b.kinds & ERR)
        if b.is_const and b.kinds == NUM and b.const:
            return out
        zero = self.op(f"fcmp oeq {V} {b.ssa}, zeroinitializer")
        return self.carry(self.when(zero, "#DIV/0!", out).ssa, a, kinds=NUM | INF | ERR)

    def power(self, a: Val, b: Val) -> Val:
        a, b = self.finite(a), self.finite(b)
        if b.is_const and b.kinds == NUM:
            if a.is_const and a.kinds == NUM and (x := excel_power(a.const, b.const)) is not None:
                return self.const(x)
            y = b.const
            if y == int(y) and 0 < abs(y) <= 1999:
                n, base, acc = int(abs(y)), a.ssa, None
                while n:
                    if n & 1:
                        acc = base if acc is None else self.op(f"fmul {V} {acc}, {base}")
                    n >>= 1
                    if n:
                        base = self.op(f"fmul {V} {base}, {base}")
                out = Val(acc, NUM | INF | a.kinds & ERR)
                return self.arithmetic("/", self.const(1.0), out) if y < 0 else out
        return Val(self.op(f"call {V} @power({V} {a.ssa}, {V} {b.ssa})"), NUM | INF | ERR)

    def compare(self, op, a, b) -> Val:
        test = {"=": "oeq", "<>": "one", "<": "olt", ">": "ogt", "<=": "ole", ">=": "oge"}[op]
        a, b = self.finite(a), self.finite(b)
        if mixed(a) or mixed(b):
            raise Unsupported("comparing a value that is sometimes a number and sometimes TRUE or FALSE")
        if (a.kinds | b.kinds) & BLANK:
            if not (a.is_const and a.kinds == BLANK or b.is_const and b.kinds == BLANK):
                raise Unsupported("comparing a value that may be an empty cell")
            blank, other = (a, b) if a.is_const and a.kinds == BLANK else (b, a)
            if other.kinds & TEXT and other.kinds & NUM or other.is_const and other.kinds == BLANK:
                raise Unsupported("comparing an empty cell with a value of changing type")
            fill = self.const("") if other.kinds & TEXT else self.const(False) if other.kinds & BOOL else self.const(0.0)
            a, b = (fill, b) if blank is a else (a, fill)
        err = self.errors(a, b)
        ta, tb = a.kinds & (NUM | BOOL | TEXT), b.kinds & (NUM | BOOL | TEXT)
        if not ta or not tb:
            return Val(err.ssa, ERR)
        if (ta | tb) & TEXT:
            if op not in ("=", "<>"):
                raise Unsupported("ordering texts")
            same = []
            if ta & TEXT and tb & TEXT:
                x, y = (self.op(f"lshr {I64} {self.op(f'bitcast {V} {v.ssa} to {I64}')}, splat (i64 16)") for v in (a, b))
                same.append(self.op(f"and {M} {self.is_text(a)}, {self.op(f'icmp eq {I64} {x}, {y}')}"))
            if ta & tb & (NUM | BOOL):
                same.append(self.op(f"fcmp oeq {V} {self.op(f'call {V} @diff({V} {a.ssa}, {V} {b.ssa})')}, zeroinitializer"))
            mask = same[0] if same else "zeroinitializer"
            if len(same) == 2:
                mask = self.op(f"or {M} {same[0]}, {same[1]}")
            if op == "<>":
                mask = self.op(f"xor {M} {mask}, splat (i1 true)")
            return self.logical(mask, err)
        if ta != tb:  # a logical is above every number
            high = ta == BOOL
            truth = {"=": False, "<>": True, "<": not high, "<=": not high, ">": high, ">=": high}[op]
            return self.logical("splat (i1 true)" if truth else "zeroinitializer", err)
        easy = ta == BOOL or a.is_const and a.const == 0 or b.is_const and b.const == 0
        if easy:
            return self.logical(self.op(f"fcmp {test} {V} {a.ssa}, {b.ssa}"), err)
        d = self.op(f"call {V} @diff({V} {a.ssa}, {V} {b.ssa})")
        return self.logical(self.op(f"fcmp {test} {V} {d}, zeroinitializer"), err)

    def condition(self, v: Val):
        """(bits, error value or None) for IF, AND, OR and NOT."""
        if v.kinds & TEXT:
            if v.is_const and v.const.upper() in ("TRUE", "FALSE"):
                raise Unsupported("a text used as a condition")
            if not v.is_const and any(self.table[t & 0xFFFF].upper() in ("TRUE", "FALSE") for t in v.texts):
                raise Unsupported("a text used as a condition")
            v = self.number(v) if not v.is_const else self.const(ExcelError("#VALUE!"))
        if v.mask:
            return v.mask, None
        v = self.finite(v)
        return self.op(f"fcmp one {V} {v.ssa}, zeroinitializer"), v if v.kinds & ERR else None

    # --- ranges ---------------------------------------------------------------------------------------------------

    def area(self, n):
        """The rectangle an argument names, or None if it is not a plain reference."""
        while n[0] in ("name", "paren"):
            n = self.g.name(n[1], self.home) if n[0] == "name" else n[1]
        if n[0] == "external":
            raise Unsupported("a reference to another workbook")
        return self.g.resolve(n, self.home) if n[0] in ("ref", "range") else None

    def grid(self, n, clip=True):
        """The keys of a referenced rectangle as a list of rows."""
        area = self.area(n)
        if area is None:
            raise Unsupported("a computed range")
        sheet, r1, c1, r2, c2 = area
        if clip:
            rows, cols = self.g.filled(area)
        else:
            rows, cols = range(r1, r2 + 1), range(c1, c2 + 1)
            if len(rows) * len(cols) > 200_000:
                raise Unsupported("a very large range here")
        return [[(sheet, r, c) for c in cols] for r in rows]

    def cells(self, n):
        """The values of a referenced rectangle, without empty cells."""
        for row in self.grid(n):
            for key in row:
                if self.g.cell(key) is not None or key in self.g.inputs:
                    v = self.read(key)
                    if not (v.is_const and v.kinds == BLANK):
                        yield v

    def numbers(self, args, *, texts_count=False):
        """(value, is it a number in this lane or None for always) for each number SUM and its relatives see."""
        for n in args:
            if n[0] == "missing":
                yield self.const(0.0), None
            elif self.area(n) is None:
                v = self.eval(n)
                if v.kinds & BOOL and n[0] == "call" and n[1] in ("IF", "CHOOSE", "INDEX"):
                    raise Unsupported("a sum of a logical that a reference may give")
                yield self.number(v), None
            else:
                for v in self.cells(n):
                    if v.is_const:
                        if v.kinds & (NUM | ERR):
                            yield v, None
                    elif v.kinds == NUM | BOOL:
                        t = self.tagged(v, BOOL_BITS)
                        yield Val(self.op(f"select {M} {t}, {V} zeroinitializer, {V} {v.ssa}"), NUM), self.op(f"xor {M} {t}, splat (i1 true)")
                    elif mixed(v):
                        raise Unsupported("a list with values of changing type")
                    elif v.kinds & BOOL:
                        if v.kinds & ERR:
                            yield Val(self.carry("zeroinitializer", v).ssa, NUM | ERR), "zeroinitializer"
                    elif v.kinds & BLANK:
                        raise Unsupported("a list with values that may be empty")
                    elif v.kinds & TEXT:
                        t = self.is_text(v)
                        yield Val(self.op(f"select {M} {t}, {V} zeroinitializer, {V} {v.ssa}"), v.kinds & ~TEXT | NUM), self.op(f"xor {M} {t}, splat (i1 true)")
                    else:
                        yield v, None

    def total(self, vals) -> Val:
        """Left to right, one rounding per addition, and only the last addition snaps to 0: Excel's SUM."""
        before = acc = None
        for v in vals:
            before, acc = acc, v if acc is None else self.arithmetic("+", acc, v)
        return acc and (self.snap(before, acc) if before else acc) or self.const(0.0)

    def tally(self, masks) -> Val:
        """How many of the masks are set; None is always set."""
        fixed, acc = sum(m is None for m in masks), None
        for m in masks:
            if m is not None and m != "zeroinitializer":
                x = self.op(f"uitofp {M} {m} to {V}")
                acc = x if acc is None else self.op(f"fadd {V} {acc}, {x}")
        if acc is None:
            return self.const(float(fixed))
        return Val(self.op(f"fadd {V} {acc}, {splat(float(fixed))}"), NUM)

    def pick(self, index: Val, choices: list, outside: str) -> Val:
        """choices[index - 1], for a whole number index that may differ between lanes."""
        if index.is_const and index.kinds == NUM:
            i = int(index.const)
            return self.const(ExcelError(outside)) if not 1 <= i <= len(choices) else choices[i - 1]()
        made = [choice() for choice in choices]
        every = ERR
        for v in made:
            every |= v.kinds
        made = [self.boxed(v, every) for v in made]
        out, kinds, texts = error_const(outside), ERR, frozenset()
        for i in range(1, len(made) + 1):
            v = made[i - 1]
            hit = self.op(f"fcmp oeq {V} {index.ssa}, {splat(float(i))}")
            out = self.op(f"select {M} {hit}, {V} {v.ssa}, {V} {out}")
            kinds, texts = kinds | v.kinds, texts | v.texts
        v = Val(out, kinds, texts=texts)
        if index.kinds & ERR:
            bad = self.op(f"fcmp uno {V} {index.ssa}, zeroinitializer")
            v = Val(self.op(f"select {M} {bad}, {V} {index.ssa}, {V} {out}"), kinds, texts=texts)
        return v

    def whole(self, v: Val) -> Val:
        """An argument that Excel cuts to a whole number."""
        v = self.strict(v)
        if v.is_const:
            return self.const(float(math.trunc(v.const))) if v.kinds == NUM else v
        return Val(self.op(f"call {V} @llvm.trunc.v{LANES}f64({V} {v.ssa})"), v.kinds)

    def fixed(self, n, what: str) -> float:
        v = self.number(self.eval(n)) if n[0] != "missing" else self.const(0.0)
        if not v.is_const or v.kinds != NUM:
            raise Unsupported(f"{what} that changes")
        return v.const

    def libm(self, name: str, v: Val) -> str:
        return self.op(f"call {V} @v_{name}({V} {v.ssa})")

    def match(self, x: Val, keys: list, mode: int) -> Val:
        """1-based position of x among the cells, as MATCH does; #N/A when absent."""
        x = self.finite(x)
        if x.kinds & BLANK:
            raise Unsupported("looking up an empty cell")
        vals = [self.finite(self.read(k)) for k in keys]
        if mixed(x) or any(mixed(v) for v in vals):
            raise Unsupported("a lookup among values of changing type")
        out = error_const("#N/A")
        if mode and any(not v.is_const for v in vals):
            if any(v.kinds & ~(NUM | ERR) for v in (x, *vals)):
                raise Unsupported("an approximate lookup in a list of changing type")
            # Excel searches by halves, which finds the same place as a full scan only if the list is in order.
            sorted_ = "splat (i1 true)"
            for i, v in enumerate(vals, 1):
                if i > 1:
                    step = self.op(f"fcmp {'ole' if mode > 0 else 'oge'} {V} {vals[i - 2].ssa}, {v.ssa}")
                    sorted_ = self.op(f"and {M} {sorted_}, {step}")
                hit = self.op(f"fcmp {'oge' if mode > 0 else 'ole'} {V} {x.ssa}, {v.ssa}")
                out = self.op(f"select {M} {hit}, {V} {splat(float(i))}, {V} {out}")
            out = self.op(f"select {M} {sorted_}, {V} {out}, {V} {error_const(REFUSED)}")
        elif mode:
            same = [(i, v.const) for i, v in enumerate(vals, 1) if v.kinds == NUM]
            order = [c for _, c in same]
            if order != sorted(order, reverse=mode < 0) or x.kinds & (TEXT | BOOL):
                raise Unsupported("an approximate lookup in an unsorted list")
            for i, c in same:
                hit = self.op(f"fcmp {'oge' if mode > 0 else 'ole'} {V} {x.ssa}, {splat(c)}")
                out = self.op(f"select {M} {hit}, {V} {splat(float(i))}, {V} {out}")
        else:
            if any("*" in s or "?" in s or "~" in s for s in ([x.const] if x.is_const and x.kinds == TEXT else [self.table[t & 0xFFFF] for t in x.texts])):
                raise Unsupported("a lookup with wildcards")
            for i, v in reversed(list(enumerate(vals, 1))):
                if v.kinds & BLANK and not v.is_const:
                    raise Unsupported("looking up in cells that may be empty")
                hits = []
                if v.kinds & x.kinds & (NUM | BOOL):
                    hits.append(self.op(f"fcmp oeq {V} {x.ssa}, {v.ssa}"))
                if v.kinds & x.kinds & TEXT:
                    p, q = (self.op(f"lshr {I64} {self.op(f'bitcast {V} {w.ssa} to {I64}')}, splat (i64 16)") for w in (x, v))
                    hits.append(self.op(f"and {M} {self.is_text(x)}, {self.op(f'icmp eq {I64} {p}, {q}')}"))
                for hit in hits:
                    out = self.op(f"select {M} {hit}, {V} {splat(float(i))}, {V} {out}")
        err = self.errors(x)
        return self.carry(out, err, kinds=NUM | ERR) if err else Val(out, NUM | ERR)


def text_to_number(s: str):
    t = s.strip()
    if re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", t) and len(re.sub(r"\D", "", t)) <= 15:
        return float(t)
    if t == "" or re.fullmatch(r"[^\W\d_]{4,}", t) and t.casefold() not in MONTHS or t.upper() == "TRUE":
        return ExcelError("#VALUE!")
    raise Unsupported(f"the text {s[:20]!r} used as a number")


MONTHS = {"january", "february", "march", "april", "june", "july", "august", "sept", "september", "october", "november", "december"}


def as_text(x) -> str:
    if x is None:
        return ""
    if isinstance(x, bool):
        return "TRUE" if x else "FALSE"
    if isinstance(x, float):
        if x != int(x) or abs(x) >= 1e15:
            raise Unsupported("a fraction turned into text")
        return str(int(x))
    return x


from .functions import FUNCTIONS  # noqa: E402  (functions.py needs the names above)
