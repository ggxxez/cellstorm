"""The worksheet functions the compiler knows. Each takes the compiler and the unevaluated arguments."""
from __future__ import annotations

import math
import re

from . import compiler as c
from .formula import Unsupported
from .reader import ExcelError
from .runtime import LANES, REFUSED, M, V, error_const, splat

FUNCTIONS = {}
FABS = "fabs"
MISSING = ("missing",)


def function(*names):
    def add(f):
        for n in names:
            FUNCTIONS[n] = f
        return f
    return add


def intrinsic(k, name, v):
    return k.op(f"call {V} @llvm.{name}.v{LANES}f64({V} {v.ssa})")


# --- logic ------------------------------------------------------------------------------------------------------------


def branch(k, n):
    v = k.const(0.0) if n[0] == "missing" else k.eval(n)
    return k.result(v)


@function("IF")
def _if(k, test, yes=MISSING, no=None):
    v = k.eval(test)
    no = no if no is not None else ("bool", False)
    if v.is_const and not v.kinds & (c.TEXT | c.ERR):
        return branch(k, yes if v.const else no)
    mask, err = k.condition(v)
    out = k.select(mask, branch(k, yes), branch(k, no))
    if err:
        bad = k.op(f"fcmp uno {V} {err.ssa}, zeroinitializer")
        out = c.Val(k.op(f"select {M} {bad}, {V} {err.ssa}, {V} {out.ssa}"), out.kinds | c.ERR, texts=out.texts)
    return out


@function("IFERROR")
def _iferror(k, value, other):
    v = k.finite(branch(k, value))
    if not v.kinds & c.ERR:
        return v
    out = k.select(k.is_error(v), branch(k, other), c.Val(v.ssa, v.kinds & ~c.ERR or c.NUM, texts=v.texts))
    return out


@function("IFNA")
def _ifna(k, value, other):
    v = k.finite(branch(k, value))
    if not v.kinds & c.ERR:
        return v
    return k.select(_same_bits(k, v, "#N/A"), branch(k, other), v)


def _same_bits(k, v, code):
    i = k.op(f"bitcast {V} {v.ssa} to {c.I64}")
    i = k.op(f"and {c.I64} {i}, splat (i64 {(1 << 63) - 1})")
    return k.op(f"icmp eq {c.I64} {i}, splat (i64 {c.ERROR_BITS | c.CODES[code]})")


@function("ISERROR")
def _iserror(k, value):
    return k.logical(k.is_error(k.finite(k.eval(value))))


@function("ISERR")
def _iserr(k, value):
    v = k.finite(k.eval(value))
    na = k.op(f"xor {M} {_same_bits(k, v, '#N/A')}, splat (i1 true)")
    return k.logical(k.op(f"and {M} {k.is_error(v)}, {na}"))


@function("ISNA")
def _isna(k, value):
    return k.logical(_same_bits(k, k.finite(k.eval(value)), "#N/A"))


@function("ISNUMBER")
def _isnumber(k, value):
    v = k.finite(k.eval(value))
    if not v.kinds & c.NUM or v.kinds & c.BLANK:
        if v.kinds & c.BLANK and not v.is_const:
            raise Unsupported("ISNUMBER of a value that may be empty")
        return k.const(False)
    return k.logical(k.op(f"fcmp ord {V} {v.ssa}, zeroinitializer"))


@function("ISBLANK")
def _isblank(k, value):
    v = k.eval(value)
    if v.kinds & c.BLANK and not v.is_const:
        raise Unsupported("ISBLANK of a value that may be empty")
    return k.const(v.kinds == c.BLANK)


@function("ISTEXT")
def _istext(k, value):
    v = k.finite(k.eval(value))
    return k.logical(k.is_text(v)) if v.kinds & c.TEXT else k.const(False)


@function("NA")
def _na(k):
    return k.const(ExcelError("#N/A"))


@function("TRUE")
def _true(k):
    return k.const(True)


@function("FALSE")
def _false(k):
    return k.const(False)


@function("NOT")
def _not(k, value):
    mask, err = k.condition(k.eval(value))
    return k.logical(k.op(f"xor {M} {mask}, splat (i1 true)"), err)


def _every(word):
    def f(k, *args):
        masks, errs = [], []
        for n in args:
            for v in [k.eval(n)] if k.area(n) is None else k.cells(n):
                if k.area(n) is not None and v.kinds & c.TEXT:
                    if v.is_const:
                        continue
                    raise Unsupported("AND or OR over texts")
                m, e = k.condition(v)
                masks.append(m)
                errs += [e] if e else []
        if not masks:
            return k.const(ExcelError("#VALUE!"))
        acc = masks[0]
        for m in masks[1:]:
            acc = k.op(f"{word} {M} {acc}, {m}")
        return k.logical(acc, k.errors(*errs))
    return f


FUNCTIONS["AND"], FUNCTIONS["OR"], FUNCTIONS["XOR"] = _every("and"), _every("or"), _every("xor")


@function("CHOOSE")
def _choose(k, index, *choices):
    return k.pick(k.whole(k.eval(index)), [lambda n=n: branch(k, n) for n in choices], "#VALUE!")


@function("N")
def _n(k, value):
    v = k.eval(value)
    if v.kinds & c.TEXT:
        if v.is_const:
            return k.const(0.0)
        raise Unsupported("N of a value of changing type")
    return k.number(v)


# --- arithmetic -------------------------------------------------------------------------------------------------------


@function("ABS")
def _abs(k, x):
    v = k.number(k.eval(x))
    return c.Val(intrinsic(k, "fabs", v), v.kinds)


@function("SIGN")
def _sign(k, x):
    v = k.strict(k.eval(x))
    up = k.op(f"uitofp {M} {k.op(f'fcmp ogt {V} {v.ssa}, zeroinitializer')} to {V}")
    down = k.op(f"uitofp {M} {k.op(f'fcmp olt {V} {v.ssa}, zeroinitializer')} to {V}")
    return k.carry(k.op(f"fsub {V} {up}, {down}"), v)


@function("SQRT")
def _sqrt(k, x):
    v = k.strict(k.eval(x))
    neg = k.op(f"fcmp olt {V} {v.ssa}, zeroinitializer")
    return k.when(neg, "#NUM!", c.Val(intrinsic(k, "sqrt", v), v.kinds))


@function("EXP")
def _exp(k, x):
    v = k.strict(k.eval(x))
    return k.carry(k.libm("exp", v), v, kinds=c.NUM | c.INF)


def _log(k, name, x):
    v = k.strict(k.eval(x))
    bad = k.op(f"fcmp ole {V} {v.ssa}, zeroinitializer")
    return k.when(bad, "#NUM!", k.carry(k.libm(name, v), v))


@function("LN")
def _ln(k, x):
    return _log(k, "log", x)


@function("LOG10")
def _log10(k, x):
    return _log(k, "log10", x)


@function("LOG")
def _logb(k, x, base=("num", 10.0)):
    if k.fixed(base, "a logarithm base") == 10:
        return _log(k, "log10", x)
    return k.arithmetic("/", _log(k, "log", x), _log(k, "log", base))


for _name in ("sin", "cos", "tan", "atan"):
    def _trig(k, x, name=_name):
        v = k.strict(k.eval(x))
        return k.carry(k.libm(name, v), v)
    FUNCTIONS[_name.upper()] = _trig


@function("PI")
def _pi(k):
    return k.const(math.pi)


@function("POWER")
def _power(k, x, y):
    return k.power(k.number(k.eval(x)), k.number(k.eval(y)))


def floor(k, v):
    return c.Val(intrinsic(k, "floor", v), v.kinds)


@function("INT")
def _int(k, x):
    v = k.strict(k.eval(x))
    out = floor(k, v)
    # Excel gives INT(2.9999999999999996) = 3. How far below a whole number that reaches is not established, so refuse nearby.
    up = k.arithmetic("+", out, k.const(1.0))
    gap = k.op(f"fsub {V} {up.ssa}, {v.ssa}")
    near = k.op(f"fcmp ole {V} {gap}, {k.op(f'fmul {V} {intrinsic(k, FABS, v)}, {splat(2.0**-46)}')}")
    whole = k.op(f"fcmp oeq {V} {out.ssa}, {v.ssa}")
    return k.when(k.op(f"select {M} {whole}, {M} zeroinitializer, {M} {near}"), REFUSED, out)


@function("MOD")
def _mod(k, x, y):
    """The exact remainder, with the sign of the divisor."""
    a, b = k.strict(k.eval(x)), k.strict(k.eval(y))
    size, step = c.Val(intrinsic(k, FABS, a), a.kinds), c.Val(intrinsic(k, FABS, b), b.kinds)
    q = k.op(f"call {V} @llvm.trunc.v{LANES}f64({V} {k.op(f'fdiv {V} {size.ssa}, {step.ssa}')})")
    huge = k.op(f"fcmp ogt {V} {q}, {splat(2.0**40)}")
    # The rounded quotient can be one too high or too low; the fused step below is exact either way.
    r = k.op(f"call {V} @llvm.fma.v{LANES}f64({V} {k.op(f'fneg {V} {q}')}, {V} {step.ssa}, {V} {size.ssa})")
    low = k.op(f"fcmp olt {V} {r}, zeroinitializer")
    r = k.op(f"select {M} {low}, {V} {k.op(f'fadd {V} {r}, {step.ssa}')}, {V} {r}")
    high = k.op(f"fcmp oge {V} {r}, {step.ssa}")
    r = k.op(f"select {M} {high}, {V} {k.op(f'fsub {V} {r}, {step.ssa}')}, {V} {r}")
    down_a, down_b = (k.op(f"fcmp olt {V} {v.ssa}, zeroinitializer") for v in (a, b))
    turn = k.op(f"and {M} {k.op(f'xor {M} {down_a}, {down_b}')}, {k.op(f'fcmp one {V} {r}, zeroinitializer')}")
    r = k.op(f"select {M} {turn}, {V} {k.op(f'fsub {V} {step.ssa}, {r}')}, {V} {r}")
    r = k.op(f"select {M} {down_b}, {V} {k.op(f'fsub {V} zeroinitializer, {r}')}, {V} {r}")
    out = k.when(huge, REFUSED, c.Val(r, c.NUM))
    zero = k.op(f"fcmp oeq {V} {b.ssa}, zeroinitializer")
    return k.carry(k.when(zero, "#DIV/0!", out).ssa, a, b, kinds=c.NUM | c.ERR)


def rounding(mode):
    def f(k, x, digits=("num", 0.0)):
        v, d = k.strict(k.eval(x)), math.trunc(float(f"{k.fixed(digits, 'a number of decimal places'):.15g}"))
        if not -18 <= d <= 22:
            raise Unsupported("rounding to very many places")
        up, down = splat(10.0 ** max(d, 0)), splat(10.0 ** max(-d, 0))
        return c.Val(k.op(f"call {V} @round({V} {v.ssa}, i64 {d}, {V} {up}, {V} {down}, i64 {mode})"), v.kinds | c.ERR)
    return f


FUNCTIONS["ROUND"], FUNCTIONS["ROUNDUP"], FUNCTIONS["ROUNDDOWN"], FUNCTIONS["TRUNC"] = rounding(0), rounding(1), rounding(2), rounding(2)


# --- lists ------------------------------------------------------------------------------------------------------------


@function("SUM")
def _sum(k, *args):
    return k.total(v for v, _ in k.numbers(args))


@function("COUNT")
def _count(k, *args):
    masks = []
    for n in args:
        for v in [k.number(k.eval(n))] if k.area(n) is None else k.cells(n):
            v = k.finite(v)
            if v.kinds & c.NUM:
                masks.append(None if v.kinds == c.NUM else k.op(f"fcmp ord {V} {v.ssa}, zeroinitializer"))
    return k.tally(masks)


@function("COUNTA")
def _counta(k, *args):
    return k.const(float(sum(1 for n in args for _ in ([0] if k.area(n) is None else k.cells(n)))))


@function("AVERAGE")
def _average(k, *args):
    found = list(k.numbers(args))
    return k.arithmetic("/", k.total([v for v, _ in found]), k.tally([m for _, m in found]))


@function("SUMSQ")
def _sumsq(k, *args):
    return k.total([k.arithmetic("*", v, v) for v, _ in k.numbers(args)])


@function("PRODUCT")
def _product(k, *args):
    acc = None
    for v, mask in k.numbers(args):
        if mask:
            raise Unsupported("PRODUCT over values of changing type")
        acc = v if acc is None else k.arithmetic("*", acc, v)
    return acc or k.const(0.0)


def extreme(test, worst):
    def f(k, *args):
        acc, found = None, list(k.numbers(args))
        for v, mask in found:
            v = k.finite(v)
            if mask:  # an infinity that loses to every number stands in for a text
                v = c.Val(k.op(f"select {M} {mask}, {V} {v.ssa}, {V} splat (double {c.hexa(worst)})"), v.kinds)
            if acc is None:
                acc = v
                continue
            better = k.op(f"fcmp {test} {V} {acc.ssa}, {v.ssa}")
            out = k.op(f"select {M} {better}, {V} {acc.ssa}, {V} {v.ssa}")
            acc = k.carry(out, acc, v)
        if found and all(mask for _, mask in found):
            none = k.op(f"fcmp oeq {V} {acc.ssa}, splat (double {c.hexa(worst)})")
            acc = c.Val(k.op(f"select {M} {none}, {V} zeroinitializer, {V} {acc.ssa}"), acc.kinds)
        return acc or k.const(0.0)
    return f


FUNCTIONS["MIN"], FUNCTIONS["MAX"] = extreme("olt", math.inf), extreme("ogt", -math.inf)


@function("SUBTOTAL")
def _subtotal(k, code, *areas):
    names = {1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV", 8: "STDEVP", 9: "SUM", 10: "VAR", 11: "VARP"}
    n = int(k.fixed(code, "a kind of subtotal"))
    if n % 100 not in names or n not in (n % 100, 100 + n % 100):
        return k.const(ExcelError("#VALUE!"))
    kept = []
    for a in areas:
        for row in k.grid(a):
            for sheet, r, q in row:
                if k.g.book.sheets[sheet].filtered:
                    raise Unsupported("SUBTOTAL on a sheet with hidden rows")
                cell = k.g.cell((sheet, r, q))
                if cell and cell.formula and any(m[0] == "call" and m[1] == "SUBTOTAL" for m in c.walk(cell.formula)):
                    continue  # Excel leaves out other subtotals
                if cell or (sheet, r, q) in k.g.inputs:
                    kept.append(("ref", sheet, (True, r), (True, q)))
    if not kept:
        return k.const(ExcelError("#DIV/0!") if n % 100 in (1, 7, 8, 10, 11) else 0.0)
    return FUNCTIONS[names[n % 100]](k, *kept)


def spread(sample, root):
    def f(k, *args):
        found = list(k.numbers(args))
        if any(m for _, m in found):
            raise Unsupported("a deviation over values of changing type")
        n = len(found) - sample
        if n <= 0:
            return k.const(ExcelError("#DIV/0!"))
        mean = k.arithmetic("/", k.total([v for v, _ in found]), k.const(float(len(found))))
        parts = [k.arithmetic("-", v, mean) for v, _ in found]
        out = k.arithmetic("/", k.total([k.arithmetic("*", d, d) for d in parts]), k.const(float(n)))
        return c.Val(intrinsic(k, "sqrt", k.finite(out)), out.kinds | c.ERR) if root else out
    return f


for _names, _args in ((("STDEV", "STDEV.S"), (1, True)), (("STDEVP", "STDEV.P"), (0, True)), (("VAR", "VAR.S"), (1, False)), (("VARP", "VAR.P"), (0, False))):
    function(*_names)(spread(*_args))


def array(k, n):
    """(rows, columns, value at) for an argument that is worked out element by element."""
    if n[0] in ("paren", "pos"):
        return array(k, n[1])
    if k.area(n) is not None:
        keys = k.grid(n, clip=False)
        return len(keys), len(keys[0]), lambda r, q: k.read(keys[r][q])
    if n[0] == "bin":
        (r1, c1, f), (r2, c2, g) = array(k, n[2]), array(k, n[3])
        if (r1 != r2 and 1 not in (r1, r2)) or (c1 != c2 and 1 not in (c1, c2)):
            raise Unsupported("arrays of different shapes")
        return max(r1, r2), max(c1, c2), lambda r, q: k.binary(n[1], f(min(r, r1 - 1), min(q, c1 - 1)), g(min(r, r2 - 1), min(q, c2 - 1)))
    if n[0] == "neg":
        rows, cols, f = array(k, n[1])
        return rows, cols, lambda r, q: k.arithmetic("-", k.const(0.0), f(r, q))
    if any(k.area(m) is not None and k.area(m)[1:3] != k.area(m)[3:5] for m in c.walk(n) if m[0] in ("range", "name")):
        raise Unsupported("an array calculation inside SUMPRODUCT")
    return 1, 1, lambda r, q: k.eval(n)


@function("SUMPRODUCT")
def _sumproduct(k, *args):
    grids = [array(k, n) for n in args]
    rows, cols = grids[0][:2]
    if any(g[:2] != (rows, cols) for g in grids):
        return k.const(ExcelError("#VALUE!"))
    terms = []
    for r in range(rows):
        for q in range(cols):
            vals = [g[2](r, q) for g in grids]
            if any((v.kinds & c.TEXT or c.mixed(v)) and not v.is_const for v in vals):
                raise Unsupported("SUMPRODUCT over values of changing type")
            # Texts, logicals and empty cells count as 0.
            if any(v.kinds & (c.TEXT | c.BOOL | c.BLANK) and not v.kinds & c.ERR for v in vals):
                vals = [v for v in vals if v.kinds & c.ERR]
                if vals:
                    raise Unsupported("SUMPRODUCT over errors")
                continue
            acc = vals[0]
            for v in vals[1:]:
                acc = k.arithmetic("*", acc, v)
            terms.append(acc)
    return k.total(terms)


def criterion(k, n):
    """A test for SUMIF and its relatives: value -> mask, or None for never."""
    v = k.eval(n)
    op, target = "=", v
    if v.is_const and v.kinds == c.TEXT:
        op, body = re.fullmatch(r"(<=|>=|<>|<|>|=)?(.*)", v.const, re.S).groups()
        if any(ch in body for ch in "*?~") or not body:
            raise Unsupported("a condition with wildcards or for empty cells")
        try:
            number = c.text_to_number(body)
        except Unsupported:
            number = None
        if number is None or isinstance(number, ExcelError):
            if op not in (None, "=", "<>"):
                raise Unsupported("a condition that orders texts")
            target = k.const(body)
        else:
            target = k.const(number)
        op = op or "="
    elif v.kinds & (c.BLANK | c.BOOL) or v.kinds & c.TEXT and v.kinds & c.NUM:
        raise Unsupported("a condition of this type")
    target = k.finite(target)

    def test(x):
        x = k.finite(x)
        if c.mixed(x):
            raise Unsupported("a condition on values of changing type")
        if x.kinds & c.BLANK:
            if x.is_const:
                return "splat (i1 true)" if op == "<>" else None
            raise Unsupported("a condition on values that may be empty")
        if x.kinds & c.TEXT and target.kinds & c.NUM and op in ("=", "<>"):
            # Here, unlike in a comparison, the text "12" equals the number 12.
            if not x.is_const:
                raise Unsupported("a condition on values of changing type")
            try:
                x = k.const(c.text_to_number(x.const))
            except Unsupported:
                if any(ch.isdigit() for ch in x.const):
                    raise
        if not x.kinds & target.kinds & (c.NUM | c.TEXT):
            return "splat (i1 true)" if op == "<>" else None
        if op not in ("=", "<>") and x.kinds & c.TEXT:
            raise Unsupported("a condition on values of changing type")
        clean = [c.Val(w.ssa, w.kinds & ~c.ERR, w.const, w.texts, w.mask, w.is_const) for w in (x, target)]
        out = k.compare("=" if op == "<>" else op, *clean).mask
        return k.op(f"xor {M} {out}, splat (i1 true)") if op == "<>" else out
    return test


def _where(k, pairs, shape):
    """For each position, the mask of lanes where every condition holds, or None for never."""
    tests = []
    for area, cond in pairs:
        keys = [key for row in k.grid(area, clip=False) for key in row]
        if len(keys) != shape:
            raise Unsupported("condition ranges of different sizes")
        tests.append((keys, criterion(k, cond)))
    for i in range(shape):
        acc = "splat (i1 true)"
        for keys, test in tests:
            m = test(k.read(keys[i]))
            if m is None:
                acc = None
                break
            acc = m if acc == "splat (i1 true)" else k.op(f"and {M} {acc}, {m}")
        yield acc


def _bounded(k, *areas):
    """The same ranges cut to the rows and columns in use on any of their sheets."""
    boxes = [k.area(n) for n in areas]
    if None in boxes:
        raise Unsupported("a computed range")
    rows = min(max(max(1, min(b[3], k.g.book.sheets[b[0]].rows) - b[1] + 1) for b in boxes), boxes[0][3] - boxes[0][1] + 1)
    cols = min(max(max(1, min(b[4], k.g.book.sheets[b[0]].cols) - b[2] + 1) for b in boxes), boxes[0][4] - boxes[0][2] + 1)
    out = [("range", b[0], (True, b[1]), (True, b[2]), (True, b[1] + rows - 1), (True, b[2] + cols - 1)) for b in boxes]
    return out, rows * cols


def _conditional(k, values, pairs):
    areas, size = _bounded(k, values, *[a for a, _ in pairs])
    keys = [key for row in k.grid(areas[0], clip=False) for key in row]
    terms, masks = [], []
    for key, m in zip(keys, _where(k, list(zip(areas[1:], [p[1] for p in pairs])), size)):
        if m is None:
            continue
        v = k.read(key)
        if v.kinds & (c.TEXT | c.BOOL | c.BLANK):
            if v.is_const or v.kinds == c.BOOL:
                continue
            raise Unsupported("a conditional sum over values of changing type")
        terms.append(c.Val(k.op(f"select {M} {m}, {V} {v.ssa}, {V} zeroinitializer"), v.kinds))
        masks.append(m)
    return k.total(terms), masks


@function("SUMIF")
def _sumif(k, area, cond, values=None):
    return _conditional(k, values or area, [(area, cond)])[0]


@function("SUMIFS")
def _sumifs(k, values, *rest):
    return _conditional(k, values, list(zip(rest[::2], rest[1::2])))[0]


@function("AVERAGEIF")
def _averageif(k, area, cond, values=None):
    total, masks = _conditional(k, values or area, [(area, cond)])
    return k.arithmetic("/", total, k.tally(masks))


@function("COUNTIF", "COUNTIFS")
def _countif(k, *rest):
    pairs = list(zip(rest[::2], rest[1::2]))
    areas, size = _bounded(k, *[a for a, _ in pairs])
    return k.tally([m for m in _where(k, list(zip(areas, [p[1] for p in pairs])), size) if m])


# --- lookups ----------------------------------------------------------------------------------------------------------


def _line(k, n):
    keys = k.grid(n)
    if len(keys) > 1 and len(keys[0]) > 1:
        raise Unsupported("a search in more than one row and column")
    return [key for row in keys for key in row]


@function("MATCH")
def _match(k, x, area, mode=("num", 1.0)):
    kind = k.fixed(mode, "a kind of match")
    return k.match(k.eval(x), _line(k, area), (kind > 0) - (kind < 0))


@function("INDEX")
def _index(k, area, row, col=None):
    box = k.area(area)
    if box is None:
        raise Unsupported("INDEX into a computed range")
    sheet, r1, c1, r2, c2 = box
    if col is None and r1 == r2:
        row, col = ("num", 1.0), row
    r = k.whole(k.eval(row)) if row[0] != "missing" else k.const(0.0)
    q = k.whole(k.eval(col)) if col not in (None, MISSING) else k.const(1.0 if c1 == c2 else 0.0)
    for v, one in ((r, r1 == r2), (q, c1 == c2)):
        if v.is_const and v.const == 0 and not one:
            raise Unsupported("INDEX of a whole row or column")
    r, q = (k.const(1.0) if v.is_const and v.const == 0 else v for v in (r, q))
    rows, cols = k.g.filled(box)
    size = [len(rows), len(cols)]
    empty = k.const(None)

    def cell(i, j):
        return k.result(k.read((sheet, r1 + i, c1 + j))) if i < size[0] and j < size[1] else k.result(empty)
    if (r2 - r1 + 1 > size[0] or c2 - c1 + 1 > size[1]) and not (r.is_const and q.is_const):
        raise Unsupported("INDEX into cells past the used part of the sheet")

    def across(i):
        return lambda: guard(k, q, k.pick(q, [lambda j=j: cell(i, j) for j in range(c2 - c1 + 1)] if not q.is_const else _Lazy(c2 - c1 + 1, lambda j: cell(i, j)), "#REF!"))
    return guard(k, r, k.pick(r, _Lazy(r2 - r1 + 1, lambda i: across(i)()), "#REF!"))


class _Lazy:
    """A list of thunks made on demand, so that a constant index into a long range costs one cell."""

    def __init__(self, n, f):
        self.n, self.f = n, f

    def __len__(self):
        return self.n

    def __getitem__(self, i):
        if i >= self.n:
            raise IndexError
        return lambda: self.f(i)


def guard(k, index, v):
    """Index 0 means a whole row or column, which one cell cannot hold: refuse in that lane."""
    if index.is_const:
        return k.const(ExcelError("#VALUE!")) if index.kinds == c.NUM and index.const < 0 else v
    below = k.op(f"fcmp olt {V} {index.ssa}, zeroinitializer")
    v = c.Val(k.op(f"select {M} {below}, {V} {error_const('#VALUE!')}, {V} {v.ssa}"), v.kinds | c.ERR, texts=v.texts)
    zero = k.op(f"fcmp oeq {V} {index.ssa}, zeroinitializer")
    return c.Val(k.op(f"select {M} {zero}, {V} {error_const(REFUSED)}, {V} {v.ssa}"), v.kinds | c.ERR, texts=v.texts)


def _table(k, x, area, offset, approx, by_row):
    keys = k.grid(area)
    keys = [list(line) for line in zip(*keys)] if by_row else keys
    at = int(k.fixed(offset, "a lookup column"))
    if at < 1:
        return k.const(ExcelError("#VALUE!"))
    box = k.area(area)
    mode = 1 if approx is None else int(k.condition_const(approx))
    position = k.match(k.eval(x), [line[0] for line in keys], mode)
    if at > (box[3] - box[1] if by_row else box[4] - box[2]) + 1:  # Excel looks first: not finding x is #N/A even so
        return k.pick(position, [lambda: k.const(ExcelError("#REF!"))] * len(keys), "#N/A")
    choices = [lambda key=(line[at - 1] if at <= len(line) else None): k.result(k.read(key) if key else k.const(None)) for line in keys]
    return k.pick(position, choices, "#N/A")


def _condition_const(self, n):
    v = self.const(False) if n[0] == "missing" else self.eval(n)
    if not v.is_const or v.kinds & (c.TEXT | c.ERR):
        raise Unsupported("a kind of lookup that changes")
    return bool(v.const)


c.Compiler.condition_const = _condition_const


@function("VLOOKUP")
def _vlookup(k, x, area, col, approx=None):
    return _table(k, x, area, col, approx, False)


@function("HLOOKUP")
def _hlookup(k, x, area, row, approx=None):
    return _table(k, x, area, row, approx, True)


@function("LOOKUP")
def _lookup(k, x, area, result):
    keys, out = _line(k, area), _line(k, result)
    if len(keys) != len(out):
        raise Unsupported("LOOKUP with ranges of different sizes")
    return k.pick(k.match(k.eval(x), keys, 1), [lambda key=key: k.result(k.read(key)) for key in out], "#N/A")


@function("ROW")
def _row(k, n=None):
    return k.const(float(k.home[1] if n is None else k.area(n)[1]))


@function("COLUMN")
def _column(k, n=None):
    return k.const(float(k.home[2] if n is None else k.area(n)[2]))


@function("CONCATENATE")
def _concatenate(k, *parts):
    acc = k.const("")
    for n in parts:
        acc = k.binary("&", acc, k.eval(n))
    return acc


# --- dates (whole days since 1900; each part is exact integer arithmetic on doubles) ----------------------------------


def _day(k, n):
    if k.g.book.from_1904:
        raise Unsupported("dates counted from 1904")
    v = k.whole(k.eval(n))
    # Before March 1900 Excel counts a 29 February that never was.
    low = k.op(f"fcmp olt {V} {v.ssa}, {splat(61.0)}")
    high = k.op(f"fcmp ogt {V} {v.ssa}, {splat(2958465.0)}")
    return k.when(k.op(f"or {M} {low}, {high}"), REFUSED, v)


def _ymd(k, n):
    """Year, month and day of a serial number, by the usual count of days from 1 March 0000."""
    def whole(v, d):
        return floor(k, k.arithmetic("/", v, k.const(float(d))))

    def add(v, x):
        return k.arithmetic("+", v, k.const(float(x)))

    def times(v, x):
        return k.arithmetic("*", v, k.const(float(x)))

    def minus(a, b):
        return k.arithmetic("-", a, b)
    z = add(_day(k, n), 693899)  # serial 0 is 30 December 1899
    era = whole(z, 146097)
    doe = minus(z, times(era, 146097))
    yoe = whole(minus(k.arithmetic("+", minus(doe, whole(doe, 1460)), whole(doe, 36524)), whole(doe, 146096)), 365)
    doy = minus(doe, minus(k.arithmetic("+", times(yoe, 365), whole(yoe, 4)), whole(yoe, 100)))
    mp = whole(add(times(doy, 5), 2), 153)
    day = add(minus(doy, whole(add(times(mp, 153), 2), 5)), 1)
    late = k.op(f"fcmp oge {V} {mp.ssa}, {splat(10.0)}")
    month = k.select(late, add(mp, -9), add(mp, 3))
    year = k.arithmetic("+", k.arithmetic("+", yoe, times(era, 400)), k.select(late, k.const(1.0), k.const(0.0)))
    return year, month, day


for _i, _part in enumerate(("YEAR", "MONTH", "DAY")):
    function(_part)(lambda k, n, i=_i: k.finite(_ymd(k, n)[i]))


def _serial(k, year, month, day):
    """The serial number of a day; the month may run past 12 or below 1."""
    if k.g.book.from_1904:
        raise Unsupported("dates counted from 1904")
    def whole(v, d):
        return floor(k, k.arithmetic("/", v, k.const(float(d))))

    def plus(*parts):
        acc = parts[0] if isinstance(parts[0], c.Val) else k.const(float(parts[0]))
        for p in parts[1:]:
            acc = k.arithmetic("+", acc, p if isinstance(p, c.Val) else k.const(float(p)))
        return acc

    def times(v, x):
        return k.arithmetic("*", v, k.const(float(x)))
    months = plus(times(year, 12), month, -3)  # counted from March
    y = whole(months, 12)
    mp = plus(months, times(y, -12))
    days = plus(times(y, 365), whole(y, 4), times(whole(y, 100), -1), whole(y, 400), whole(plus(times(mp, 153), 2), 5), day)
    out = k.finite(plus(days, -693900))
    outside = k.op(f"fcmp olt {V} {out.ssa}, {splat(61.0)}")
    return k.when(outside, REFUSED, out)


@function("DATE")
def _date(k, year, month, day):
    y, m, d = (k.whole(k.eval(n)) for n in (year, month, day))
    old = k.op(f"fcmp olt {V} {y.ssa}, {splat(1900.0)}")
    y = k.when(k.op(f"fcmp olt {V} {y.ssa}, zeroinitializer"), REFUSED, k.select(old, k.arithmetic("+", y, k.const(1900.0)), y))
    return _serial(k, y, m, d)


@function("EOMONTH")
def _eomonth(k, start, months):
    y, m, _ = _ymd(k, start)
    return _serial(k, y, k.arithmetic("+", k.arithmetic("+", m, k.whole(k.eval(months))), k.const(1.0)), k.const(0.0))


@function("EDATE")
def _edate(k, start, months):
    y, m, d = _ymd(k, start)
    to = k.arithmetic("+", m, k.whole(k.eval(months)))
    first = _serial(k, y, to, k.const(1.0))
    last = _serial(k, y, k.arithmetic("+", to, k.const(1.0)), k.const(0.0))
    out = k.arithmetic("+", first, k.arithmetic("-", d, k.const(1.0)))
    return k.carry(k.op(f"select {M} {k.op(f'fcmp olt {V} {out.ssa}, {last.ssa}')}, {V} {out.ssa}, {V} {last.ssa}"), first, last, out)


@function("WEEKDAY")
def _weekday(k, n, kind=("num", 1.0)):
    shift = {1: 6, 2: 5, 3: 5}.get(k.fixed(kind, "a kind of weekday"))
    if shift is None:
        raise Unsupported("this kind of weekday")
    d = k.arithmetic("+", _day(k, n), k.const(float(shift)))
    left = k.arithmetic("-", d, k.arithmetic("*", floor(k, k.arithmetic("/", d, k.const(7.0))), k.const(7.0)))
    return k.finite(left if k.fixed(kind, "") == 3 else k.arithmetic("+", left, k.const(1.0)))


# --- money ------------------------------------------------------------------------------------------------------------


def _annuity(k, rate, periods):
    """rate, growth - 1 and growth, with growth = (1 + rate) ^ periods."""
    r, n = k.strict(k.eval(rate)), k.strict(k.eval(periods))
    r = k.when(k.op(f"fcmp ole {V} {r.ssa}, {splat(-1.0)}"), REFUSED, r) if not (r.is_const and r.const > -1) else r
    steps = k.arithmetic("*", n, k.carry(k.libm("log1p", r), r))
    steps = k.finite(steps)
    # Past e^700 the closed forms below divide one infinity by another, and what Excel does there is not known.
    steps = k.when(k.op(f"fcmp ogt {V} {steps.ssa}, {splat(700.0)}"), REFUSED, steps)
    less = k.carry(k.libm("expm1", steps), steps, kinds=c.NUM | c.INF)
    return r, n, less, k.carry(k.libm("exp", steps), steps, kinds=c.NUM | c.INF)


def _opt(k, n):
    return k.const(0.0) if n is None or n[0] == "missing" else k.strict(k.eval(n))


def _due(k, r, kind):
    """1 + rate when payments fall at the start of a period, else 1."""
    t = _opt(k, kind)
    if not t.is_const:
        raise Unsupported("a payment type that changes")
    return k.arithmetic("+", k.const(1.0), r) if t.const else k.const(1.0)


def _zero_rate(k, r, plain, out):
    if r.is_const and r.kinds == c.NUM:
        return plain() if r.const == 0 else out()
    a, b = plain(), out()
    zero = k.op(f"fcmp oeq {V} {r.ssa}, zeroinitializer")
    return c.Val(k.op(f"select {M} {zero}, {V} {a.ssa}, {V} {b.ssa}"), a.kinds | b.kinds)


def neg(k, v):
    return k.arithmetic("*", v, k.const(-1.0))


@function("PMT")
def _pmt(k, rate, periods, pv, fv=None, kind=None):
    r, n, less, growth = _annuity(k, rate, periods)
    p, f = _opt(k, pv), _opt(k, fv)
    due = _due(k, r, kind)
    if n.is_const and n.const == 0:
        return k.const(ExcelError("#NUM!"))
    if not n.is_const:
        n = k.when(k.op(f"fcmp oeq {V} {n.ssa}, zeroinitializer"), "#NUM!", n)
        less = k.carry(less.ssa, n, kinds=less.kinds)
    def usual():
        top = k.arithmetic("*", k.arithmetic("+", k.arithmetic("*", p, growth), f), r)
        return neg(k, k.arithmetic("/", top, k.arithmetic("*", due, less)))
    return _zero_rate(k, r, lambda: neg(k, k.arithmetic("/", k.arithmetic("+", p, f), n)), usual)


def _saved(k, rate, periods, payment, kind):
    """Growth of 1 over the periods, and of a payment of 1 in each: the arithmetic Excel uses in FV and PV, step by step."""
    r, n = k.strict(k.eval(rate)), k.strict(k.eval(periods))
    r = k.when(k.op(f"fcmp ole {V} {r.ssa}, {splat(-1.0)}"), REFUSED, r) if not (r.is_const and r.const > -1) else r
    growth = k.power(k.arithmetic("+", k.const(1.0), r), n)
    share = k.arithmetic("/", k.arithmetic("-", growth, k.const(1.0)), r) if not (r.is_const and r.const == 0) else n
    return r, n, growth, k.arithmetic("*", _opt(k, payment), k.arithmetic("*", share, _due(k, r, kind)))


@function("FV")
def _fv(k, rate, periods, payment, pv=None, kind=None):
    r, n, growth, paid = _saved(k, rate, periods, payment, kind)
    p, m = _opt(k, pv), _opt(k, payment)
    return _zero_rate(k, r, lambda: neg(k, k.arithmetic("+", p, k.arithmetic("*", m, n))), lambda: neg(k, k.arithmetic("+", k.arithmetic("*", p, growth), paid)))


@function("PV")
def _pv(k, rate, periods, payment, fv=None, kind=None):
    r, n, growth, paid = _saved(k, rate, periods, payment, kind)
    f, m = _opt(k, fv), _opt(k, payment)
    huge = k.op(f"fcmp ogt {V} {growth.ssa}, {splat(1e300)}") if not growth.is_const else "zeroinitializer"

    def usual():
        return k.when(huge, REFUSED, neg(k, k.arithmetic("/", k.arithmetic("+", f, paid), growth)))
    return _zero_rate(k, r, lambda: neg(k, k.arithmetic("+", f, k.arithmetic("*", m, n))), usual)


def _split(interest):
    def f(k, rate, period, periods, pv, fv=None, kind=None):
        """The part of a payment that pays back the loan, or the rest, which is interest.

        The first part grows by the rate each period, so it follows from the period alone:
        -(pv + fv) * rate * (1 + rate)^(period - 1 - periods) / (1 - (1 + rate)^-periods).
        """
        if not (_opt(k, kind).is_const and _opt(k, kind).const == 0):
            raise Unsupported("IPMT or PPMT with payments at the start of a period")
        pay = _pmt(k, rate, periods, pv, fv)
        r, _, _, growth = _annuity(k, rate, ("bin", "-", ("bin", "-", period, ("num", 1.0)), periods))
        n, less = _annuity(k, rate, ("neg", periods))[1:3]
        lent = k.arithmetic("+", _opt(k, pv), _opt(k, fv))
        part = _zero_rate(k, r, lambda: k.arithmetic("/", lent, n), lambda: k.arithmetic("/", k.arithmetic("*", k.arithmetic("*", lent, r), growth), less))
        out = k.arithmetic("-", pay, part) if interest else part
        at, end = k.strict(k.eval(period)), k.strict(k.eval(periods))
        outside = k.op(f"or {M} {k.op(f'fcmp olt {V} {at.ssa}, {splat(1.0)}')}, {k.op(f'fcmp ogt {V} {at.ssa}, {end.ssa}')}")
        return k.when(outside, "#NUM!", out)
    return f


FUNCTIONS["IPMT"], FUNCTIONS["PPMT"] = _split(True), _split(False)


@function("NPV")
def _npv(k, rate, *flows):
    r = k.strict(k.eval(rate))
    step = k.arithmetic("+", k.const(1.0), r)
    acc, factor = k.const(0.0), k.const(1.0)
    for v, mask in k.numbers(flows):
        if mask:
            raise Unsupported("NPV over values of changing type")
        factor = k.arithmetic("*", factor, step)
        acc = k.arithmetic("+", acc, k.arithmetic("/", v, factor))
    return acc


@function("IRR")
def _irr(k, area, guess=("num", 0.1)):
    """Newton's method from the guess, as Excel does, on the polynomial in x = 1 / (1 + rate)."""
    flows = []
    for v, mask in k.numbers([area]):
        if mask:
            raise Unsupported("IRR over values of changing type")
        flows.append(k.finite(v))
    if len(flows) < 2:
        return k.const(ExcelError("#NUM!"))
    x = splat(1 / (1 + k.fixed(guess, "a first guess")))
    for _ in range(24):
        value, slope = flows[-1].ssa, "zeroinitializer"
        for v in reversed(flows[:-1]):
            slope = k.op(f"fadd {V} {k.op(f'fmul {V} {slope}, {x}')}, {value}")
            value = k.op(f"fadd {V} {k.op(f'fmul {V} {value}, {x}')}, {v.ssa}")
        step = k.op(f"fdiv {V} {value}, {slope}")
        x = k.op(f"fsub {V} {x}, {step}")
    size = k.op(f"call {V} @llvm.fabs.v{LANES}f64({V} {step})")
    settled = k.op(f"fcmp olt {V} {size}, {splat(1e-10)}")
    sane = k.op(f"fcmp ogt {V} {x}, {splat(1e-3)}")
    good = k.op(f"and {M} {settled}, {sane}")
    rate = k.op(f"fsub {V} {k.op(f'fdiv {V} {splat(1.0)}, {x}')}, {splat(1.0)}")
    never = []
    for test in ("oge", "ole"):
        acc = "splat (i1 true)"
        for v in flows:
            acc = k.op(f"and {M} {acc}, {k.op(f'fcmp {test} {V} {v.ssa}, zeroinitializer')}")
        never.append(acc)
    # Excel gives up in its own way when it finds no rate, so say so rather than guess which error it shows.
    out = k.op(f"select {M} {good}, {V} {rate}, {V} {error_const(REFUSED)}")
    out = k.op(f"select {M} {k.op(f'or {M} {never[0]}, {never[1]}')}, {V} {error_const('#NUM!')}, {V} {out}")
    return k.carry(out, *flows, kinds=c.NUM | c.ERR)
