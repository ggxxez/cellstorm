"""exp and ln in LLVM IR, so that every platform gives the same bits.

Excel computes a fractional power as exp(y ln x). The C libraries of Linux, macOS and Windows differ in the last bit of
exp and ln, so the answer would depend on the machine. Both functions here look up a table and carry the rest in two doubles.
Their error stays below 0.51 units in the last place, which gives the nearest double in about 99.9% of cases.
The tables are computed on import with 60-digit decimals.
"""
from __future__ import annotations

import math
import struct
from decimal import Decimal, localcontext

SLICES = 128  # table entries for each function
START = 0x3FE6 << 48  # the bits of 0.6875: ln works on a significand between this and twice this


def _double(bits: int) -> float:
    return struct.unpack("<d", struct.pack("<Q", bits))[0]


def _hex(x: float) -> str:
    return f"0x{struct.unpack('<Q', struct.pack('<d', x))[0]:016X}"


def _pair(d: Decimal) -> tuple[float, float]:
    """Two doubles whose sum is d to about 106 bits."""
    return float(d), float(d - Decimal(float(d)))


def _table(name: str, values) -> str:
    return f"@{name} = private constant [{SLICES} x double] [{', '.join(f'double {_hex(v)}' for v in values)}]"


def source(lanes: int) -> str:
    v, i64 = f"<{lanes} x double>", f"<{lanes} x i64>"

    def splat(x: float) -> str:
        return f"splat (double {_hex(x)})"

    def look_up(out: str, table: str, index: str) -> str:
        """Read one table entry per lane."""
        lines, last = [], "poison"
        for i in range(lanes):
            lines += [f"  %{out}.i{i} = extractelement {i64} {index}, i32 {i}",
                      f"  %{out}.p{i} = getelementptr double, ptr @{table}, i64 %{out}.i{i}",
                      f"  %{out}.x{i} = load double, ptr %{out}.p{i}"]
            now = f"%{out}" if i == lanes - 1 else f"%{out}.v{i}"
            lines.append(f"  {now} = insertelement {v} {last}, double %{out}.x{i}, i32 {i}")
            last = now
        return "\n".join(lines)

    def polynomial(out: str, x: str, coefficients) -> str:
        """Horner's rule with fused steps; the first coefficient belongs to the highest power."""
        lines, last = [], splat(coefficients[0])
        for i, c in enumerate(coefficients[1:]):
            now = f"%{out}" if i == len(coefficients) - 2 else f"%{out}.h{i}"
            lines.append(f"  {now} = call {v} @llvm.fma.v{lanes}f64({v} {last}, {v} {x}, {v} {splat(c)})")
            last = now
        return "\n".join(lines)

    with localcontext() as c:
        c.prec = 60
        ln2 = Decimal(2).ln()
        powers = [_pair((ln2 * i / SLICES).exp()) for i in range(SLICES)]
        step_high, step_low = _pair(ln2 / SLICES)
        steps = float(SLICES / ln2)
        inverses = []
        for i in range(SLICES):
            middle = _double(START + (i << 45) + (1 << 44))
            # Next to 1 the inverse is 1, so that ln keeps its relative accuracy where it is almost 0.
            inverses.append(1.0 if abs(middle - 1) < 0.005 else round(512 / middle) / 512)
        logs = [_pair(-Decimal(x).ln()) for x in inverses]
        # The leading part of ln 2 ends in 11 zero bits, so a whole number times it is exact.
        ln2_high = _double(struct.unpack("<Q", struct.pack("<d", float(ln2)))[0] & ~0x7FF)
        ln2_low = float(ln2 - Decimal(ln2_high))

    return f"""
{_table("exp_high", [p[0] for p in powers])}
{_table("exp_low", [p[1] for p in powers])}
{_table("inverse", inverses)}
{_table("log_high", [p[0] for p in logs])}
{_table("log_low", [p[1] for p in logs])}
declare {v} @llvm.fma.v{lanes}f64({v}, {v}, {v})
declare {v} @llvm.rint.v{lanes}f64({v})

; ln x for positive normal x. A NaN comes back as it is.
define internal {v} @v_log({v} %x) noinline {{
  %b = bitcast {v} %x to {i64}
  %t = sub {i64} %b, splat (i64 {START})
  %s = lshr {i64} %t, splat (i64 45)
  %i = and {i64} %s, splat (i64 {SLICES - 1})
  %k = ashr {i64} %t, splat (i64 52)
  %kb = shl {i64} %k, splat (i64 52)
  %zb = sub {i64} %b, %kb
  %z = bitcast {i64} %zb to {v}
  %kf = sitofp {i64} %k to {v}
{look_up("inv", "inverse", "%i")}
{look_up("lh", "log_high", "%i")}
{look_up("ll", "log_low", "%i")}
  ; z * inv = 1 + r + rl exactly, and ln(1 + r + rl) = ln(1 + r) + rl (1 - r) as closely as needed
  %p = fmul {v} %z, %inv
  %np = fneg {v} %p
  %rl = call {v} @llvm.fma.v{lanes}f64({v} %z, {v} %inv, {v} %np)
  %r = fsub {v} %p, {splat(1.0)}
  %kh = fmul {v} %kf, {splat(ln2_high)}
  %kl = fmul {v} %kf, {splat(ln2_low)}
  ; a + e1 = kh + lh, then c + e2 = a + r, both exactly
  %a = fadd {v} %kh, %lh
  %a1 = fsub {v} %a, %kh
  %a2 = fsub {v} %a, %a1
  %a3 = fsub {v} %kh, %a2
  %a4 = fsub {v} %lh, %a1
  %e1 = fadd {v} %a3, %a4
  %c = fadd {v} %a, %r
  %c1 = fsub {v} %c, %a
  %c2 = fsub {v} %c, %c1
  %c3 = fsub {v} %a, %c2
  %c4 = fsub {v} %r, %c1
  %e2 = fadd {v} %c3, %c4
{polynomial("q", "%r", [1 / 9, -1 / 8, 1 / 7, -1 / 6, 1 / 5, -1 / 4, 1 / 3, -1 / 2])}
  %r2 = fmul {v} %r, %r
  %q1 = fmul {v} %q, %r2
  %l1 = fadd {v} %kl, %ll
  %nr = fneg {v} %r
  %rl1 = call {v} @llvm.fma.v{lanes}f64({v} %nr, {v} %rl, {v} %rl)
  %l2 = fadd {v} %l1, %rl1
  %l3 = fadd {v} %l2, %e1
  %l4 = fadd {v} %l3, %e2
  %l5 = fadd {v} %l4, %q1
  %y = fadd {v} %c, %l5
  %nan = fcmp uno {v} %x, %x
  %out = select <{lanes} x i1> %nan, {v} %x, {v} %y
  ret {v} %out
}}

; e^x. Overflow gives infinity, and a result below the smallest normal number gives 0.
define internal {v} @v_exp({v} %x) noinline {{
  %high = fcmp ogt {v} %x, {splat(math.log(1.7976931348623157e308))}
  %low = fcmp olt {v} %x, {splat(math.log(2.2250738585072014e-308))}
  %nan = fcmp uno {v} %x, %x
  %off0 = or <{lanes} x i1> %high, %low
  %off = or <{lanes} x i1> %off0, %nan
  %u = select <{lanes} x i1> %off, {v} zeroinitializer, {v} %x
  %w = fmul {v} %u, {splat(steps)}
  %kf = call {v} @llvm.rint.v{lanes}f64({v} %w)
  %nk = fneg {v} %kf
  %r0 = call {v} @llvm.fma.v{lanes}f64({v} %nk, {v} {splat(step_high)}, {v} %u)
  %r = call {v} @llvm.fma.v{lanes}f64({v} %nk, {v} {splat(step_low)}, {v} %r0)
  %k = fptosi {v} %kf to {i64}
  %i = and {i64} %k, splat (i64 {SLICES - 1})
  %e = ashr {i64} %k, splat (i64 {SLICES.bit_length() - 1})
{look_up("th", "exp_high", "%i")}
{look_up("tl", "exp_low", "%i")}
{polynomial("q", "%r", [1 / 720, 1 / 120, 1 / 24, 1 / 6, 1 / 2])}
  %r2 = fmul {v} %r, %r
  %m = call {v} @llvm.fma.v{lanes}f64({v} %q, {v} %r2, {v} %r)
  %s = call {v} @llvm.fma.v{lanes}f64({v} %th, {v} %m, {v} %tl)
  %y = fadd {v} %th, %s
  ; times 2^e, in two steps because 2^1024 is no double
  %e1 = ashr {i64} %e, splat (i64 1)
  %e2 = sub {i64} %e, %e1
  %f1 = add {i64} %e1, splat (i64 1023)
  %f2 = add {i64} %e2, splat (i64 1023)
  %g1 = shl {i64} %f1, splat (i64 52)
  %g2 = shl {i64} %f2, splat (i64 52)
  %h1 = bitcast {i64} %g1 to {v}
  %h2 = bitcast {i64} %g2 to {v}
  %y1 = fmul {v} %y, %h1
  %y2 = fmul {v} %y1, %h2
  %o1 = select <{lanes} x i1> %high, {v} splat (double 0x7FF0000000000000), {v} %y2
  %o2 = select <{lanes} x i1> %low, {v} zeroinitializer, {v} %o1
  %out = select <{lanes} x i1> %nan, {v} %x, {v} %o2
  ret {v} %out
}}
"""
