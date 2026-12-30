"""LLVM IR for Excel's own number rules. Every function works on one vector of LANES scenarios.

The rules were established by the MIT-licensed Spreadsheet Accuracy Suite, which asked Excel itself:
https://github.com/MacJedi42/Spreadsheet-Accuracy-Suite (EXCEL-BEHAVIOUR.md).

A value is a double. Errors and texts are quiet NaNs with a payload, so arithmetic carries errors along for free:
    0x7FF8_0000_0000_00ee   error number ee
    0x7FFA_0000_0000_000b   FALSE or TRUE, but only in a value that can also be a number; elsewhere 0.0 and 1.0
    0x7FFC_cccc_cccc_vvvv   text; c is the same for texts that differ only in case
"""
from __future__ import annotations

import struct

from .elementary import source
from .formula import ERRORS

LANES = 8
V, M = f"<{LANES} x double>", f"<{LANES} x i1>"
I64 = f"<{LANES} x i64>"
REFUSED = "#UNSUPPORTED!"  # not an Excel error: this lane met a case the compiler does not reproduce
CODES = {e: i + 1 for i, e in enumerate((*ERRORS, REFUSED))}
ERROR_BITS, BOOL_BITS, TEXT_BITS = 0x7FF8 << 48, 0x7FFA << 48, 0x7FFC << 48


def hexa(x: float) -> str:
    return f"0x{struct.unpack('<Q', struct.pack('<d', x))[0]:016X}"


def splat(x: float) -> str:
    return f"splat (double {hexa(x)})"


def splat_bits(bits: int) -> str:
    return f"splat (double 0x{bits:016X})"


def error_const(code: str) -> str:
    return splat_bits(ERROR_BITS | CODES[code])


def _err(code: str) -> str:
    return f"0x{ERROR_BITS | CODES[code]:016X}"


def _per_lane(name: str, scalar: str, arity: int, extra: str = "", pass_extra: str = "", attrs: str = "noinline") -> str:
    """A vector function that calls a scalar one for each lane."""
    params = ", ".join([f"{V} %a{k}" for k in range(arity)] + ([extra] if extra else []))
    out, acc = [f"define internal {V} @{name}({params}) {attrs} {{"], "poison"
    for i in range(LANES):
        for k in range(arity):
            out.append(f"  %x{k}.{i} = extractelement {V} %a{k}, i32 {i}")
        args = ", ".join([f"double %x{k}.{i}" for k in range(arity)] + ([pass_extra] if pass_extra else []))
        out.append(f"  %r.{i} = call double @{scalar}({args})")
        out.append(f"  %v.{i} = insertelement {V} {acc}, double %r.{i}, i32 {i}")
        acc = f"%v.{i}"
    return "\n".join([*out, f"  ret {V} {acc}", "}"])


_P10D = ", ".join(f"double {hexa(float(10**k))}" for k in range(23))
_P10I = ", ".join(f"i64 {10**k}" for k in range(19))

SOURCE = f"""
@p10 = private constant [23 x double] [{_P10D}]
@p10i = private constant [19 x i64] [{_P10I}]
declare double @cs_digits15(double)
declare double @log10(double)
declare double @pow(double, double)
declare double @expm1(double)
declare double @log1p(double)
declare double @sin(double)
declare double @cos(double)
declare double @tan(double)
declare double @atan(double)
declare double @erfc(double)
declare double @llvm.fabs.f64(double)
declare double @llvm.sqrt.f64(double)
declare double @llvm.floor.f64(double)
declare double @llvm.fma.f64(double, double, double)
declare double @llvm.copysign.f64(double, double)
declare {V} @llvm.fabs.v{LANES}f64({V})
declare {V} @llvm.sqrt.v{LANES}f64({V})
declare {V} @llvm.floor.v{LANES}f64({V})
declare {V} @llvm.trunc.v{LANES}f64({V})
declare {V} @llvm.copysign.v{LANES}f64({V}, {V})

; The first 15 significant digits of |x|, for 1e-7 <= |x| < 1e15, as an integer m with |x| ~ m / 10^k.
define internal {{ i64, i64 }} @digits15(double %ax, i1 %away) alwaysinline {{
  %b = bitcast double %ax to i64
  %e0 = lshr i64 %b, 52
  %e = sub i64 %e0, 1023
  %t = mul i64 %e, 1233
  %est = ashr i64 %t, 12
  %k0 = sub i64 14, %est
  %q0 = getelementptr double, ptr @p10, i64 %k0
  %p0 = load double, ptr %q0
  %h0 = fmul double %ax, %p0
  %big = fcmp oge double %h0, {hexa(1e15)}
  %dec = zext i1 %big to i64
  %k = sub i64 %k0, %dec
  %q = getelementptr double, ptr @p10, i64 %k
  %p = load double, ptr %q
  %hi = fmul double %ax, %p
  %nhi = fneg double %hi
  %lo = call double @llvm.fma.f64(double %ax, double %p, double %nhi)
  %fl = call double @llvm.floor.f64(double %hi)
  %fr = fsub double %hi, %fl
  %gt = fcmp ogt double %fr, 5.0e-1
  %eq = fcmp oeq double %fr, 5.0e-1
  %lop = fcmp ogt double %lo, 0.0
  %loz = fcmp oeq double %lo, 0.0
  %tie = and i1 %loz, %away
  %u1 = or i1 %lop, %tie
  %u2 = and i1 %eq, %u1
  %up = or i1 %gt, %u2
  %m0 = fptosi double %fl to i64
  %inc = zext i1 %up to i64
  %m = add i64 %m0, %inc
  %s0 = insertvalue {{ i64, i64 }} poison, i64 %m, 0
  %s1 = insertvalue {{ i64, i64 }} %s0, i64 %k, 1
  ret {{ i64, i64 }} %s1
}}

; The double nearest to x written with 15 significant digits.
define internal double @r15(double %x, i1 %away) {{
  %ax = call double @llvm.fabs.f64(double %x)
  %ge = fcmp oge double %ax, {hexa(1e-7)}
  %lt = fcmp olt double %ax, {hexa(1e15)}
  %in = and i1 %ge, %lt
  br i1 %in, label %fast, label %other
fast:
  %d = call {{ i64, i64 }} @digits15(double %ax, i1 %away)
  %m = extractvalue {{ i64, i64 }} %d, 0
  %k = extractvalue {{ i64, i64 }} %d, 1
  %mf = sitofp i64 %m to double
  %q = getelementptr double, ptr @p10, i64 %k
  %p = load double, ptr %q
  %r = fdiv double %mf, %p
  %s = call double @llvm.copysign.f64(double %r, double %x)
  ret double %s
other:
  %fin = fcmp olt double %ax, 0x7FF0000000000000
  %nz = fcmp ogt double %ax, 0.0
  %go = and i1 %fin, %nz
  br i1 %go, label %text, label %same
text:
  %back = call double @cs_digits15(double %x)
  ret double %back
same:
  ret double %x
}}

define internal double @diff1(double %a, double %b) {{
  %x = call double @r15(double %a, i1 true)
  %y = call double @r15(double %b, i1 true)
  %d = fsub double %x, %y
  ret double %d
}}
{_per_lane("diff_slow", "diff1", 2, attrs="noinline cold")}

; a - b, but 0 when both have the same first 15 digits. Excel's =, <, > and friends follow this.
define internal {V} @diff({V} %a, {V} %b) {{
  %d = fsub {V} %a, %b
  %ad = call {V} @llvm.fabs.v{LANES}f64({V} %d)
  %aa = call {V} @llvm.fabs.v{LANES}f64({V} %a)
  %t = fmul {V} %aa, {splat(2.0**-46)}
  %near = fcmp ole {V} %ad, %t
  %nz = fcmp one {V} %d, zeroinitializer
  %m = and {M} %near, %nz
  %bits = bitcast {M} %m to i{LANES}
  %any = icmp ne i{LANES} %bits, 0
  br i1 %any, label %slow, label %done
slow:
  %s = call {V} @diff_slow({V} %a, {V} %b)
  ret {V} %s
done:
  ret {V} %d
}}

; mode 0 rounds half away from zero, 1 always away from zero, 2 always toward zero; d is the number of places.
; Excel rounds up by cutting off and then adding one unit, so ROUNDUP(0.285,2) is 0.28 + 0.01 = 0.29000000000000004.
define internal double @round1(double %x, i64 %d, i64 %mode) {{
  %ax = call double @llvm.fabs.f64(double %x)
  %nan = fcmp uno double %x, %x
  %zero = fcmp oeq double %x, 0.0
  %triv = or i1 %nan, %zero
  br i1 %triv, label %same, label %a
same:
  ret double %x
a:
  %ge = fcmp oge double %ax, {hexa(1e-7)}
  %lt = fcmp olt double %ax, {hexa(1e15)}
  %in = and i1 %ge, %lt
  br i1 %in, label %main, label %edge
edge:
  %keep = icmp sge i64 %d, 0
  %notlt = xor i1 %lt, true
  %big = and i1 %keep, %notlt
  br i1 %big, label %whole, label %tiny
whole:
  %w = call double @r15(double %x, i1 false)
  ret double %w
tiny:
  %few = icmp sle i64 %d, 6
  %notge = xor i1 %ge, true
  %z0 = and i1 %few, %notge
  %nup = icmp ne i64 %mode, 1
  %z = and i1 %z0, %nup
  %zr = select i1 %z, double 0.0, double {_err(REFUSED)}
  ret double %zr
main:
  %dg = call {{ i64, i64 }} @digits15(double %ax, i1 false)
  %m = extractvalue {{ i64, i64 }} %dg, 0
  %k = extractvalue {{ i64, i64 }} %dg, 1
  %j = sub i64 %k, %d
  %all = icmp sle i64 %j, 0
  br i1 %all, label %exact, label %cut
exact:
  %e = call double @r15(double %x, i1 false)
  ret double %e
cut:
  %far = icmp sgt i64 %j, 18
  %jj = select i1 %far, i64 18, i64 %j
  %qi = getelementptr i64, ptr @p10i, i64 %jj
  %P = load i64, ptr %qi
  %half = lshr i64 %P, 1
  %isup = icmp eq i64 %mode, 1
  %isnear = icmp eq i64 %mode, 0
  %a2 = select i1 %isnear, i64 %half, i64 0
  %ms = add i64 %m, %a2
  %q = udiv i64 %ms, %P
  %rest = urem i64 %m, %P
  %cuts = icmp ne i64 %rest, 0
  %more = and i1 %isup, %cuts
  %qf = uitofp i64 %q to double
  %pos = icmp sge i64 %d, 0
  %nd = sub i64 0, %d
  %ad = select i1 %pos, i64 %d, i64 %nd
  %pd = getelementptr double, ptr @p10, i64 %ad
  %p = load double, ptr %pd
  %r1 = fdiv double %qf, %p
  %r2 = fmul double %qf, %p
  %r3 = select i1 %pos, double %r1, double %r2
  %u1 = fdiv double 1.0, %p
  %u = select i1 %pos, double %u1, double %p
  %u2 = select i1 %more, double %u, double 0.0
  %r = fadd double %r3, %u2
  %s = call double @llvm.copysign.f64(double %r, double %x)
  %isz = fcmp oeq double %s, 0.0
  %out = select i1 %isz, double 0.0, double %s
  ret double %out
}}
{_per_lane("round_slow", "round1", 1, "i64 %d, i64 %mode", "i64 %d, i64 %mode")}

; The common case of ROUND: x * 10^d is clearly not on a rounding boundary in any lane.
define internal {V} @round({V} %x, i64 %d, {V} %up, {V} %down, i64 %mode) {{
  %ax = call {V} @llvm.fabs.v{LANES}f64({V} %x)
  %y0 = fmul {V} %ax, %up
  %y = fdiv {V} %y0, %down
  %f = call {V} @llvm.floor.v{LANES}f64({V} %y)
  %fr = fsub {V} %y, %f
  %near = icmp eq i64 %mode, 0
  %edge = select i1 %near, {V} {splat(0.5)}, {V} zeroinitializer
  %d1 = fsub {V} %fr, %edge
  %a1 = call {V} @llvm.fabs.v{LANES}f64({V} %d1)
  %t0 = fmul {V} %y, {splat(2.0**-46)}
  %b1 = fcmp ole {V} %a1, %t0
  %d2 = fsub {V} {splat(1.0)}, %fr
  %b2 = fcmp ole {V} %d2, %t0
  %b2n = select i1 %near, {M} zeroinitializer, {M} %b2
  %bad = or {M} %b1, %b2n
  %bits = bitcast {M} %bad to i{LANES}
  %any = icmp ne i{LANES} %bits, 0
  br i1 %any, label %slow, label %fast
slow:
  %s = call {V} @round_slow({V} %x, i64 %d, i64 %mode)
  ret {V} %s
fast:
  %isup = icmp eq i64 %mode, 1
  %gt = fcmp ogt {V} %fr, {splat(0.5)}
  %one1 = select {M} %gt, {V} {splat(1.0)}, {V} zeroinitializer
  %one = select i1 %near, {V} %one1, {V} zeroinitializer
  %g = fadd {V} %f, %one
  %r0 = fdiv {V} %g, %up
  %r01 = fmul {V} %r0, %down
  %unit = fdiv {V} %down, %up
  %one2 = select i1 %isup, {V} %unit, {V} zeroinitializer
  %r1 = fadd {V} %r01, %one2
  %r2 = call {V} @llvm.copysign.v{LANES}f64({V} %r1, {V} %x)
  %r = fadd {V} %r2, zeroinitializer
  ret {V} %r
}}

; x^y. A whole power is repeated squaring and any other is exp(y ln x): not what C's pow returns, but what Excel does.
define internal double @power1(double %x, double %y) {{
  %nx = fcmp uno double %x, %x
  br i1 %nx, label %rx, label %a
rx:
  ret double %x
a:
  %ny = fcmp uno double %y, %y
  br i1 %ny, label %ry, label %b
ry:
  ret double %y
b:
  %ay = call double @llvm.fabs.f64(double %y)
  %neg = fcmp olt double %y, 0.0
  %x0 = fcmp oeq double %x, 0.0
  br i1 %x0, label %zero, label %c
zero:
  %y0 = fcmp oeq double %y, 0.0
  %z1 = select i1 %neg, double {_err("#DIV/0!")}, double 0.0
  %z2 = select i1 %y0, double {_err("#NUM!")}, double %z1
  ret double %z2
c:
  %fy = call double @llvm.floor.f64(double %ay)
  %int = fcmp oeq double %fy, %ay
  %small = fcmp ole double %ay, {hexa(1999.0)}
  %sq = and i1 %int, %small
  br i1 %sq, label %squares, label %d
squares:
  %n0 = fptosi double %ay to i64
  br label %loop
loop:
  %n = phi i64 [ %n0, %squares ], [ %n1, %loop ]
  %base = phi double [ %x, %squares ], [ %base1, %loop ]
  %acc = phi double [ 1.0, %squares ], [ %acc1, %loop ]
  %odd = trunc i64 %n to i1
  %mul = fmul double %acc, %base
  %acc1 = select i1 %odd, double %mul, double %acc
  %base1 = fmul double %base, %base
  %n1 = lshr i64 %n, 1
  %more = icmp ne i64 %n1, 0
  br i1 %more, label %loop, label %end
end:
  %inv = fdiv double 1.0, %acc1
  %res = select i1 %neg, double %inv, double %acc1
  ret double %res
d:
  br i1 %int, label %huge, label %frac
huge:
  %hp = call double @pow(double %x, double %y)
  ret double %hp
frac:
  %ax = call double @llvm.fabs.f64(double %x)
  %half = fcmp oeq double %ay, 5.0e-1
  %rt = call double @llvm.sqrt.f64(double %ax)
  %vx = insertelement {V} {splat(1.0)}, double %ax, i32 0
  %vl = call {V} @v_log({V} %vx)
  %ln = extractelement {V} %vl, i32 0
  %pr = fmul double %ay, %ln
  %vp = insertelement {V} zeroinitializer, double %pr, i32 0
  %ve = call {V} @v_exp({V} %vp)
  %ex = extractelement {V} %ve, i32 0
  %pv = select i1 %half, double %rt, double %ex
  %iv = fdiv double 1.0, %pv
  %g = select i1 %neg, double %iv, double %pv
  %xn = fcmp olt double %x, 0.0
  br i1 %xn, label %root, label %plain
plain:
  ret double %g
root:
  ; A negative base has a power only when the exponent is one over an odd whole number.
  %q = fdiv double 1.0, %ay
  %qf = call double @llvm.floor.f64(double %q)
  %whole = fcmp oeq double %q, %qf
  %h = fmul double %qf, 5.0e-1
  %hf = call double @llvm.floor.f64(double %h)
  %oddr = fcmp one double %h, %hf
  %ok = and i1 %whole, %oddr
  %ng = fneg double %g
  %rr = select i1 %ok, double %ng, double {_err("#NUM!")}
  ret double %rr
}}
{_per_lane("power_slow", "power1", 2)}

; The common case of a power: positive bases and fractional exponents in every lane.
define internal {V} @power({V} %x, {V} %y) {{
  %ay = call {V} @llvm.fabs.v{LANES}f64({V} %y)
  %fy = call {V} @llvm.floor.v{LANES}f64({V} %ay)
  %c1 = fcmp ogt {V} %x, zeroinitializer
  %c2 = fcmp one {V} %ay, %fy
  %c3 = fcmp one {V} %ay, {splat(0.5)}
  %c4 = and {M} %c1, %c2
  %c5 = and {M} %c3, %c4
  %bits = bitcast {M} %c5 to i{LANES}
  %all = icmp eq i{LANES} %bits, -1
  br i1 %all, label %fast, label %slow
slow:
  %s = call {V} @power_slow({V} %x, {V} %y)
  ret {V} %s
fast:
  %ln = call {V} @v_log({V} %x)
  %p = fmul {V} %ay, %ln
  %e = call {V} @v_exp({V} %p)
  %inv = fdiv {V} {splat(1.0)}, %e
  %neg = fcmp olt {V} %y, zeroinitializer
  %r = select {M} %neg, {V} %inv, {V} %e
  ret {V} %r
}}
""" + source(LANES) + "\n".join(_per_lane(f"v_{f}", f, 1) for f in ("log10", "expm1", "log1p", "sin", "cos", "tan", "atan", "erfc"))
