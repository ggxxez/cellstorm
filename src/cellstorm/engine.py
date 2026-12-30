"""Turn a workbook into a native function and run it over many scenarios."""
from __future__ import annotations

import ctypes
import ctypes.util
import decimal
import os
import re
import threading
from concurrent.futures import ThreadPoolExecutor

import llvmlite.binding as llvm
import numpy as np

from .compiler import BOOL, Compiler, Graph, Val, label, mixed
from .formula import Unsupported, column_number
from .reader import ExcelError, Workbook, read
from .runtime import BOOL_BITS, CODES, LANES, TEXT_BITS

_READY = threading.Lock()
_TARGET = None
_CODE_TO_ERROR = {v: ExcelError(k) for k, v in CODES.items()}


@ctypes.CFUNCTYPE(ctypes.c_double, ctypes.c_double)
def _digits15(x):
    """The rare numbers above 1e15 or below 1e-7, rounded to 15 significant digits. Called from compiled code."""
    return float(decimal.Context(prec=15, rounding=decimal.ROUND_HALF_UP).create_decimal_from_float(x))


def _target():
    global _TARGET
    with _READY:
        if _TARGET is None:
            llvm.initialize_native_target()
            llvm.initialize_native_asmprinter()
            libm = ctypes.CDLL("ucrtbase" if os.name == "nt" else ctypes.util.find_library("m") or None)
            # fma, floor, trunc and rint are called only on processors without instructions for them.
            for name in ("fma", "floor", "trunc", "rint", "log10", "pow", "expm1", "log1p", "sin", "cos", "tan", "atan", "erfc"):
                llvm.add_symbol(name, ctypes.cast(getattr(libm, name), ctypes.c_void_p).value)
            llvm.add_symbol("cs_digits15", ctypes.cast(_digits15, ctypes.c_void_p).value)
            _TARGET = llvm.Target.from_default_triple()
    return _TARGET


def find(book, address):
    """'Sheet 1'!B3 -> the key of that cell. A key is returned as it is."""
    if isinstance(address, tuple):
        return address
    m = re.fullmatch(r"(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Za-z]{1,3})\$?(\d+)", address)
    sheet = (m[1].replace("''", "'") if m[1] else m[2]).casefold() if m else None
    if sheet not in book.sheets:
        raise ValueError(f"{address!r} is not a cell of this workbook; write it as Sheet!A1")
    return sheet, int(m[4]), column_number(m[3])


class Mismatch(Exception):
    """The compiled code does not give the values Excel saved in the file."""


class Native:
    """Machine code for one set of inputs and outputs."""

    def __init__(self, graph, outputs, everything=False):
        self.plan = graph.plan(outputs, everything)
        self.code = Compiler(graph, self.plan, outputs, llvm.get_default_triple().split("-")[0])
        self.inputs, self.outputs = len(graph.inputs), len(outputs)
        self.ir = self.code.module()
        machine = _target().create_target_machine(
            cpu=llvm.get_host_cpu_name(), features=llvm.get_host_cpu_features().flatten(), opt=0, jit=True)
        module = llvm.parse_assembly(self.ir)
        # LLVM's optimiser would take three times as long to compile and run about a quarter faster: worth it only
        # past several million scenarios.
        self._engine = llvm.create_mcjit_compiler(module, machine)
        self._engine.finalize_object()
        p = ctypes.c_void_p
        n = ctypes.c_int64
        self._run = ctypes.CFUNCTYPE(None, p, p, p, n, n, n)(self._engine.get_function_address("run"))

    def __call__(self, columns: np.ndarray, threads: int) -> np.ndarray:
        """columns: one row per input. Returns one row per output, with errors and texts as marked NaNs."""
        n = columns.shape[1]
        padded = max(LANES, -(-n // LANES) * LANES)
        x = np.empty((max(self.inputs, 1), padded))
        x[:, :n], x[:, n:] = columns, columns[:, -1:]
        x[np.abs(x) < np.finfo(float).tiny] = 0.0
        out = np.empty((self.outputs, padded))
        size = (self.code.slots + self.inputs) * LANES + 8
        step = -(-padded // (threads * LANES)) * LANES

        def work(start):
            memory = np.empty(size)
            at = memory.ctypes.data
            self._run(x.ctypes.data, out.ctypes.data, at + -at % 64, start, min(start + step, padded), padded)

        starts = range(0, padded, step)
        if len(starts) == 1:
            work(0)
        else:
            with ThreadPoolExecutor(len(starts)) as pool:
                list(pool.map(work, starts))
        return out[:, :n]


class Model:
    """A compiled workbook.

    >>> m = Model("budget.xlsx", inputs=["Inputs!B3"], outputs=["Summary!B8"])
    >>> m.run({"Inputs!B3": np.linspace(0.02, 0.09, 1_000_000)})["Summary!B8"]

    Before anything is returned, every compiled cell is recomputed from the file's own inputs and compared with
    the value Excel saved. A difference raises Mismatch.
    """

    def __init__(self, book, inputs, outputs, *, check=True, tolerance=1e-9):
        self.book = book if isinstance(book, Workbook) else read(book)
        if self.book.problem:
            raise Unsupported(self.book.problem)
        self.inputs, self.outputs = [self.key(a) for a in inputs], [self.key(a) for a in outputs]
        if len(set(self.inputs)) < len(self.inputs) or len(set(self.outputs)) < len(self.outputs):
            raise ValueError("an input or output is listed twice")
        self.graph = Graph(self.book, self.inputs)
        self.base = np.array([self._start(k) for k in self.inputs])
        self.checked = self.unchecked = 0
        if check:
            self._check(tolerance)
        self.native = Native(self.graph, self.outputs)
        for k in self.outputs:
            if k in self.native.plan.refused:
                where, why = self.native.plan.refused[k]
                raise Unsupported(f"{label(self.book, where)}: {why}" + (f" (needed by {label(self.book, k)})" if where != k else ""))

    def key(self, address):
        return find(self.book, address)

    def name(self, key) -> str:
        return label(self.book, key)

    def _start(self, key):
        cell = self.graph.cell(key)
        value = cell.value if cell else None
        if value is not None and (isinstance(value, (bool, str)) or not isinstance(value, float)):
            raise ValueError(f"{self.name(key)} holds {value!r}, and an input must be a number")
        return value or 0.0

    def _check(self, tolerance):
        report = verify(self.book, self.inputs, self.outputs, tolerance)
        self.checked, self.unchecked = report.agree, report.unsaved
        if report.differ:
            key, ours, saved = report.differ[0]
            raise Mismatch(f"{self.name(key)}: compiled {ours!r}, but the file holds {saved!r}"
                           + (f" ({len(report.differ)} cells differ)" if len(report.differ) > 1 else ""))

    @property
    def frozen(self):
        """Cells with RAND, NOW or TODAY. They keep the value saved in the file."""
        return [self.name(k) for k in self.native.plan.frozen]

    def run(self, scenarios, *, threads=None):
        """scenarios: {input address: numbers} (the others keep their saved value), or an array with a row per input."""
        if isinstance(scenarios, dict):
            given = {self.key(a): np.asarray(v, dtype=np.float64).ravel() for a, v in scenarios.items()}
            if extra := set(given) - set(self.inputs):
                raise ValueError(f"{self.name(next(iter(extra)))} is not one of this model's inputs")
            n = max((len(v) for v in given.values()), default=1)
            columns = np.empty((len(self.inputs), n))
            for i, k in enumerate(self.inputs):
                columns[i] = given.get(k, self.base[i])
        else:
            columns = np.asarray(scenarios, dtype=np.float64)
            if columns.ndim != 2 or columns.shape[0] != len(self.inputs):
                raise ValueError("expected an array with one row per input")
        if not np.isfinite(columns).all():
            raise ValueError("inputs must be finite numbers")
        return Results(self, self.native(columns, threads or os.cpu_count() or 1))


class Results:
    """Outputs by address. Indexing gives floats, with NaN where Excel would show an error or a text."""

    def __init__(self, model, raw):
        self.model, self.raw = model, raw

    def _row(self, address):
        return self.raw[self.model.outputs.index(self.model.key(address))]

    def __getitem__(self, address):
        return self._row(address)

    def shown(self, address):
        """What Excel would show: floats, logicals, texts and errors as Python objects."""
        i = self.model.outputs.index(self.model.key(address))
        code = self.model.native.code
        return decode(self.raw[i], code.meta[self.model.outputs[i]], code.table)


def decode(raw, meta: Val, table) -> np.ndarray:
    out = raw.astype(object)
    if meta.kinds & BOOL and not mixed(meta):
        out = np.where(raw == raw, raw != 0, None).astype(object)
    odd = np.flatnonzero(raw != raw)
    for i, bits in zip(odd, raw.view(np.uint64)[odd] if raw.flags.c_contiguous else raw.copy().view(np.uint64)[odd]):
        bits = int(bits) & (1 << 63) - 1
        if bits & TEXT_BITS == TEXT_BITS:
            out[i] = table[bits & 0xFFFF]
        elif bits & (0x7FFE << 48) == BOOL_BITS:
            out[i] = bool(bits & 1)
        else:
            out[i] = _CODE_TO_ERROR.get(bits & 0xFF, ExcelError("#NUM!"))
    return out


class Report:
    """How the compiled cells of a workbook compare with the values Excel saved."""

    def __init__(self):
        self.agree = self.unsaved = 0
        self.differ, self.refused = [], {}


def same(ours, saved, tolerance, noise=0.0) -> bool:
    """noise: the absolute difference that rounding can leave when large numbers cancel."""
    if isinstance(ours, str) or isinstance(saved, str):
        return type(ours) is type(saved) and str(ours) == str(saved)
    if isinstance(ours, bool) or isinstance(saved, bool):
        return ours is saved or ours == saved and type(ours) is type(saved)
    return abs(ours - saved) <= max(tolerance * max(abs(ours), abs(saved)), noise)


def verify(book, inputs, outputs, tolerance=1e-9, everything=False, slack=1e-14) -> Report:
    """Compile every cell between the inputs and outputs, run the file's own inputs, compare each cell.

    A difference counts when it is above `tolerance` relative to the value and above `slack` relative to the largest number the formula reads.
    """
    graph, report = Graph(book, inputs), Report()
    order = graph.plan(outputs, everything).order
    if not order:
        return report
    native = Native(graph, order, everything)
    base = np.array([[(graph.cell(k).value if graph.cell(k) else None) or 0.0] for k in inputs], dtype=np.float64).reshape(-1, 1)
    raw = native(base, 1)
    report.refused = native.plan.refused
    for i, k in enumerate(order):
        if k in native.plan.refused:
            continue
        saved = graph.cell(k).value
        if saved is None:
            report.unsaved += 1
            continue
        if isinstance(saved, float) and abs(saved) < 2.3e-308:
            saved = 0.0
        ours = decode(raw[i], native.code.meta[k], native.code.table)[0]
        if ours == "#UNSUPPORTED!":
            report.refused[k] = (k, "a case the compiler does not reproduce")
        elif same(ours, saved, tolerance, slack * max((abs(v) for d in native.plan.uses[k] if type(v := graph.cell(d).value) is float), default=0.0)):
            report.agree += 1
        else:
            report.differ.append((k, ours, saved))
    return report
