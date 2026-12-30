"""Time cellstorm, formualizer and LibreOffice on examples/rent_or_buy.xlsx and check that they agree.

    pip install cellstorm formualizer
    python bench/bench.py            LibreOffice is included if soffice and its Python bridge (python3-uno) are installed

Each engine keeps the workbook open. A scenario sets 12 inputs, recalculates and reads 6 results.
"""
import os
import pathlib
import statistics
import subprocess
import tempfile
import time

import numpy as np

from cellstorm import Model

HERE = pathlib.Path(__file__).resolve().parent
BOOK = HERE.parent / "examples" / "rent_or_buy.xlsx"
ROWS = [1, 2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 13]
INPUTS = [f"Inputs!B{r}" for r in ROWS]
OUTPUTS = [f"Summary!B{r}" for r in range(1, 7)]
FEW, MANY = 300, 1_000_000


def scenarios(model, n, seed):
    # 10% either way keeps every engine away from the workbook's own errors.
    return model.base[:, None] * np.random.default_rng(seed).uniform(0.9, 1.1, (len(INPUTS), n))


def formualizer(x):
    import formualizer as f
    config = f.EvaluationConfig()
    config.enable_parallel = False  # faster than its parallel mode on this workbook
    wb = f.Workbook.load_path(str(BOOK), config=f.WorkbookConfig(eval_config=config))
    wb.evaluate_all()

    def one(values):
        for r, v in zip(ROWS, values):
            wb.set_value("Inputs", r, 2, float(v))
        wb.evaluate_all()
        return [wb.get_value("Summary", r, 2) for r in range(1, 7)]
    for values in x.T[:20]:
        one(values)
    start = time.perf_counter()
    out = [one(values) for values in x.T]
    return (time.perf_counter() - start) / x.shape[1], out


def libreoffice(x):
    with tempfile.TemporaryDirectory() as d:
        np.savetxt(f"{d}/in.csv", x.T, delimiter=",", fmt="%.17g")
        subprocess.run([os.environ.get("UNO_PYTHON", "/usr/bin/python3"), HERE / "libreoffice.py", BOOK, d], check=True, stderr=subprocess.DEVNULL)
        lines = pathlib.Path(d, "out.csv").read_text().splitlines()
        return float(lines[0]), [[v if v in ("Buy", "Rent") else float(v) for v in line.split(",")] for line in lines[1:]]


def main():
    start = time.perf_counter()
    model = Model(BOOK, INPUTS, OUTPUTS)
    ready = time.perf_counter() - start
    print(f"{model.checked:,} formulas. cellstorm: {ready:.1f} s to read, compile and check")
    x = scenarios(model, MANY, 0)
    speed = {}
    for threads in (1, os.cpu_count()):
        times = []
        for _ in range(5):
            start = time.perf_counter()
            model.run(x, threads=threads)
            times.append(time.perf_counter() - start)
        speed[threads] = statistics.median(times) / MANY
        print(f"cellstorm, {threads} thread(s): {statistics.median(times):.2f} s for {MANY:,} scenarios")
    x = scenarios(model, FEW, 1)
    ours = model.run(x)
    ours = list(zip(*(ours.shown(o) for o in OUTPUTS)))
    for name, engine in (("formualizer", formualizer), ("LibreOffice", libreoffice)):
        try:
            each, theirs = engine(x)
        except (ImportError, OSError, subprocess.CalledProcessError) as e:
            print(f"{name}: skipped ({e})")
            continue
        worst = 0.0
        for a, b in zip(ours, theirs):
            for p, q in zip(a, b):
                if isinstance(p, str) or isinstance(q, str):
                    assert p == q, (name, p, q)
                else:
                    worst = max(worst, abs(p - q) / max(abs(p), abs(q), 1.0))
        assert worst < 1e-9, (name, worst)
        print(f"{name}: {each * 1000:.2f} ms per scenario; {each / speed[1]:,.0f} times cellstorm on 1 thread; largest relative difference {worst:.0e}; "
              f"cellstorm wins, compiling included, from {ready / each:,.0f} scenarios")


if __name__ == "__main__":
    main()
