"""Small workbooks made on the spot, checked against Python's own arithmetic."""
import datetime
import decimal
import math
import pathlib

import numpy as np
import openpyxl
import pytest

import cellstorm
from cellstorm import ExcelError, Mismatch, Model, Unsupported
from cellstorm.cli import main
from cellstorm.formula import parse
from cellstorm.hunt import hunt

EXAMPLE = pathlib.Path(__file__).parents[1] / "examples" / "rent_or_buy.xlsx"


def save(path, cells, sheet="S"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for a, v in cells.items():
        ws[a] = v
    wb.save(path)
    return path


@pytest.fixture
def compute(tmp_path):
    """The value of one formula for each value of A1."""
    def f(formula, a1, **cells):
        path = save(tmp_path / "b.xlsx", {"A1": 1, **cells, "Z1": "=" + formula})
        return list(Model(path, ["S!A1"], ["S!Z1"]).run({"S!A1": a1}).shown("S!Z1"))
    return f


NUMBERS = [0.5, 1.0, 2.0, 3.0, 7.25, 40.0, -3.0, 11.0, 12.0, 13.0]


@pytest.mark.parametrize("formula, python", [
    ("INT(A1)", math.floor),
    ("MOD(A1,3)", lambda x: x - 3 * math.floor(x / 3)),
    ("MOD(A1,0.1)", lambda x: math.fmod(x, 0.1) if x > 0 else 0.1 - math.fmod(-x, 0.1)),
    ("ABS(A1)+SIGN(A1)", lambda x: abs(x) + (x > 0) - (x < 0)),
    ("MAX(A1,2,B1:B3)", lambda x: max(x, 5)),
    ("MIN(A1,2,B1:B3)", lambda x: min(x, 1)),
    ("AVERAGE(A1,B1:B4)", lambda x: (x + 9) / 4),
    ("COUNTIF(B1:B3,\">=\"&3)+A1", lambda x: 2 + x),
    ("SUMIF(B1:B3,\"<4\",C1:C3)*A1", lambda x: 30 * x),
    ("SUMIF(B5:B6,\"9025\",C1:C2)*A1", lambda x: 30 * x),
    ("COUNTIF(B4:B6,9025)+A1", lambda x: 2 + x),
    ("SUMPRODUCT(B1:B3,C1:C3,(B1:B3<A1)*1)", lambda x: sum(b * c for b, c in ((1, 10), (3, 20), (5, 30)) if b < x)),
    ("IF(A1>2,\"high\",\"low\")", lambda x: "high" if x > 2 else "low"),
    ("IF(A1>2,A1)", lambda x: x if x > 2 else False),
    ("IFERROR(1/(A1-1),-1)", lambda x: -1.0 if x == 1 else 1 / (x - 1)),
    ("1/(A1-1)", lambda x: ExcelError("#DIV/0!") if x == 1 else 1 / (x - 1)),
    ("IF(IF(A1>2,\"x\",\"y\")=\"X\",1,0)", lambda x: 1.0 if x > 2 else 0.0),
    ("CHOOSE(A1,10,20,30)", lambda x: [10.0, 20.0, 30.0][int(x) - 1] if 1 <= x < 4 else ExcelError("#VALUE!")),
    ("INDEX(C1:C3,A1)", lambda x: [10.0, 20.0, 30.0][int(x) - 1] if 1 <= x < 4 else ExcelError("#UNSUPPORTED!" if 0 <= x < 1 else "#VALUE!" if x < 0 else "#REF!")),
    ("VLOOKUP(A1,B1:C3,2,FALSE)", lambda x: {1: 10.0, 3: 20.0, 5: 30.0}.get(x, ExcelError("#N/A"))),
    ("VLOOKUP(A1,B1:C3,2)", lambda x: 30.0 if x >= 5 else 20.0 if x >= 3 else 10.0 if x >= 1 else ExcelError("#N/A")),
    ("MATCH(A1,B1:B3,0)", lambda x: {1: 1.0, 3: 2.0, 5: 3.0}.get(x, ExcelError("#N/A"))),
    ("ROUNDUP(A1/7,2)", lambda x: math.copysign(math.floor(abs(x) / 7 * 100) / 100 + 0.01, x)),
    ("AND(A1>1,A1<10)", lambda x: 1 < x < 10),
    ("STDEV(A1,1,2)", lambda x: float(np.std([x, 1, 2], ddof=1))),
])
def test_functions(compute, formula, python):
    got = compute(formula, NUMBERS, B1=1, B2=3, B3=5, B4="text", B5="9025", B6=9025, C1=10, C2=20, C3=30)
    for x, g in zip(NUMBERS, got):
        want = python(x)
        assert type(g) is type(want) or isinstance(g, float) and isinstance(want, (int, float)), (x, g, want)
        assert g == want or isinstance(g, float) and g == pytest.approx(want, rel=1e-13), (x, g, want)


def test_subtotal(compute):
    data = {"B1": 2, "B2": 5, "B3": "x", "B4": "=SUBTOTAL(9,B1:B2)"}
    for code, want in ((1, 3.5), (2, 2.0), (4, 5.0), (5, 2.0), (6, 10.0), (9, 7.0), (109, 7.0), (12, "#VALUE!")):
        assert compute(f"SUBTOTAL({code},B1:B4)", [1.0], **data) == [want]
    assert compute("SUBTOTAL(1,D1:D3)", [1.0]) == ["#DIV/0!"]
    assert compute("SUBTOTAL(9,D1:D3)", [1.0]) == [0.0]


def test_dates(compute):
    zero, days = datetime.date(1899, 12, 30), np.arange(61.0, 80000.0, 13.0)
    dates = [zero + datetime.timedelta(days=int(d)) for d in days]
    for f, want in (("YEAR(A1)", [d.year for d in dates]), ("MONTH(A1)", [d.month for d in dates]), ("DAY(A1)", [d.day for d in dates]),
                    ("WEEKDAY(A1,2)", [d.isoweekday() for d in dates]), ("DATE(YEAR(A1),MONTH(A1),DAY(A1))", days)):
        assert compute(f, days) == list(want)
    ends = [(datetime.date(d.year + d.month // 12, d.month % 12 + 1, 1) - zero).days - 1 for d in dates]
    assert compute("EOMONTH(A1,0)", days) == ends
    assert compute("EDATE(A1,1)", [43861.0, 43890.0]) == [43890.0, 43919.0]  # 31 and 29 January 2020 + 1 month


def test_dates_from_1904_are_refused(tmp_path):
    wb = openpyxl.Workbook()
    wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    ws = wb.active
    ws.title, ws["A1"], ws["B1"], ws["C1"] = "S", 40000, "=YEAR(A1)", "=A1+1"
    wb.save(tmp_path / "b.xlsx")
    assert Model(tmp_path / "b.xlsx", ["S!A1"], ["S!C1"]).run({"S!A1": [1.0]})["S!C1"][0] == 2.0
    with pytest.raises(Unsupported, match="1904"):
        Model(tmp_path / "b.xlsx", ["S!A1"], ["S!B1"])


def test_loans(compute):
    rates = [0.0, 0.01, 0.005, 0.2]
    pay = compute("PMT(A1,360,-1000)", rates)
    assert pay[0] == pytest.approx(1000 / 360)
    for r, p in zip(rates[1:], pay[1:]):
        assert p == pytest.approx(1000 * r / (1 - (1 + r) ** -360), rel=1e-12)
    assert compute("IPMT(A1,7,36,-1000)+PPMT(A1,7,36,-1000)-PMT(A1,36,-1000)", rates) == pytest.approx([0] * 4, abs=1e-10)
    # The last payment of a long loan at a high rate, where the amount owed is a tiny difference of huge numbers.
    assert compute("IPMT(A1,360,360,-10000)", [0.08])[0] == pytest.approx(59.25925925931424, rel=1e-12)
    assert compute("PV(A1,36,PMT(A1,36,-1000))", rates) == pytest.approx([-1000] * 4)
    assert compute("NPV(IRR(B1:B4),B1:B4)*0+IRR(B1:B4)*A1", [1.0], B1=-1000, B2=300, B3=420, B4=680) == pytest.approx([0.1634056], rel=1e-6)


def test_lanes_do_not_mix(tmp_path):
    """Many scenarios at once give the same bits as one at a time."""
    path = save(tmp_path / "b.xlsx", {
        "A1": 5, "A2": 0.5, "B1": "=ROUND(A1*A2,2)", "B2": "=IF(B1>A1,B1/(A1-3),\"never\")", "B3": "=IFERROR(B2^A2,-1)", "B4": "=SUM(A1:B3)"})
    m = Model(path, ["S!A1", "S!A2"], ["S!B1", "S!B2", "S!B3", "S!B4"])
    x = np.random.default_rng(1).integers(-20, 80, (2, 1003)) / 10
    together = m.run(x).raw.copy().view(np.uint64)
    for n in range(0, 1003, 37):
        assert (m.run(x[:, [n]]).raw.copy().view(np.uint64)[:, 0] == together[:, n]).all()


def test_refuses_instead_of_guessing(tmp_path):
    for formula, why in (("=INDIRECT(\"A\"&A1)", "INDIRECT"), ("=BESSELJ(A1,1)", "BESSELJ"), ("=TEXT(A1,\"0\")", "TEXT"), ("=[1]Other!A1+A1", "another workbook")):
        with pytest.raises(Unsupported, match=why):
            Model(save(tmp_path / "b.xlsx", {"A1": 1, "B1": formula}), ["S!A1"], ["S!B1"])
    with pytest.raises(Unsupported, match="circular"):
        Model(save(tmp_path / "b.xlsx", {"A1": 1, "B1": "=C1+A1", "C1": "=B1"}), ["S!A1"], ["S!B1"])


def with_saved_values(path, values):
    """Put computed values into a file, as Excel does when it saves."""
    import re
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    sheet = files["xl/worksheets/sheet1.xml"].decode()
    for a, v in values.items():
        sheet = re.sub(rf'(<c r="{a}"[^>]*><f>[^<]*</f>)<v\s*/?>(</v>)?', rf"\g<1><v>{v}</v>", sheet)
    files["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(path, "w") as z:
        for n, data in files.items():
            z.writestr(n, data)
    return path


def test_checks_itself_against_the_saved_values(tmp_path):
    cells = {"A1": 2, "B1": "=A1*3", "C1": "=B1+BESSELJ(1,0)", "D1": "=A1+E1", "E1": "=BESSELJ(1,0)"}
    good = with_saved_values(save(tmp_path / "good.xlsx", cells), {"B1": 6, "D1": 2.75, "E1": 0.75})
    m = Model(good, ["S!A1"], ["S!B1", "S!D1"])
    assert m.checked == 2
    # E1 uses an unknown function, but it does not depend on A1, so its saved value is enough.
    assert m.run({"S!A1": [10.0]})["S!D1"][0] == 10.75
    bad = with_saved_values(save(tmp_path / "bad.xlsx", cells), {"B1": 7, "E1": 0.75})
    with pytest.raises(Mismatch, match="compiled 6.0, but the file holds 7.0"):
        Model(bad, ["S!A1"], ["S!B1"])


def test_input_errors(tmp_path):
    path = save(tmp_path / "b.xlsx", {"A1": 1, "A2": "x", "B1": "=A1"})
    for inputs, outputs in ((["A1"], ["S!B1"]), (["S!A2"], ["S!B1"]), (["S!A1", "S!A1"], ["S!B1"]), (["Other!A1"], ["S!B1"])):
        with pytest.raises(ValueError):
            Model(path, inputs, outputs)
    m = Model(path, ["S!A1"], ["S!B1"])
    with pytest.raises(ValueError):
        m.run({"S!A1": [float("nan")]})
    with pytest.raises(ValueError):
        m.run({"S!A2": [1.0]})


def test_parser():
    assert parse("-2^2", 1, 1) == ("bin", "^", ("neg", ("num", 2.0)), ("num", 2.0))
    assert parse("B2", 2, 2) == parse("C3", 3, 3) != parse("$B$2", 2, 2)
    for bad in ("1+", "(1", "SUM(1", "A1 B1", "Table1[x]", "{1,2}", "'a:b'!A1"):
        with pytest.raises(Unsupported):
            parse(bad, 1, 1)


def test_hunt_finds_each_kind(tmp_path):
    cells = {
        "A1": "Price", "B1": 700.5, "A2": "People", "B2": 12.5, "A3": "Forgotten", "B3": 8, "A4": "Fee", "B4": 0.1, "C1": "Cost",
        "D1": "=B1*IF(B1>800,B4*2,B4)", "D2": "=100/(B2-10)", "D3": "=IF(D1>100,\"stop\",\"go\")"}
    cells |= {f"F{r}": f"=$B$1*E{r}" for r in range(1, 10)} | {f"E{r}": r for r in range(1, 10)} | {"F5": 99}
    found, _, _ = hunt(cellstorm.read(save(tmp_path / "b.xlsx", cells)))
    said = [f.text for f in found]
    assert any(t.startswith("S!B2 (People) = 10 (") and "#DIV/0!" in t for t in said), said
    assert any(f.kind == "jump" and "passes 800" in f.text for f in found), said
    assert any(f.kind == "overwritten" and f.cell == "S!F5" for f in found), said
    assert any(f.kind == "unused" and f.cell == "S!B3" for f in found), said
    assert any(f.kind == "flip" and f.after == "stop" for f in found), said


def test_example_workbook():
    """The four mistakes planted in examples/rent_or_buy.py are all found."""
    found, hunter, report = hunt(cellstorm.read(EXAMPLE))
    assert hunter.m.checked > 3000 and not report.differ and not report.refused
    seen = {(f.kind, f.cell) for f in found}
    assert {("error", "Summary!B7"), ("overwritten", "Monthly!F200"), ("unused", "Inputs!B9")} <= seen
    assert any(f.kind == "jump" and "Inputs!B1 (Home price) passes 750,000" in f.text for f in found)
    for f in found:
        if f.witness and f.kind in ("error", "flip"):
            again = Model(EXAMPLE, list(f.witness), [f.cell]).run({a: [x] for a, x in f.witness.items()}).shown(f.cell)
            assert again[0] == f.after


def test_repeated_powers(tmp_path):
    """A power shared by many rows is computed once, with the same result, also when it fails."""
    cells = {"A1": 0.1, "A2": 3} | {f"B{r}": f"={r}*(1+$A$1)^(1/12)+(1+$A$1)^((1+$A$1)^(1/12))" for r in range(1, 400)}
    m = Model(save(tmp_path / "b.xlsx", cells), ["S!A1"], ["S!B1", "S!B399"])
    root = 1.1 ** (1 / 12)
    out = m.run({"S!A1": [0.1, -3.0]})
    assert out["S!B399"][0] == pytest.approx(399 * root + 1.1**root, rel=1e-14)
    assert out.shown("S!B1")[1] == "#NUM!"
    assert m.native.ir.count("@power(<8 x double>") <= 4


def test_exp_and_ln_give_the_same_bits_everywhere(compute):
    """Compared with 50-digit arithmetic: within 0.51 units in the last place, and nearly always the nearest double."""
    x = np.random.default_rng(3).uniform(-700, 700, 3000)
    for formula, points, exact in (("EXP(A1)", x, lambda d: d.exp()), ("LN(A1)", np.exp(x), lambda d: d.ln()), ("LN(A1)", 1 + x / 1e5, lambda d: d.ln())):
        with decimal.localcontext() as context:
            context.prec, wrong = 50, 0
            for p, y in zip(points.tolist(), compute(formula, points)):
                true = exact(decimal.Decimal(p))
                assert abs(decimal.Decimal(y) - true) <= decimal.Decimal(0.51 * math.ulp(float(true)))
                wrong += y != float(true)
            assert wrong <= 15


def test_command_line(tmp_path, capsys):
    path = save(tmp_path / "b.xlsx", {"A1": 2, "B1": "=A1*3"})
    (tmp_path / "in.csv").write_text("S!A1\n1\n2.5\n")
    assert main(["run", str(path), "--scenarios", str(tmp_path / "in.csv"), "--output", "S!B1"]) == 0
    assert capsys.readouterr().out.split() == ["S!B1", "3.0", "7.5"]
    assert main(["check", str(path)]) == 0
    assert main(["hunt", str(path)]) == 0
    assert main(["run", str(path), "--scenarios", str(tmp_path / "in.csv"), "--output", "B1"]) == 2
