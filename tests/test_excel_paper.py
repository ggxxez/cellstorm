"""tests/excel/answers.xlsx: 4,421 questions that Microsoft Excel for the web answered on 30 December 2026."""
import pathlib

from cellstorm import read, verify
from cellstorm.hunt import constants, formulas

PAPER = pathlib.Path(__file__).parent / "excel" / "answers.xlsx"


def test_every_answer_is_excels_or_refused():
    book = read(PAPER)
    report = verify(book, constants(book), formulas(book), tolerance=1e-12, everything=True)
    assert report.differ == []
    assert report.agree >= 4346
    assert report.agree + len(report.refused) == 4421


def test_fv_and_pv_are_excels_to_the_last_bit():
    book = read(PAPER)
    cells = book.sheets["cases"].cells
    asked = [("cases", r, 2) for (r, c), x in cells.items() if c == 1 and x.value.startswith(("FV(", "PV(", "ROUNDUP(", "MOD("))]
    report = verify(book, constants(book), asked, tolerance=0.0, everything=True, slack=0.0)
    assert report.differ == [] and report.agree > 400
