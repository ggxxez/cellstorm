"""Build excel_cases.xlsx, a question paper for Microsoft Excel.

Open the file in Excel (the free web version will do), save it, and run `cellstorm check` on it. Excel stores its answers in
the file, and the check compares every one of them. The file asks for a full recalculation when it is opened.
"""
import itertools
import sys

from openpyxl import Workbook
from openpyxl.workbook.properties import CalcProperties

NEW = ("STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "IFNA", "XOR")  # stored with a prefix in the file
NUMBERS = [0, 0.5, 1, -1, 2.5, -2.5, 1.005, 2.675, -2.675, 0.285, 1.15, 1e-9, 7, 99.995, 123456.785, -123456.785, 1e10, 0.1 + 0.2, 3.0000000000000004, 1e15]
LISTS = {  # columns of the sheet Lists, from row 1
    "A": [1, 2, 3, 5, 8, 13, 21, 34],  # ascending
    "B": [34, 21, 13, 8, 5, 3, 2, 1],  # descending
    "C": [4, "x", None, True, "7", 2.5, "", -3],  # everything mixed
    "D": [2, 2, 5, 5, 5, 9, 9, 1],  # repeats, not sorted
    "E": ["ant", "Bee", "cat", "ant", "DOG", "bee", "eel", "fox"],
    "F": [10, 20, 30, 40, 50, 60, 70, 80],
    "G": [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8],
    "H": [None] * 8,
    "I": ["a", "b", "c", "d", "e", "f", "g", "h"],
    "J": [-1000, 300, 420, 680, None, None, None, None],
    "K": [-100, 230, -132, None, None, None, None, None],  # two rates solve this one
    "L": [-1000, 100, 100, 100, None, None, None, None],  # a negative rate
    "M": [True, False, True, True, None, None, None, None],
    "N": [1, 1, 1, 1, 1, 1, 1, 1],
}


def cases():
    """(formula with {a}, {b}, {c} for input cells, the input values)"""
    for x in NUMBERS:
        for f in ("ABS({a})", "SIGN({a})", "INT({a})", "TRUNC({a})", "SQRT({a})", "LN({a})", "LOG10({a})", "LOG({a})", "LOG({a},2)", "N({a})", "NOT({a})",
                  "ISNUMBER({a})", "ISERROR(1/{a})", "ISERR(1/{a})", "ISNA(1/{a})", "IFERROR(1/{a},-1)", "IFNA(1/{a},-1)", "IFNA(MATCH({a},Lists!$A$1:$A$8,0),-1)",
                  "{a}%", "-{a}^2", "{a}*(1/3)*3={a}", "IF({a},\"yes\",\"no\")", "IF({a}>0,{a})", "IF({a}>0,{a},\"none\")", "ISTEXT(IF({a}>0,{a},\"none\"))",
                  "ISBLANK({a})", "SUM(IF({a}>0,{a},\"none\"),1)"):
            yield f, (x,)
        for d in range(-3, 5):
            for f in ("ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC"):
                yield f"{f}({{a}},{d})", (x,)
        if abs(x) < 700:
            yield "EXP({a})", (x,)
        if abs(x) < 1e6:
            for f in ("SIN", "COS", "TAN", "ATAN"):
                yield f"{f}({{a}})", (x,)
    for a, b in itertools.product([10, -10, 7.5, -7.5, 0, 0.3, 1e6], [3, -3, 0.1, 2.5, 0, -0.7]):
        for f in ("MOD({a},{b})", "{a}/{b}", "{a}^{b}", "POWER({a},{b})", "{a}-{b}*INT({a}/{b})", "XOR({a}>1,{b}>1)", "XOR({a},{b})", "AND({a},{b})", "OR({a},{b})"):
            yield f, (a, b)
    for a, b, c in ((0.1, 0.2, 0.3), (1.1, 1, 0.1), (100.1, 100, 0.1), (4.35, 4, 0.35), (1e15, 0.3, 1e15), (0.7, 0.1, 0.8)):
        for f in ("{a}+{b}-{c}", "{a}-{b}-{c}", "({a}-{b}-{c})", "{a}+{b}={c}", "{a}-{b}={c}", "{a}-{b}<{c}", "{a}-{b}>={c}", "SUM({a},-{b},-{c})", "IF({a}+{b}>{c},1,0)"):
            yield f, (a, b, c)
    columns = [f"Lists!${c}$1:${c}$8" for c in LISTS]
    for area in columns:
        for f in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "SUMSQ", "STDEV", "STDEV.S", "STDEVP", "STDEV.P", "VAR", "VAR.S", "VARP", "VAR.P", "AND", "OR", "XOR"):
            yield f"{f}({area})", ()
            yield f"{f}({area},{{a}})", (3.5,)
        for code in (*range(1, 12), *range(101, 112)):
            yield f"SUBTOTAL({code},{area})", ()
    for f in ("STDEV", "STDEVP", "VAR", "VARP", "AVERAGE"):
        yield f"{f}({{a}})", (3.5,)
    tests = ["5", "\"5\"", "\"=5\"", "\">3\"", "\">=5\"", "\"<5\"", "\"<=2\"", "\"<>5\"", "\"ant\"", "\"BEE\"", "\"<>ant\"", "\"7\"", "7", "{a}"]
    for column, test in itertools.product("ABCDEH", tests):
        area, given = f"Lists!${column}$1:${column}$8", (5,) if test == "{a}" else ()
        yield f"COUNTIF({area},{test})", given
        yield f"SUMIF({area},{test},Lists!$F$1:$F$8)", given
        yield f"SUMIF({area},{test})", given
        yield f"AVERAGEIF({area},{test},Lists!$F$1:$F$8)", given
        yield f"COUNTIFS({area},{test},Lists!$F$1:$F$8,\">20\")", given
        yield f"SUMIFS(Lists!$F$1:$F$8,{area},{test},Lists!$G$1:$G$8,\"<0.7\")", given
    for x in (0, 0.9, 1, 1.5, 2, 3, 5, 7, 8, 8.5, 9, 34, 40, -1):
        for area in ("A", "B", "D"):
            for kind in (0, 1, -1):
                yield f"MATCH({{a}},Lists!${area}$1:${area}$8,{kind})", (x,)
        for f in ("VLOOKUP({a},Lists!$A$1:$G$8,6)", "VLOOKUP({a},Lists!$A$1:$G$8,6,TRUE)", "VLOOKUP({a},Lists!$A$1:$G$8,6,FALSE)", "VLOOKUP({a},Lists!$D$1:$G$8,2,FALSE)",
                  "VLOOKUP({a},Lists!$A$1:$C$8,3,FALSE)", "VLOOKUP({a},Lists!$A$1:$G$8,9,FALSE)", "HLOOKUP({a},Wide!$A$1:$H$3,2)", "HLOOKUP({a},Wide!$A$1:$H$3,3,FALSE)",
                  "LOOKUP({a},Lists!$A$1:$A$8,Lists!$F$1:$F$8)", "INDEX(Lists!$F$1:$F$8,{a})", "INDEX(Wide!$A$2:$H$2,{a})", "INDEX(Lists!$F$1:$G$8,{a},2)", "INDEX(Lists!$C$1:$C$8,{a})",
                  "CHOOSE({a},10,\"b\",Lists!$F$3,TRUE)"):
            yield f, (x,)
    for name in ("ant", "ANT", "bee", "zebra"):
        yield f"MATCH(\"{name}\",Lists!$E$1:$E$8,0)", ()
        yield f"MATCH(IF({{a}}>0,\"{name}\",\"cat\"),Lists!$E$1:$E$8,0)", (1,)
        yield f"VLOOKUP(IF({{a}}>0,\"{name}\",\"cat\"),Lists!$E$1:$G$8,2,FALSE)", (1,)
        yield f"IF({{a}}>0,\"{name}\",1)=\"ANT\"", (1,)
    for f in ("SUMPRODUCT(Lists!$A$1:$A$8,Lists!$F$1:$F$8)", "SUMPRODUCT(Lists!$A$1:$A$8*Lists!$F$1:$F$8)", "SUMPRODUCT((Lists!$D$1:$D$8={a})*Lists!$F$1:$F$8)",
              "SUMPRODUCT(--(Lists!$D$1:$D$8>{a}),Lists!$F$1:$F$8)", "SUMPRODUCT(Lists!$C$1:$C$8,Lists!$F$1:$F$8)", "SUMPRODUCT((Lists!$D$1:$D$8>{a})*(Lists!$G$1:$G$8<0.6))",
              "SUMPRODUCT(Lists!$A$1:$A$8,Lists!$F$1:$F$7)", "SUMPRODUCT(Lists!$M$1:$M$4,Lists!$F$1:$F$4)", "SUMPRODUCT(Lists!$M$1:$M$4*Lists!$F$1:$F$4)"):
        for x in (2, 5, 9):
            yield f, (x,)
    for y, m, d in ((2024, 2, 29), (2023, 2, 29), (2024, 14, 1), (2024, 0, 15), (2024, -5, 31), (2000, 3, 0), (1900, 3, 1), (99, 12, 31), (2026, 12, 400), (2026.9, 6.9, 15.9), (2100, 2, 29), (9999, 12, 31)):
        yield "DATE({a},{b},{c})", (y, m, d)
    for day in (61, 100, 366, 367, 36585, 36586, 44255, 44256, 45350, 45351, 45352, 45657, 45658, 46386, 73110, 45351.75):
        for f in ("YEAR({a})", "MONTH({a})", "DAY({a})", "WEEKDAY({a})", "WEEKDAY({a},1)", "WEEKDAY({a},2)", "WEEKDAY({a},3)", "DATE(YEAR({a})+1,MONTH({a}),DAY({a}))"):
            yield f, (day,)
        for months in (0, 1, -1, 12, 13, -13, 1.9):
            if day > 500:
                yield "EDATE({a},{b})", (day, months)
                yield "EOMONTH({a},{b})", (day, months)
    for rate, n in itertools.product((0, 0.005, 0.01, 0.08, -0.01), (1, 12, 36, 360)):
        for tail in ("", ",0", ",500", ",500,1", ",,1", ",0,1"):
            yield f"PMT({{a}},{{b}},{{c}}{tail})", (rate, n, -10000)
            yield f"FV({{a}},{{b}},{{c}}{tail})", (rate, n, -100)
            yield f"PV({{a}},{{b}},{{c}}{tail})", (rate, n, -100)
        for period in (1, 7, 12, n, n + 1, 0):
            yield f"IPMT({{a}},{period},{{b}},{{c}})", (rate, n, -10000)
            yield f"PPMT({{a}},{period},{{b}},{{c}})", (rate, n, -10000)
            yield f"PPMT({{a}},{period},{{b}},{{c}},500)", (rate, n, -10000)
    for rate in (0, 0.05, 0.1, -0.05, 1):
        for column in "ACFJ":
            yield f"NPV({{a}},Lists!${column}$1:${column}$8)", (rate,)
        yield "NPV({a},{b},{c})", (rate, 100, -50)
    for column in "AJKL":
        yield f"IRR(Lists!${column}$1:${column}$8)", ()
        yield f"IRR(Lists!${column}$1:${column}$8,0.2)", ()
    yield "PI()", ()
    yield "TRUE()", ()
    yield "FALSE()", ()
    yield "NA()", ()


def build(path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Cases"
    sheet.append(["Question", "Answer", "a", "b", "c"])
    lists, wide = wb.create_sheet("Lists"), wb.create_sheet("Wide")
    for column, values in LISTS.items():
        for r, v in enumerate(values, 1):
            if v is not None:
                lists[f"{column}{r}"] = v
    for c in range(8):
        wide.cell(1, c + 1, LISTS["A"][c])
        wide.cell(2, c + 1, LISTS["F"][c])
        wide.cell(3, c + 1, LISTS["I"][c])
    row = 1
    for formula, given in dict.fromkeys(cases()):
        row += 1
        asked = formula.format(a=f"C{row}", b=f"D{row}", c=f"E{row}")
        sheet.cell(row, 1, "'" + asked if asked[0] in "=+-" else asked).data_type = "s"
        stored = asked
        for f in NEW:
            stored = stored.replace(f"{f}(", f"_xlfn.{f}(")
        sheet.cell(row, 2, "=" + stored)
        for i, v in enumerate(given):
            sheet.cell(row, 3 + i, v)
    sheet.column_dimensions["A"].width = 60
    sheet.column_dimensions["B"].width = 24
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    wb.save(path)
    return row - 1


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else "excel_cases.xlsx"
    print(f"{build(target):,} questions in {target}")
