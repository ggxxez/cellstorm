"""Build rent_or_buy.xlsx: is it better to buy a home or to rent and invest? 30 years, month by month.

The workbook contains four mistakes of the kind found in real spreadsheets. `cellstorm hunt` should find them all.
LibreOffice recalculates the file, so that it holds computed values as a file saved by Excel does.
"""
import pathlib
import subprocess
import sys

from openpyxl import Workbook

MONTHS = 360


def build(path):
    wb = Workbook()
    a = wb.active
    a.title = "Inputs"
    rows = [
        ("Home price", 740000), ("Deposit", 160000), ("Mortgage rate", 0.061), ("Home growth", 0.035),
        ("Rent per month", 2900), ("Rent growth", 0.03), ("Investment return", 0.065), ("Upkeep, share of price", 0.01),
        ("Council rates per year", 2400),  # mistake: no formula reads this
        ("Take-home pay per month", 8200), ("Pay growth", 0.03), ("Living costs per month", 3300), ("Inflation", 0.027),
    ]
    for r, (name, value) in enumerate(rows, 1):
        a.cell(r, 1, name)
        a.cell(r, 2, value)
    a["D1"], a["E1"], a["F1"] = "Price from", "Duty rate", "Duty table"
    for r, (start, rate) in enumerate([(0, 0.014), (130000, 0.024), (440000, 0.038), (750000, 0.055), (2000000, 0.065)], 2):
        a.cell(r, 4, start)
        a.cell(r, 5, rate)
    a["A15"], a["B15"] = "Purchase duty", "=B1*VLOOKUP(B1,D2:E6,2,TRUE)"  # mistake: the top rate hits the whole price
    a["A16"], a["B16"] = "Loan", "=B1+B15-B2"
    a["A17"], a["B17"] = "Repayment", f"=-PMT(B3/12,{MONTHS},B16)"
    m = wb.create_sheet("Monthly")
    m.append(["Month", "Loan", "Interest", "Principal", "Home value", "Rent", "Pay", "Living", "Upkeep", "Buyer savings", "Renter savings"])
    for k in range(1, MONTHS + 1):
        r, p = k + 1, k
        first = k == 1
        m.append([
            k,
            "=Inputs!$B$16" if first else f"=B{p}-D{p}",
            f"=B{r}*Inputs!$B$3/12",
            f"=Inputs!$B$17-C{r}",
            "=Inputs!$B$1" if first else f"=E{p}*(1+Inputs!$B$4)^(1/12)",
            "=Inputs!$B$5" if first else f"=IF(MOD(A{r}-1,12)=0,F{p}*(1+Inputs!$B$6),F{p})",
            "=Inputs!$B$10" if first else f"=IF(MOD(A{r}-1,12)=0,G{p}*(1+Inputs!$B$11),G{p})",
            "=Inputs!$B$12" if first else f"=H{p}*(1+Inputs!$B$13)^(1/12)",
            f"=E{r}*Inputs!$B$8/12",
            f"=G{r}-H{r}-I{r}-C{r}-D{r}" if first else f"=J{p}*(1+Inputs!$B$7/12)+G{r}-H{r}-I{r}-C{r}-D{r}",
            f"=Inputs!$B$2+G{r}-H{r}-F{r}" if first else f"=K{p}*(1+Inputs!$B$7/12)+G{r}-H{r}-F{r}",
        ])
    m["F200"] = 4567  # mistake: a number typed over a formula
    end = MONTHS + 1
    s = wb.create_sheet("Summary")
    for r, (name, f) in enumerate([
        ("Buyer's wealth after 30 years", f"=Monthly!E{end}+Monthly!J{end}"),
        ("Renter's wealth after 30 years", f"=Monthly!K{end}"),
        ("Better choice", '=IF(B1>B2,"Buy","Rent")'),
        ("Buyer's lead", "=B1-B2"),
        ("Interest paid", f"=SUM(Monthly!C2:C{end})"),
        ("Total interest per dollar borrowed", "=B5/Inputs!B16"),
        # mistake: fails as soon as saving is not possible
        ("Months to rebuild the deposit after buying", "=LN(1+Inputs!B2*Inputs!B7/12/(Inputs!B10-Inputs!B12-Inputs!B17))/LN(1+Inputs!B7/12)"),
    ], 1):
        s.cell(r, 1, name)
        s.cell(r, 2, f)
    wb.save(path)


if __name__ == "__main__":
    out = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "rent_or_buy.xlsx").resolve()
    raw = out.with_name("raw") / out.name
    raw.parent.mkdir(exist_ok=True)
    build(raw)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out.parent), str(raw)], check=True, capture_output=True)
    raw.unlink()
    raw.parent.rmdir()
