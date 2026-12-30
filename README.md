# cellstorm

Compiles an Excel workbook to native code, runs it a million times, and finds the inputs that break it.

```
$ cellstorm hunt examples/rent_or_buy.xlsx

101,405 scenarios over 12 inputs and 7 outputs in 2.4 s
3,609 cells match the values saved in the file

Breaks
  Inputs!B10 (Take-home pay per month) = 6,980 (-15% from 8,200) gives #NUM! in Summary!B7 (Months to rebuild the deposit after buying)

Typed over a formula
  Monthly!F200 is the typed number 4,567 in the middle of a run of identical formulas

Jumps
  Summary!B4 (Buyer's lead) jumps from 212,944.04 to 127,475.92 when Inputs!B1 (Home price) passes 750,000

Tipping points
  Inputs!B1 (Home price) = 780,000 (+5% from 740,000) turns Summary!B3 (Better choice) from "Buy" to "Rent"

Does nothing
  Inputs!B9 (Council rates per year) looks like an input, but no formula reads it
```

Output shortened. The example has four planted mistakes, and it finds all four. The jump is a tax table that charges the top rate on the
whole price, so one more dollar on the price costs the buyer $85,000. You can type any finding into Excel to see it for yourself.

## Speed

One million scenarios of the example, a 30-year rent-or-buy model with 3,609 formulas:

| Engine | Per scenario | One million |
|---|---|---|
| LibreOffice 24.2 | 5.6 ms | 94 minutes (projected) |
| [formualizer](https://github.com/PSU3D0/formualizer) 0.18, a fast open-source engine in Rust | 1.95 ms | 33 minutes (projected) |
| **cellstorm, 1 thread** | 0.0013 ms | **1.3 seconds** |
| **cellstorm, 4 threads** | 0.0004 ms | **0.4 seconds** |

That is about 1,500 times formualizer and 4,400 times LibreOffice on one thread, with the same answers. Reading, compiling and checking the
file takes another 1.5 seconds, so for fewer than about 800 scenarios an ordinary engine is the better choice. Measured on a 4-core cloud
machine (Intel Xeon, AVX-512). The other engines were timed over 300 scenarios. I did not have Microsoft Excel to time.
Reproduce with `python bench/bench.py`.

## Is it right?

A fast wrong number is worse than none, so cellstorm refuses what it cannot reproduce and checks itself every time. I have no copy of Excel,
so I have not run it side by side with Excel myself. Excel stores its results inside every file it saves, and those are what I compare with.

- **On every compile** it recomputes each compiled cell from the file's own inputs and compares it with the value Excel saved in the file.
  If one differs, you get an error instead of results.
- **Against Excel's own answers** to 14,942 formulas about rounding, comparison, powers and errors: 14,753 the same, all but 17 of them to
  the last bit (those 17 use `PMT` and agree to 13 digits), 189 refused, none wrong. This is part of the test suite.
- **On real workbooks**, 3,000 drawn at random from two public collections and not used during development. 1,216 had formulas and could be tested:

| Formulas | |
|---|---|
| Same as the value Excel saved | 413,244 |
| Refused | 59,321 |
| Different | 10 |

Of the other files, 1,630 had no formulas and 154 were left out: 86 with more than 6,000 formulas, 35 that use Lotus 1-2-3 rules, 25 not saved
by Excel, 5 that took over 10 seconds and 3 set to calculate with rounded values.

Of the 10 differences, nine are in a file saved without recalculating, and one is rounding noise of 0.0000000004 in a balance that cancels to zero.
The first run on this sample also showed a real bug, since fixed: `SUMIF` missed numbers stored as text. So this sample is no longer unseen.

Real files confirm 65 of the 82 functions. The other 17, among them `MOD`, `IPMT` and `COUNTIFS`, are checked only against Python, LibreOffice or
their definition so far. `tests/excel/make_cases.py` writes 4,421 questions about all of them: open the file in Excel, save it, and run `cellstorm check`.

## How it works

1. **Read** formulas, constants and saved values straight from the `.xlsx` file.
2. **Cut.** Only cells that depend on a chosen input are compiled. The rest keep their saved value, so they may use any Excel function.
3. **Infer kinds.** Each cell gets the set of things it can be: number, logical, text or error. A check is generated only where it is needed.
4. **Generate** [LLVM](https://llvm.org) code that computes 8 scenarios at a time. Errors and texts travel inside the unused bits of a NaN, so
   `#DIV/0!` spreads through arithmetic at no cost. A power that many rows repeat, such as `(1+rate)^(1/12)`, is computed once. That alone made the
   example 13 times faster.
5. **Match Excel, not the textbook.** Excel compares 15 digits, rounds half away from zero in decimal, turns a nearly cancelled final subtraction into
   0, computes whole powers by repeated squaring, and reads `-2^2` as 4. The code brings its own `exp` and `ln`, because those of Linux, macOS and Windows
   differ in the last bit. The tests pass on all three, and on ARM.

`hunt` then moves each input on its own through about 2,000 values, narrows every break or jump down to neighbouring numbers, tries 65,536
random combinations, and cuts each failing one to the fewest inputs that still cause it.

## Use it

```sh
pip install git+https://github.com/ggxxez/cellstorm

cellstorm check model.xlsx          # recompute every formula and compare with the saved values
cellstorm hunt model.xlsx           # find inputs that break it
cellstorm run model.xlsx --scenarios in.csv --output Summary!B1:B4 --to out.csv
```

```python
import numpy as np
from cellstorm import Model

model = Model("rent_or_buy.xlsx", inputs=["Inputs!B1", "Inputs!B3"], outputs=["Summary!B4"])
result = model.run({"Inputs!B1": np.random.normal(740_000, 50_000, 1_000_000),
                    "Inputs!B3": np.random.uniform(0.05, 0.08, 1_000_000)})
print((result["Summary!B4"] > 0).mean())   # how often buying wins
```

## Limits

- 82 functions. Refused when they depend on an input: array formulas, building text, `INDIRECT` and `OFFSET`, table references, circular
  references, and the less common functions. `cellstorm check` lists what a file is missing.
- The self-check needs saved values. Files written by a library such as openpyxl have none until Excel or LibreOffice saves them.
- The self-check covers the inputs in the file. A branch that only other inputs reach relies on the tests above.
- `PMT` and its relatives agree with Excel to about 13 digits, not to the last bit.
- `RAND`, `NOW` and `TODAY` keep their saved value.
- `hunt` finds problems in the range it searches. Finding nothing is not proof that there are none.

## Related work

[excel_to_code](https://github.com/tamc/excel_to_code) translates workbooks to C, and [Monaco](https://runmonaco.com) sells a compiler for Monte Carlo
models. cellstorm adds the many-scenarios-at-once code, the check against Excel's saved values, and the search for breaking inputs. Excel's
number rules and the test answers come from the [Spreadsheet Accuracy Suite](https://github.com/MacJedi42/Spreadsheet-Accuracy-Suite), which asked Excel itself.

Built with Claude. MIT licence.
