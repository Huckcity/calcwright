# Calcwright

**Calculate Excel workbooks without Excel.** Calcwright is an Excel-compatible formula engine for
Python, Node, Rust and the command line. Load an .xlsx, set the inputs, read the outputs, and get the
numbers Excel would give, on a server, with no Office licence and no LibreOffice.

```python
import calcwright

wb = calcwright.load("pricing-model.xlsx")
wb["Inputs!B2"] = 120_000
print(wb["Quote!C10"])          # recalculated on read
wb.save("quote-1042.xlsx")      # opens in Excel with the new values
```

## Judged by Excel

Every workbook Excel saves stores the value it computed for each formula. We recompute every formula and
compare with Excel's answer, across the 15,871-workbook Enron corpus of real business spreadsheets:

| | |
|---|---:|
| Formula cells scored against Excel | 15,403,944 |
| Identical to Excel | **99.924%** (99.935% within 1e-6) |
| Workbooks reproduced with zero differences | 7,977 of 8,133 |
| Same 1,000 workbooks: Calcwright vs LibreOffice headless | **99.985%** vs 97.352% |
| Worksheet functions | 473 |

Method, exclusions, the per-function table and known differences: [BENCHMARK.md](BENCHMARK.md). The
independent judge is in [`bench/judge.py`](bench/judge.py) (MIT), so you can re-score any workbook yourself.

## Install

```bash
pip install calcwright   # Python 3.9+
npm install calcwright   # Node 18+
```
CLI binaries for Linux, macOS and Windows are on the [releases page](../../releases).

```bash
calcwright run model.xlsx Inputs!B2=42 --get Out!C10 -o out.xlsx
calcwright verify model.xlsx           # does it calculate the same outside Excel?
calcwright recalc generated.xlsx -o filled.xlsx   # fill values in files written by openpyxl
```

## Verify your own workbooks, cell for cell

Every workbook Excel saves carries Excel's own result for each formula. `calcwright verify` recalculates the
workbook and compares every formula cell with that saved value, so you can test Calcwright on your files rather
than trusting an aggregate figure.

```bash
calcwright verify --strict --details all model.xlsx
```

`--strict` counts a cell as matching only when the value Calcwright would write back is the one in the file:
numbers bit for bit, text, booleans and errors exactly. Every formula cell with a saved value is compared,
including calls to VBA or add-in functions. Only volatile cells (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`,
`RANDARRAY`) and cells with no saved value are left out, and both are counted. Without `--strict`, numbers may
differ by 1e-9 relative and unknown functions are skipped; that is the comparator behind the corpus figures.

Each workbook gets a verdict: `EXACT`, `DIVERGED` (with the sheet, cell, formula, saved value and Calcwright's
value for each divergent cell) or `NO-CHECK` (no formula cells with saved values). The exit code is 0 when every
workbook is exact, 1 when any diverges and 2 when a file cannot be read, so it works as a CI gate. `--json` prints
one object per workbook. `verify` runs on workbooks of any size without a licence. In Python:
`wb.verify(strict=True, limit=None)`.

Since 0.1.3, every function that needs a maths library (trigonometric, exponential, logarithmic and power functions,
and those built on them such as `PMT`) uses one correctly rounded implementation on every platform, so the CLI, the
Python wheel, the npm package and the browser checker give the same bits and the same strict verdict. On Apache POI's
47813.xlsx, 0.1.2 reported 12 strict divergences from the glibc Python wheel and 55 from the static musl Linux CLI;
0.1.3 reports 11 everywhere. Since 0.1.4, `^` and `POWER` with a whole-number exponent compute the power the way
Excel does, by repeated squaring, so `=(1-0.05)^4` gives Excel's 0.81450625 to the last bit; that is the same
arithmetic on every platform too.

Or check a workbook in your browser, with nothing uploaded: **https://calcwright.dev/check/**

## What it covers

Implicit intersection; array (CSE) and dynamic-array formulas with spill references; `LET`, `LAMBDA`,
`MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`; `XLOOKUP`, `FILTER`, `SORT`, `UNIQUE`; shared
formulas; structured table references; 3D references; sheet- and workbook-scope names; data tables;
iterative calculation; external-link caches; 1900/1904 date systems including the 1900 leap-year bug;
Excel's text collation, `TEXT` number formats and near-zero rounding. Results are written back into the
original file, with styles, charts, macros and names preserved.

## Licence

Free for workbooks of up to 2,000 formula cells. A **Developer** licence ($249, one developer) or a
**Team** licence ($990, up to 10 developers plus servers and CI) removes the limit and allows commercial
use. Both are one-time purchases with 12 months of updates; keys are checked offline.
[calcwright.dev/pricing](https://calcwright.dev/#pricing) · [Terms](https://calcwright.dev/legal/terms/)

The engine is closed source. This repository holds the documentation, the benchmark, the independent
judge, examples, the issue tracker and the release binaries.

Made by ALGD LTD, Northern Ireland (NI744090). Microsoft Excel is a trademark of Microsoft Corporation;
Calcwright is not affiliated with Microsoft.
