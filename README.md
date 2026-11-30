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
pip install calcwright --find-links https://github.com/Huckcity/calcwright/releases/expanded_assets/v0.1.0   # Python 3.9+
npm install https://github.com/Huckcity/calcwright/releases/download/v0.1.0/calcwright-0.1.0.tgz   # Node 18+
```
CLI binaries for Linux, macOS and Windows are on the [releases page](../../releases). PyPI and npm listings are
on the way; the commands above install the same builds from the GitHub release.

```bash
calcwright run model.xlsx Inputs!B2=42 --get Out!C10 -o out.xlsx
calcwright verify model.xlsx           # does it calculate the same outside Excel?
calcwright recalc generated.xlsx -o filled.xlsx   # fill values in files written by openpyxl
```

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
