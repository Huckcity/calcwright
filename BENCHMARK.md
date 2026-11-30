# Calcwright benchmark: judged by Excel

**Question:** given an Excel workbook's inputs, does Calcwright produce the values Excel produces?

**Judge:** Excel itself. Every workbook saved by Excel stores the value Excel computed for each formula
cell. Calcwright loads the workbook, ignores those stored values, recalculates every formula from the
inputs, and compares each result with Excel's stored value.

**Match rule:** numbers equal within 1e-9 relative (or 1e-12 absolute, for cancellation residue near zero);
text, logical and error values exactly equal.

## Corpus

The [Enron spreadsheet corpus](https://figshare.com/articles/dataset/Enron_Spreadsheets_and_Emails/1221767)
(Hermans and Murphy-Hill, 2015): 15,871 real business workbooks (trading positions, valuation models,
budgets, schedules) converted to .xlsx by Microsoft Excel 2013. Excel fully recalculates files from older
versions when it opens them, so the stored values are Excel 2013's own results. The workbooks are not
redistributed here; the figshare link above has them.

## Results (calcwright 0.1.0, full corpus)

| | |
|---|---:|
| Workbooks | 15,871 |
| Auto-calculation Excel workbooks with formulas | 8,133 |
| Formula cells scored | **15,403,944** |
| Identical to Excel (≤1e-9) | **15,392,226 (99.924%)** |
| Within 1e-6 relative | 99.935% |
| Workbooks reproduced with zero differences | 7,977 of 8,133 (98.1%) |
| Time for the whole corpus (16-core desktop) | 56 s |

Formulas using only operators and references (no functions): 8,597,900 cells, 99.920% identical.

### Not scored, and why (every exclusion is counted)

| Excluded | Cells / workbooks | Reason |
|---|---:|---|
| Depends on `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `CELL`, `INFO` | 1,006,248 cells | The stored value came from another moment or machine |
| Calls a VBA macro or add-in function (e.g. `HPVAL`, `BLP`) | 127,780 cells | Calcwright doesn't run VBA or XLLs |
| Workbook saved in manual-calculation mode, or iterative with circular references | 1,087 workbooks (4.23M cells) | Stored values are stale or depend on iteration history; Calcwright still matches 97.2% of them |

### Independent re-judging

`bench/judge.py` (MIT) reads Excel's stored values with **openpyxl**, independently of Calcwright's own
file reader, and compares them with `calcwright dump` output. On a random 1,000-workbook sample:
**2,004,155 cells, 99.982% identical** (it doesn't skip VBA/add-in cells, hence slightly below the
99.985% that Calcwright's own judge reports on the same sample).

### Head-to-head with LibreOffice

The same 1,000 random workbooks, the same cells and exclusions, the same judge. LibreOffice
26.8 runs headless with *recalculate on load: always*. We verified it really recalculates by
tampering with a stored value and checking that the value is replaced.

| Engine | Formula cells | Identical to Excel |
|---|---:|---:|
| **Calcwright 0.1.0** | 2,092,344 | **99.985%** |
| LibreOffice 26.8.3 (headless, forced recalculation) | 2,092,344 | 97.352% |

### By function (60 most used in the corpus)

| Function | Formula cells using it | Identical to Excel | Rate |
|---|---:|---:|---:|
| `IF` | 3,109,297 | 3,106,675 | 99.916% |
| `SUM` | 1,568,710 | 1,567,155 | 99.901% |
| `VLOOKUP` | 948,287 | 947,799 | 99.948% |
| `MATCH` | 440,147 | 440,147 | 100.000% |
| `INDEX` | 396,444 | 396,444 | 100.000% |
| `MONTH` | 378,827 | 378,826 | 100.000% |
| `AND` | 370,403 | 370,399 | 99.999% |
| `YEAR` | 334,046 | 333,965 | 99.976% |
| `LEFT` | 308,874 | 308,826 | 99.984% |
| `ISNUMBER` | 291,339 | 291,339 | 100.000% |
| `FIND` | 264,747 | 264,747 | 100.000% |
| `AVERAGE` | 215,785 | 215,722 | 99.971% |
| `WEEKDAY` | 199,668 | 199,668 | 100.000% |
| `DATE` | 129,936 | 129,935 | 99.999% |
| `MID` | 115,498 | 115,498 | 100.000% |
| `MAX` | 111,697 | 111,629 | 99.939% |
| `SUMIF` | 108,420 | 108,404 | 99.985% |
| `CONCATENATE` | 92,924 | 92,924 | 100.000% |
| `COUNTIF` | 92,331 | 92,319 | 99.987% |
| `ISNA` | 84,351 | 84,351 | 100.000% |
| `ROUND` | 79,497 | 79,457 | 99.950% |
| `CHOOSE` | 70,140 | 70,140 | 100.000% |
| `OR` | 56,974 | 56,940 | 99.940% |
| `OFFSET` | 51,480 | 51,478 | 99.996% |
| `VALUE` | 47,840 | 47,806 | 99.929% |
| `SUBTOTAL` | 44,626 | 44,626 | 100.000% |
| `LN` | 39,648 | 39,648 | 100.000% |
| `ABS` | 35,400 | 35,365 | 99.901% |
| `RIGHT` | 34,486 | 34,461 | 99.927% |
| `SQRT` | 28,558 | 28,558 | 100.000% |
| `HOUR` | 27,274 | 27,274 | 100.000% |
| `EOMONTH` | 26,308 | 26,308 | 100.000% |
| `HLOOKUP` | 25,787 | 25,770 | 99.934% |
| `LEN` | 24,935 | 24,912 | 99.908% |
| `ISERROR` | 22,102 | 21,080 | 95.376% |
| `NA` | 21,657 | 21,657 | 100.000% |
| `DAY` | 19,762 | 19,762 | 100.000% |
| `TEXT` | 19,053 | 19,045 | 99.958% |
| `DATEVALUE` | 19,030 | 19,030 | 100.000% |
| `MIN` | 15,618 | 15,360 | 98.348% |
| `STDEV` | 15,316 | 15,283 | 99.784% |
| `TRANSPOSE` | 12,786 | 12,784 | 99.984% |
| `EDATE` | 12,166 | 12,166 | 100.000% |
| `DAVERAGE` | 11,148 | 11,144 | 99.964% |
| `EXP` | 10,534 | 10,534 | 100.000% |
| `ROW` | 8,775 | 8,773 | 99.977% |
| `PMT` | 8,208 | 8,177 | 99.622% |
| `PPMT` | 8,016 | 8,016 | 100.000% |
| `ISERR` | 7,970 | 7,970 | 100.000% |
| `EXACT` | 7,180 | 7,180 | 100.000% |
| `INDIRECT` | 5,710 | 5,710 | 100.000% |
| `LOOKUP` | 5,601 | 5,601 | 100.000% |
| `COLUMN` | 5,345 | 5,345 | 100.000% |
| `PRODUCT` | 5,223 | 5,223 | 100.000% |
| `NORMDIST` | 4,729 | 4,729 | 100.000% |
| `COUNT` | 4,721 | 4,721 | 100.000% |
| `COUNTA` | 3,693 | 3,692 | 99.973% |
| `POWER` | 3,340 | 3,340 | 100.000% |
| `YEARFRAC` | 2,716 | 2,716 | 100.000% |
| `NPV` | 2,488 | 2,413 | 96.986% |

### Apache POI test workbooks

Excel-saved workbooks from Apache POI's test suite (function edge cases, formats, tables): 118 auto-calc
Excel workbooks, 30,982 formula cells, **98.41% identical**; 110 of 118 workbooks perfect. The remainder is
mostly POI's number-format torture tests (TEXT with literal characters inside fraction and exponent patterns)
and `GETPIVOTDATA`.

## Known differences

- **XIRR, IRR:** Excel stops iterating once it is within its documented 0.000001% tolerance. Calcwright
  returns the fully converged root, so results agree to about 8 significant digits, not all 15. This is the
  largest single source of differences (XIRR: 1,454 cells in the corpus) and of cells downstream of them.
- **Near-zero residue:** when a model subtracts two large, nearly equal numbers, the result is rounding
  noise (e.g. 3e-11 vs 4e-11). Both engines are "zero"; the judge still counts these as different.
- **External workbooks:** references into other files are read from the link cache saved in the
  workbook. Lookups that need cells Excel didn't cache can differ.
- **Not supported:** VBA macros, add-in functions, `GETPIVOTDATA`, refreshing external data, number
  formats specific to non-English Excel locales, legacy binary .xls.

## Reproduce

```bash
calcwright verify --list files.txt -j 16 --funcstats      # Calcwright's judge
python bench/judge.py files.txt                            # independent openpyxl judge
```
