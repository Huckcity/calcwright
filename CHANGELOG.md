# Changelog

## 0.1.4

- `^` and `POWER` with a whole-number exponent now compute the power the way Excel does, by repeated squaring,
  and match Excel's saved values bit for bit. Before, they used the correctly rounded power from 0.1.3, which
  is closer to the exact answer but differs from Excel in the last digit: `=(1-0.05)^4` gave
  0.8145062499999999 where Excel saves 0.81450625. On the 15,871 Enron workbooks, `verify --strict` finds
  92,821 more bit-identical cells (divergent cells down from 343,926 to 251,105) and 16 more workbooks exact,
  with no cell worse. Fractional exponents, the financial functions and `mathDigest()` don't change.
- The CLI archives, Python wheels and npm package carry the licence (`LICENSE`) and a `THIRD-PARTY-NOTICES.txt`
  listing every bundled open-source component and its licence. Wheels up to 0.1.3 shipped an empty licence file.

## 0.1.3

- One maths library on every platform. `EXP`, `LN`, `LOG`, `LOG10`, `POWER` and `^`, the trigonometric and
  hyperbolic functions, the complex-number functions and every statistical or financial function built on them now
  use correctly rounded implementations ([pxfm](https://crates.io/crates/pxfm), plus Calcwright's own `hypot`)
  instead of whatever the platform provides. Results are the same bits on Linux (glibc or the static musl CLI),
  macOS, Windows and in the browser, so `verify --strict` gives one verdict wherever you run it. In 0.1.2 the
  static Linux CLI found 55 divergent cells in Apache POI's `47813.xlsx` and the Python wheel 12; both now find 11.
- `ATANH` of a negative number is now correctly rounded. 0.1.2 used Rust's own formula, which loses precision
  near −1: `ATANH(-0.99999)` was out by about 1 part in 10^12 (7,591 ulps).
- Node/browser: `mathDigest()` returns a digest of the maths library's results, equal on every platform.
- Browser checker: a strict, bit-for-bit comparison option.
- Linux CLI (static musl): mimalloc replaces musl's allocator, which serialised threads. Timed on the released
  binaries, `verify -j 12` over the 15,871 Enron workbooks spends 17–30 s in the kernel, against 60–64 s for 0.1.2.

## 0.1.2

- `calcwright verify --strict`: bit-for-bit comparison with the values saved in the file, every formula cell with
  a saved value compared (including VBA/add-in calls), a per-workbook verdict (`EXACT`, `DIVERGED`, `NO-CHECK`),
  every divergent cell with `--details all`, and exit codes for CI (0 exact, 1 diverged, 2 unreadable).
- `calcwright verify --json` prints one object per workbook with counts and divergences.
- Python: `Workbook.verify(limit=20, strict=False)` returns `verdict`, `divergent`, `no_cached_value`,
  `unknown_function_cells` and `saved_by`; `limit=None` lists every divergence. Tolerant mode now skips cells
  calling unknown functions, as the CLI always has.
- The command-line and Python verifiers share one implementation in the engine (`calcwright::verify`).
- Known: strict verdicts on maths-library functions (trigonometric, exponential, logarithmic, power) can differ
  in the last bit between builds, because each build uses its platform's maths library.

## 0.1.1

Published to PyPI and npm (`pip install calcwright`, `npm install calcwright`); package READMEs.

## 0.1.0

First release: engine, CLI, Python and Node packages, browser checker.
