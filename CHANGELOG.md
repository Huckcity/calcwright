# Changelog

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
