# unsheet

Turn an Excel workbook into clean Python you can read, and check every cell against Excel's own answers.

![A loan workbook with 99 formulas, and the 13 lines of Python logic that replace them](docs/images/before-after.png)

```
uvx unsheet model.xlsx
```

This writes a folder with ordinary Python: a dataclass holding every typed-in value, functions in calculation order,
a test against Excel's saved answers, and a report. The output does not need unsheet, Excel or any package to run.

> Not on PyPI yet. Until it is: `uv build`, then `uvx --from dist/unsheet-0.1.0-py3-none-any.whl unsheet model.xlsx`.

```python
from model import Inputs, calculate

base = calculate(Inputs())
dearer = calculate(Inputs(annual_rate=0.08))
```

## Results

<!-- results -->
Real business workbooks from the public Enron collection, split by owner before any was opened.
These workbooks were kept aside during development and scored once.

| | unsheet |
|---|---:|
| Workbooks | 2,800 |
| Formula cells | 5,862,576 |
| match | 5,451,762 |
| mismatch | 7,811 |
| unsupported | 165,427 |
| volatile | 237,576 |
| **Matched, of all cells that can be checked** | **96.92%** |
| Matched, of supported cells only | 99.857% |
| Average over workbooks | 97.27% |
| Workbooks where every such cell matches | 90.78% |

The same comparison on a random part of them, with the same cells, rules and time limit:

| | unsheet | pycel | formulas |
|---|---:|---:|---:|
| Workbooks | 200 | 200 | 200 |
| Formula cells | 292,406 | 292,406 | 292,406 |
| match | 282,240 | 138,517 | 107,534 |
| mismatch | 641 | 3 | 187 |
| unsupported | 9,464 | 153,825 | 184,624 |
| volatile | 61 | 61 | 61 |
| **Matched, of all cells that can be checked** | **96.54%** | **47.38%** | **36.78%** |
| Matched, of supported cells only | 99.773% | 99.998% | 99.826% |
| Average over workbooks | 97.3% | 81.91% | 83.23% |
| Workbooks where every such cell matches | 90.77% | 66.15% | 75.9% |

A few large workbooks hold most of the cells, so look at the average over workbooks too. When pycel and formulas give an answer it is almost always right, slightly more often than unsheet; they leave many more cells without an answer. `python bench/check_rivals.py` checks that both really calculate.

On the 6,420 development workbooks, which were used to find and fix mistakes, 95.75% of the cells that can be checked match (`python bench/score_dev.py --all` on 2026-12-28).

Made with `python bench/score_holdout.py` on 2026-12-28, 120 seconds per workbook at most.
Some mismatches are saved values that Excel itself had not brought up to date. They are counted against unsheet.
<!-- /results -->

## How checking works

An `.xlsx` file stores each formula together with the last value Excel calculated for it. unsheet uses those values as an
answer key, never as a source:

1. It writes the code from the formulas and typed-in values only. A test changes every saved answer and checks that
   the generated code stays the same.
2. It runs the code in a separate process and gives **every** formula cell one of four results. They always add up to the total.

| Result | Meaning |
|---|---|
| match | equal to Excel's value: numbers within 1e-9 (relative or absolute), anything else exactly |
| mismatch | the code gives something else |
| unsupported | not converted, or it depends on a cell that was not |
| volatile | depends on today's date or a random number, so there is nothing fixed to compare with |

3. If a block does not match, it is written again in a simpler or stricter form. That form is kept only if it helps.

Using an unsupported value raises an error that says why.

Saved answers prove one set of inputs. The tests therefore also change the inputs of synthetic workbooks at random and
compare the code with [IronCalc](https://github.com/ironcalc/IronCalc), an independent engine.

## What it handles

* Copied formulas become one line: a comprehension, or a loop when each row needs the one before.
* Names come from headers, row labels, sections, tables and defined names. Sheets with the same formulas share one function.
* The report lists cells worth checking in the workbook itself, such as a typed-in number in a row of copied formulas.
* <!-- functions -->414 functions<!-- /functions -->, array formulas, shared formulas, structured references, 1900 and 1904 dates.
* `unsheet FILE [-o DIR] [--json] [--check]`. The exit code is not 0 when a cell does not match.
* `web/` runs the same code in the browser through Pyodide. The workbook never leaves the computer.

## Known limits

* **No macros or add-in functions.** VBA and functions such as Bloomberg's are reported as unsupported.
* **Newer functions are tested differently.** The dataset is from about 2001, so XLOOKUP, FILTER, LET and structured
  tables are checked only on generated workbooks and on examples recalled from Microsoft's documentation, not on real files.
* **Files must have been saved by Excel.** Workbooks written by a library often hold no saved answers, so their cells
  are converted but reported as unsupported because there is nothing to check against.
* **Circular references** are not solved, even when iterative calculation is on. The same goes for an `OFFSET` that could reach its own cell.
* `INDIRECT` on text from a cell, `CELL`, `LAMBDA`, data tables and `GETPIVOTDATA` are not supported.
* **Other workbooks and live data feeds become inputs** with the last values this file kept. If the file kept none, those cells are unsupported.
* **Inserting rows is a change to the code.** Lists have the length they had in the workbook.
* **Rounding can differ after you change an input.** Excel compares and subtracts with 15 digits, plain Python with about 17. Unsheet
  copies Excel's way only where the saved answers showed a difference, so a test such as `=A1+A2<A3` on nearly equal values may
  go the other way with new inputs. A result above 1.8e308 becomes `inf` inside the model, where Excel gives `#NUM!`.
* **Real workbooks read worse than the example above.** Sheets without clear headers give names such as `column_e`, and a calculation
  that is repeated in separate blocks of one sheet is written out once per block. (Identical sheets do share one function.)
* An input must keep its type: putting text or `None` where a number was can raise `TypeError`, where Excel gives an error value or 0.
* Formulas with more than about 400 chained steps are reported as unsupported.
* `SUBTOTAL` keeps the filter that was active when the file was saved.
* Text dates are read as month/day/year. Text is ordered by character code, not by language rules.
* `.xls` and password-protected files are not read. Formatting, charts and pivot tables are ignored.

## Comparison

| | Readable code | No runtime needed | Checks itself against the saved answers | Runs in the browser | Licence |
|---|---|---|---|---|---|
| **unsheet** | yes | yes | yes | yes | MIT |
| [pycel](https://github.com/dgorissen/pycel) | evaluates cell by cell | needs pycel | can validate | no | GPL-3.0 |
| [formulas](https://github.com/vinci1it2000/formulas) | builds a graph | needs formulas | no | not checked | EUPL-1.1 |

pycel and formulas solve a wider problem: running a workbook from Python. Choose them to *use* a spreadsheet, and
unsheet to *replace* one. No code was taken from either.

## Development

```
uv sync
uv run pytest tests -n 4
uv run ruff check .
uv run mypy
```

MIT licence.
