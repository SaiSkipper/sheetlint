# sheetlint

[![ci](https://github.com/SaiSkipper/sheetlint/actions/workflows/ci.yml/badge.svg)](https://github.com/SaiSkipper/sheetlint/actions/workflows/ci.yml)

Find the mistakes that make Excel workbooks give wrong numbers, before someone makes a
decision with them.

A budget, a price list or a sales report can look right and still be wrong. Someone types a
number over a formula, so a column stops updating. A total's range stops one row short. A
quantity is stored as text, and `SUM` skips it. A VAT rate is written into 300 formulas
instead of one cell. Excel shows none of this. sheetlint reads an `.xlsx` or `.xlsm` file and
lists each of these problems, with the cell and a plain explanation. It only reads the
workbook and never changes it.

```text
$ sheetlint examples/quarterly-budget.xlsx
quarterly-budget.xlsx:Sales!E2: warning: 1.16 is written into =D2*1.16 (in 6 cells: E2, E3, E4 and 3 more); put it in its own labelled cell so it can be seen and changed in one place [hardcoded-number]
quarterly-budget.xlsx:Sales!B4: warning: '45' is stored as text, not a number; SUM and other totals skip it [number-as-text]
quarterly-budget.xlsx:Sales!D5: warning: the number 760 is typed where the formula copied from D4 (=B4*C4) to D7 should be; was the formula typed over? [overwritten-formula]
quarterly-budget.xlsx:Sales!D6: warning: 50 is written into =B6*C6+50; put it in its own labelled cell so it can be seen and changed in one place [hardcoded-number]
quarterly-budget.xlsx:Sales!D6: warning: =B6*C6+50 differs from the formula around it (D4: =B4*C4, D7: =B7*C7) [inconsistent-formula]
quarterly-budget.xlsx:Sales!D9: warning: =SUM(D2:D6) stops before D7, which holds a number too; the total leaves it out [sum-skips-cells]
quarterly-budget.xlsx:Costs!B8: error: shows #DIV/0!: a division by zero or by an empty cell. 1 other cell shows an error because of it [error-value]
quarterly-budget.xlsx:Summary!B3: error: 3 formulas depend on each other in a loop: B3, B4, B5 [circular]
quarterly-budget.xlsx:Summary!B5: warning: 0.1 is written into =B4*0.1; put it in its own labelled cell so it can be seen and changed in one place [hardcoded-number]
quarterly-budget.xlsx:Old rates: note: the sheet is hidden (1 filled cell) [hidden-sheet]
quarterly-budget.xlsx: 4 sheets, 74 filled cells, 25 formulas: 2 errors, 7 warnings, 1 note
```

The same results as a page to send to whoever owns the workbook
([`docs/example-report.html`](docs/example-report.html)):

```sh
sheetlint budget.xlsx --format html -o report.html
```

## The window

For people who don't use a command line there is a small window: choose a workbook, see the
problems, double-click one for every cell it covers, and save the report as a page. Start it
with `sheetlint-app`, or double-click `app.pyw` in a copy of this repository.

![The sheetlint window listing the problems in the example budget](docs/app.png)

## The checks

| check | level | what it finds |
|---|---|---|
| `error-value` | error | cells showing `#DIV/0!`, `#REF!`, `#N/A` and the rest. An error is reported where it starts, with the cells it spreads to listed under it, so one mistake isn't reported twenty times |
| `broken-reference` | error | formulas that still hold `#REF!` where deleted cells used to be |
| `broken-name` | error | defined names that point at deleted cells |
| `circular` | error | formulas that depend on their own result, directly or through other cells, sheets and names |
| `sum-skips-cells` | warning | `=SUM(B2:B9)` under a column that goes on to B10 |
| `inconsistent-formula` | warning | one formula in a copied column or row that was changed by hand |
| `overwritten-formula` | warning | a typed number in the middle of a copied formula: the classic "it was a formula last month" |
| `number-as-text` | warning | numbers stored as text in a column of numbers. Phone numbers, card numbers and headings like 2024 are left alone |
| `hardcoded-number` | warning | rates and other assumptions written into formulas, `10%` as well as `1.16`. A formula copied down 500 rows is reported once |
| `external-link` | warning | formulas that take numbers from another workbook |
| `hidden-sheet` | note | hidden sheets, and "very hidden" ones that only VBA can show |
| `volatile-function` | note | `INDIRECT` and `OFFSET`, which hide the cells a formula really uses |
| `no-saved-results` | note | the file has formulas but no calculated results, so error values can't be checked |

`sheetlint --checks` prints this list. `--skip hardcoded-number,hidden-sheet` leaves checks
out.

## Use it in a pipeline

The exit code says whether anything was found, so a workbook can be checked before it is
published or emailed:

| code | meaning |
|---|---|
| 0 | nothing at or above `--fail-on` (default `error`) |
| 1 | something was found |
| 2 | a file couldn't be read |

`--format json` gives every finding with its sheet, cell, check and the other cells it
covers. A GitHub Actions step that fails on warnings too:

```yaml
- run: pip install git+https://github.com/SaiSkipper/sheetlint
- run: sheetlint reports/*.xlsx --fail-on warning
```

## Download for Windows

**[Download SheetLint-windows.zip](https://github.com/SaiSkipper/sheetlint/releases/latest/download/SheetLint-windows.zip)**,
extract it and start `SheetLint.exe`. Python is not needed.

The program is built from this code by [GitHub Actions](.github/workflows/release.yml), but it is not signed with a
paid certificate. Windows may warn about it, and Smart App Control refuses to start it. If so, use Python as below.

## Install

Python 3.12 or newer:

```sh
pip install git+https://github.com/SaiSkipper/sheetlint
sheetlint --help
```

Or from a copy of this repository: `pip install -e .`, then `python -m sheetlint FILE`.

## How it works

- **Formula shapes.** Each formula is rewritten relative to its own cell, the way Excel's
  R1C1 notation sees it: `=B2*C2` in D2 and `=B3*C3` in D3 both become "the two cells to my
  left, multiplied". A column of copied formulas is one shape. A cell that breaks the shape,
  with copies of it above and below, was changed or typed over. A total at the end of a column
  has copies on one side only, so it isn't mistaken for one.
- **Results as Excel saved them.** The workbook is read twice: once for the formulas and once
  for the values Excel stored when it last calculated. That is how cells showing `#DIV/0!`
  are found without re-implementing Excel's 500 functions.
- **Loops in big sheets.** A running total like `=SUM($D$2:D500)` reads every formula above
  it, so linking each formula to every cell it reads grows with the square of the sheet.
  sheetlint links a reference to a few nodes of a segment tree over each column's formulas
  instead, and finds loops with Tarjan's algorithm. A sheet with 30,000 rows and 90,000
  formulas is checked in about 8 seconds on a desktop PC, most of it reading the file.
- **Untrusted files.** Workbooks are read with
  [defusedxml](https://pypi.org/project/defusedxml/), so XML tricks like the "billion laughs"
  are refused. A file that would unpack to more than 1 GB (a "zip bomb") is refused before it
  is opened (`--max-size` raises the limit). Old `.xls`, password-protected and `.xlsb` files
  get a message saying what to do instead of a stack trace. The HTML report escapes all text
  from the workbook and allows no scripts.

## Tests

65 tests, run on Windows and Ubuntu with Python 3.12 to 3.14. Each check is tested on small
workbooks built in the test, both with the mistake and without it, and
[`tests/test_false_alarms.py`](tests/test_false_alarms.py) holds correct workbooks that only look wrong. The tests write the
results Excel would have saved straight into the workbook's XML, so error values are tested
without Excel. Other tests cover the file safety checks, the command line, the JSON and HTML
reports, the window (where there is a display), and Arabic sheet and file names.

```sh
pip install -e ".[dev]"
pytest
ruff check .
```

## Layout

| path | what's there |
|---|---|
| `src/sheetlint/refs.py` | reading references and turning formulas into shapes |
| `src/sheetlint/workbook.py` | opening a workbook safely and collecting its cells |
| `src/sheetlint/rules.py` | the checks |
| `src/sheetlint/lint.py` | running the checks on one workbook |
| `src/sheetlint/report.py` | text, JSON and HTML reports |
| `src/sheetlint/cli.py` | the command line |
| `src/sheetlint/app.py` | the window |
| `examples/make_example.py` | builds the example budget with its mistakes |
| `docs/design.md` | why it works this way, and what it doesn't try to do |

## License

MIT
