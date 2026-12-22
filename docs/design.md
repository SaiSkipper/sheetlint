# sheetlint design

## Why

Spreadsheets run budgets, price lists, payroll and sales reports, and most of them are never
checked by anyone but their author. The mistakes that matter are rarely visible: a formula
typed over with last month's number, a total whose range stops one row short, a quantity
stored as text that `SUM` quietly skips. Excel's own error checking is off for many of these,
works one cell at a time, and can't run without Excel. sheetlint checks a whole workbook from
the command line and says, in plain words, which cell is wrong and why.

## Goals

- Find the mistakes that change numbers, with few false alarms: each warning should be worth
  opening the workbook for.
- Explain each finding in a sentence a non-programmer understands, with the cell to look at.
- Report one mistake once: an error that spreads to twenty cells, or a hard-coded rate in a
  formula copied down 500 rows, is one finding with the other cells listed under it.
- Never change the workbook.
- Be safe on files from strangers: no XML entity tricks, no zip bombs, no script in the
  HTML report.
- Work in a pipeline: exit codes, JSON, and a `--fail-on` level.

## Non-goals

- Calculating formulas. Excel has hundreds of functions; sheetlint reads the results Excel
  saved instead, and says so when a file has none.
- Fixing anything. Only the owner knows whether 760 in D5 is a typo or a deliberate override.
- Old `.xls` and binary `.xlsb` files. Both get a message saying to save as `.xlsx`.
- VBA, pivot tables and charts.

## Approaches considered

1. **Compare each formula with its immediate neighbours** (what Excel does). Simple, but two
   mistakes next to each other hide each other, because neither has matching neighbours.
2. **Majority shape of a whole column.** Catches neighbouring mistakes, but a total under the
   column, or a second table below the first, gets flagged.
3. **Majority shape of each unbroken run, counting only cells with copies on both sides
   (chosen).** A run ends at text or an empty cell, so headers and blank lines before totals
   split tables naturally. The main shape has to cover at least 60% of the run's formulas,
   so alternating patterns aren't flagged. Cells between the first and last copy that break
   the shape are reported; a total after the last copy is not.

For loops, linking each formula to every formula it reads is simplest, but a running total
(`=SUM($D$2:D500)` copied down) makes that quadratic: 30,000 rows took minutes. References
now link to segment-tree nodes over each column's formulas, which keeps the graph near
n log n, and Tarjan's algorithm finds the loops in one pass.

Mentioning a cell isn't always using it. `=ROWS(A$2:A5)` in A5 only counts rows, and
`=SUM(B2:INDEX(B:B,ROW()-1))` in B9 picks B8, so neither is a loop. References inside functions
that only ask where a cell is are left out, and so is an `INDEX` range that holds the formula's
own cell. A loop hidden behind such an `INDEX` is missed: calling a correct total an error is
worse.

## Shape of the code

- `refs.py`: parsing references and building formula shapes. No workbook access, so it is
  tested on strings.
- `workbook.py`: the safety checks on the file, then one pass over every cell into plain
  dictionaries (`formulas`, `results`, `numbers`, `texts`, `errors`) per sheet.
- `rules.py`: one function per check, each taking the `Book` and a shared `Graph` that keeps
  parsed references, shapes and column indexes so checks don't redo each other's work.
- `lint.py`, `report.py`, `cli.py`: running, writing, and the command line.
