"""The checks. Each takes a Book and yields Findings; RULES in model.py describes them."""

from __future__ import annotations

import re
import unicodedata
from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator

from . import refs
from .model import RULES, Finding
from .refs import Area, cell_name
from .workbook import Book, Cell, Sheet


def _finding(rule: str, sheet: str, cell: str, message: str, others: Iterable[str] = ()) -> Finding:
    return Finding(rule, RULES[rule].severity, sheet, cell, message, tuple(others))


def _position(name: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", name)
    if not m:
        return (0, 0)
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - 64
    return (int(m[2]), col)


def _cells_text(cells: list[str], limit: int = 3) -> str:
    cells = sorted(cells, key=_position)
    shown = ", ".join(cells[:limit])
    return shown if len(cells) <= limit else f"{shown} and {len(cells) - limit} more"


# ---- following references ----


class _Columns:
    """The formula cells of one sheet, by column, with rows sorted, so the formulas inside a
    reference are found by binary search instead of by visiting every cell it covers."""

    def __init__(self, sheet: Sheet):
        rows: dict[int, list[int]] = defaultdict(list)
        for col, row in sheet.formulas:
            rows[col].append(row)
        self.rows = {col: sorted(r) for col, r in rows.items()}
        self.columns = sorted(self.rows)

    def spans(self, area: Area) -> Iterator[tuple[int, int, int]]:
        """(column, first, last): positions in self.rows[column] of the formulas in the area."""
        first_col = bisect_left(self.columns, area.min_col)
        last_col = bisect_right(self.columns, area.max_col)
        for col in self.columns[first_col:last_col]:
            rows = self.rows[col]
            lo = bisect_left(rows, area.min_row)
            hi = bisect_right(rows, area.max_row) - 1
            if lo <= hi:
                yield col, lo, hi


class Graph:
    """Which cells each formula uses, resolved to sheets, names included. Results are kept,
    since several checks ask the same questions."""

    def __init__(self, book: Book):
        self.book = book
        self._by_name = {s.name.lower(): s for s in book.sheets}
        self._areas: dict[tuple[str, Cell], list[tuple[Sheet, Area]]] = {}
        self._shapes: dict[str, dict[Cell, str]] = {}
        self._columns: dict[str, _Columns] = {}

    def _sheet(self, name: str | None, default: Sheet) -> Sheet | None:
        return default if name is None else self._by_name.get(name.lower())

    def areas(self, sheet: Sheet, cell: Cell) -> list[tuple[Sheet, Area]]:
        """The areas the formula in `cell` reads, each on the sheet it belongs to."""
        key = (sheet.name, cell)
        found = self._areas.get(key)
        if found is not None:
            return found
        found = [area for ref in refs.references(sheet.formulas[cell]) for area in self._resolve(sheet, ref)]
        self._areas[key] = found
        return found

    def _resolve(self, sheet: Sheet, ref: str) -> list[tuple[Sheet, Area]]:
        """The cells a reference in a formula on `sheet` stands for."""
        area = refs.parse_area(ref)
        if area is not None:
            areas = [area]
        elif refs.is_external(ref):
            return []
        else:
            scope, name = refs.split_sheet(ref)
            areas = self.book.named(name, scope or sheet.name)
        found = []
        for a in areas:
            target = self._sheet(a.sheet, sheet)
            if target is not None:
                found.append((target, a))
        return found

    def inputs(self, sheet: Sheet, cell: Cell) -> list[tuple[Sheet, Area]]:
        """The areas whose results the formula in `cell` needs before it can be calculated.
        =ROWS(A$2:A5) in A5 doesn't need A5, and =SUM(B2:INDEX(B:B,ROW()-1)) in B9 doesn't
        pick B9, though both mention it."""
        found = []
        for ref, use in refs.uses(sheet.formulas[cell]):
            if use is refs.Use.PLACE:
                continue
            for target, area in self._resolve(sheet, ref):
                if use is refs.Use.SOME and target is sheet and area.contains(*cell):
                    continue
                found.append((target, area))
        return found

    def shapes(self, sheet: Sheet) -> dict[Cell, str]:
        if sheet.name not in self._shapes:
            self._shapes[sheet.name] = {cell: refs.shape(f, *cell) for cell, f in sheet.formulas.items()}
        return self._shapes[sheet.name]

    def columns(self, sheet: Sheet) -> _Columns:
        if sheet.name not in self._columns:
            self._columns[sheet.name] = _Columns(sheet)
        return self._columns[sheet.name]

    @staticmethod
    def cells_in(area: Area, wanted: dict[Cell, object]) -> Iterator[Cell]:
        """The cells of `wanted` (a small dict keyed by cell, like a sheet's errors) in the area."""
        if area.size <= len(wanted):
            for col in range(area.min_col, area.max_col + 1):
                for row in range(area.min_row, area.max_row + 1):
                    if (col, row) in wanted:
                        yield (col, row)
        else:
            for cell in wanted:
                if area.contains(*cell):
                    yield cell


# ---- errors ----

_ERROR_MEANING = {
    "#DIV/0!": "a division by zero or by an empty cell",
    "#REF!": "a reference to cells that were deleted",
    "#N/A": "a lookup that found nothing",
    "#VALUE!": "text where a number was expected",
    "#NAME?": "a misspelled function or name",
    "#NUM!": "an impossible calculation, such as the square root of a negative number",
    "#NULL!": "two ranges that don't meet",
    "#SPILL!": "a result that has no room to spill into",
    "#CALC!": "a calculation Excel couldn't do",
}


def error_values(book: Book, graph: Graph) -> Iterator[Finding]:
    """Cells showing an error. Cells that only pass on an error from a cell they use are
    counted under the cell where it starts, so one mistake is reported once."""
    for sheet in book.sheets:
        for cell, code in sorted(sheet.errors.items(), key=lambda kv: (kv[0][1], kv[0][0])):
            if cell in sheet.formulas and _inherits_error(sheet, cell, graph):
                continue
            followers = _followers_with_error(book, sheet, cell, graph)
            message = f"shows {code}: {_ERROR_MEANING.get(code, 'an error')}"
            if followers:
                count = "1 other cell shows" if len(followers) == 1 else f"{len(followers)} other cells show"
                message += f". {count} an error because of it"
            yield _finding("error-value", sheet.name, cell_name(*cell), message, followers)


def _inherits_error(sheet: Sheet, cell: Cell, graph: Graph) -> bool:
    for target, area in graph.areas(sheet, cell):
        if any(True for _ in graph.cells_in(area, target.errors)):
            return True
    return False


def _followers_with_error(book: Book, sheet: Sheet, start: Cell, graph: Graph) -> list[str]:
    """Error cells that read `start`, directly or through other error cells."""
    readers = _error_readers(book, graph)
    seen = {(sheet.name, start)}
    queue = [(sheet.name, start)]
    found = []
    while queue:
        node = queue.pop()
        for follower in readers.get(node, ()):
            if follower not in seen:
                seen.add(follower)
                queue.append(follower)
                name = cell_name(*follower[1])
                found.append(name if follower[0] == sheet.name else f"{follower[0]}!{name}")
    return found


def _error_readers(book: Book, graph: Graph) -> dict[tuple[str, Cell], list[tuple[str, Cell]]]:
    cache = getattr(graph, "_error_readers", None)
    if cache is not None:
        return cache
    readers: dict[tuple[str, Cell], list[tuple[str, Cell]]] = defaultdict(list)
    for sheet in book.sheets:
        for cell in sheet.errors:
            if cell not in sheet.formulas:
                continue
            for target, area in graph.areas(sheet, cell):
                for used in graph.cells_in(area, target.errors):
                    readers[(target.name, used)].append((sheet.name, cell))
    graph._error_readers = readers  # type: ignore[attr-defined]
    return readers


def broken_references(book: Book, graph: Graph) -> Iterator[Finding]:
    for sheet in book.sheets:
        for cell, formula in sorted(sheet.formulas.items(), key=lambda kv: (kv[0][1], kv[0][0])):
            if refs.has_error_literal(formula, "#REF!"):
                yield _finding(
                    "broken-reference",
                    sheet.name,
                    cell_name(*cell),
                    f"{formula} points at cells that were deleted (#REF!); it can never give a number",
                )


def broken_names(book: Book, graph: Graph) -> Iterator[Finding]:
    for name in book.broken_names:
        yield _finding("broken-name", "", "", f"the name {name} points at cells that were deleted (#REF!)")


# ---- circular references ----


def _pieces(first: int, last: int, lo: int, hi: int, out: list[tuple[int, int]]) -> None:
    """Splits positions lo..hi into the nodes of a segment tree over first..last."""
    if hi < first or last < lo:
        return
    if lo <= first and last <= hi:
        out.append((first, last))
        return
    middle = (first + last) // 2
    _pieces(first, middle, lo, hi, out)
    _pieces(middle + 1, last, lo, hi, out)


def circular(book: Book, graph: Graph) -> Iterator[Finding]:
    """Formulas that depend on themselves, found as strongly connected groups (Tarjan's
    algorithm, without recursion).

    A running total like =SUM($D$2:D500) uses every formula above it, so linking each formula
    to every cell it reads would take time that grows with the square of the sheet. Instead a
    reference links to a few nodes of a segment tree over each column's formulas, and each
    node links to its two halves: the same loops are found in about n log n steps.
    """
    by_name = {s.name: s for s in book.sheets}
    # A node is ("cell", sheet, col, row) or ("part", sheet, col, first, last), where first
    # and last are positions in that column's sorted formula rows.
    Node = tuple

    def cell_node(sheet: str, col: int, position: int) -> Node:
        return ("cell", sheet, col, graph.columns(by_name[sheet]).rows[col][position])

    def part_node(sheet: str, col: int, first: int, last: int) -> Node:
        return cell_node(sheet, col, first) if first == last else ("part", sheet, col, first, last)

    def successors(node: Node) -> list[Node]:
        if node[0] == "part":
            _, sheet, col, first, last = node
            middle = (first + last) // 2
            return [part_node(sheet, col, first, middle), part_node(sheet, col, middle + 1, last)]
        _, sheet_name, col, row = node
        sheet = by_name[sheet_name]
        found: list[Node] = []
        for target, area in graph.inputs(sheet, (col, row)):
            columns = graph.columns(target)
            for column, lo, hi in columns.spans(area):
                pieces: list[tuple[int, int]] = []
                _pieces(0, len(columns.rows[column]) - 1, lo, hi, pieces)
                found.extend(part_node(target.name, column, a, b) for a, b in pieces)
        return found

    index: dict[Node, int] = {}
    low: dict[Node, int] = {}
    on_stack: set[Node] = set()
    stack: list[Node] = []
    edges: dict[Node, list[Node]] = {}
    counter = 0
    for sheet in book.sheets:
        for col, row in sheet.formulas:
            root: Node = ("cell", sheet.name, col, row)
            if root in index:
                continue
            work = [(root, 0)]
            while work:
                node, i = work.pop()
                if i == 0:
                    index[node] = low[node] = counter
                    counter += 1
                    stack.append(node)
                    on_stack.add(node)
                    edges[node] = successors(node)
                following = edges[node]
                if i < len(following):
                    work.append((node, i + 1))
                    nxt = following[i]
                    if nxt not in index:
                        work.append((nxt, 0))
                    elif nxt in on_stack:
                        low[node] = min(low[node], index[nxt])
                    continue
                if work:
                    parent = work[-1][0]
                    low[parent] = min(low[parent], low[node])
                if low[node] == index[node]:
                    group = []
                    while True:
                        member = stack.pop()
                        on_stack.discard(member)
                        group.append(member)
                        if member == node:
                            break
                    cells = [(m[1], (m[2], m[3])) for m in group if m[0] == "cell"]
                    if len(group) > 1 or node in edges[node]:
                        yield _circular_finding(cells)


def _circular_finding(group: list[tuple[str, Cell]]) -> Finding:
    group.sort(key=lambda m: (m[0], m[1][1], m[1][0]))
    sheet, first = group[0]
    if len(group) == 1:
        return _finding("circular", sheet, cell_name(*first), "the formula uses its own result")
    names = [cell_name(*c) if s == sheet else f"{s}!{cell_name(*c)}" for s, c in group]
    return _finding(
        "circular",
        sheet,
        names[0],
        f"{len(group)} formulas depend on each other in a loop: {_cells_text(names, 5)}",
        names[1:],
    )


# ---- copied formulas ----


def _runs(sheet: Sheet) -> Iterator[list[Cell]]:
    """Unbroken lines of number and formula cells, down each column and along each row.
    Text and empty cells (headers, labels, blank lines before a total) end a line."""
    filled = set(sheet.formulas) | set(sheet.numbers)
    lines: dict[tuple[str, int], list[Cell]] = defaultdict(list)
    for cell in filled:
        lines[("column", cell[0])].append(cell)
        lines[("row", cell[1])].append(cell)
    for (kind, _), cells in sorted(lines.items()):
        along = 1 if kind == "column" else 0
        cells.sort(key=lambda c: c[along])
        run = [cells[0]]
        for cell in cells[1:]:
            if cell[along] == run[-1][along] + 1:
                run.append(cell)
                continue
            if len(run) >= 3:
                yield run
            run = [cell]
        if len(run) >= 3:
            yield run


def _odd_ones_out(sheet: Sheet, graph: Graph) -> Iterator[tuple[Cell, Cell, Cell]]:
    """Cells in a run that break its main formula, with a copy of that formula before and
    after them. The main formula has to fill at least 60% of the run's formulas, and only
    cells with a copy on both sides count, so a total at the end of a column isn't one."""
    shapes = graph.shapes(sheet)
    for run in _runs(sheet):
        counts = Counter(shapes[c] for c in run if c in shapes)
        if not counts:
            continue
        main, n = counts.most_common(1)[0]
        if n < 2 or n * 5 < sum(counts.values()) * 3:
            continue
        positions = [i for i, c in enumerate(run) if shapes.get(c) == main]
        for i in range(positions[0] + 1, positions[-1]):
            if shapes.get(run[i]) != main:
                before = run[max(p for p in positions if p < i)]
                after = run[min(p for p in positions if p > i)]
                yield run[i], before, after


def inconsistent_formulas(book: Book, graph: Graph) -> Iterator[Finding]:
    """A formula that differs from the formula copied above and below it (or left and right)."""
    for sheet in book.sheets:
        seen: set[Cell] = set()
        for cell, before, after in _odd_ones_out(sheet, graph):
            if cell in sheet.formulas and cell not in seen:
                seen.add(cell)
                yield _finding(
                    "inconsistent-formula",
                    sheet.name,
                    cell_name(*cell),
                    f"{sheet.formulas[cell]} differs from the formula around it "
                    f"({cell_name(*before)}: {sheet.formulas[before]}, {cell_name(*after)}: {sheet.formulas[after]})",
                )


def overwritten_formulas(book: Book, graph: Graph) -> Iterator[Finding]:
    """A typed number in the middle of a copied formula: often a formula typed over."""
    for sheet in book.sheets:
        seen: set[Cell] = set()
        for cell, before, after in _odd_ones_out(sheet, graph):
            if cell in sheet.numbers and cell not in seen:
                seen.add(cell)
                yield _finding(
                    "overwritten-formula",
                    sheet.name,
                    cell_name(*cell),
                    f"the number {_number(sheet.numbers[cell])} is typed where the formula copied from "
                    f"{cell_name(*before)} ({sheet.formulas[before]}) to {cell_name(*after)} should be; "
                    "was the formula typed over?",
                )


def _number(value: float) -> str:
    return f"{value:,.0f}" if value == int(value) else f"{value:,}"


# ---- totals that stop short ----

_SUM_ONLY = re.compile(r"=\s*SUM\(\s*([^,()]+?)\s*\)\s*", re.IGNORECASE)


def sum_skips_cells(book: Book, graph: Graph) -> Iterator[Finding]:
    """=SUM(B2:B9) in B11 while B10 holds a number: the total leaves B10 out."""
    for sheet in book.sheets:
        for cell, formula in sorted(sheet.formulas.items(), key=lambda kv: (kv[0][1], kv[0][0])):
            m = _SUM_ONLY.fullmatch(formula)
            if not m:
                continue
            area = refs.parse_area(m[1])
            if area is None or (area.sheet or sheet.name).lower() != sheet.name.lower():
                continue
            col, row = cell
            if area.min_col == area.max_col == col and area.max_row < row:
                gap = [(col, r) for r in range(area.max_row + 1, row)]
            elif area.min_row == area.max_row == row and area.max_col < col:
                gap = [(c, row) for c in range(area.max_col + 1, col)]
            else:
                continue
            left_out = [g for g in gap if sheet.is_numeric(g) and not _is_summary(sheet, g)]
            if left_out and len(gap) <= 3:
                names = [cell_name(*g) for g in left_out]
                yield _finding(
                    "sum-skips-cells",
                    sheet.name,
                    cell_name(*cell),
                    f"{formula} stops before {_cells_text(names)}, which hold{'s' if len(names) == 1 else ''} "
                    f"a number too; the total leaves {'it' if len(names) == 1 else 'them'} out",
                )


_SUMMARIES = {"SUM", "SUBTOTAL", "AGGREGATE", "AVERAGE", "MEDIAN", "MIN", "MAX", "COUNT", "COUNTA"}


def _is_summary(sheet: Sheet, cell: Cell) -> bool:
    """An average or a subtotal under a column describes it; a total below leaves it out rightly."""
    return cell in sheet.formulas and not _SUMMARIES.isdisjoint(refs.functions(sheet.formulas[cell]))


# ---- numbers stored as text ----

_NUMBER_TEXT = re.compile(r"[-+]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?%?")


def numbers_as_text(book: Book, graph: Graph) -> Iterator[Finding]:
    """Text that reads as a number, in a column that also has real numbers. Codes are meant to
    be text, so those with a leading zero (0791, 00123) or more digits than Excel can keep (card
    and account numbers) are left alone, and so are headings such as 2024."""
    for sheet in book.sheets:
        filled = sheet.numbers.keys() | sheet.formulas.keys() | sheet.texts.keys()
        top: dict[int, int] = {}
        for col, row in filled:
            top[col] = min(row, top.get(col, row))
        rows_with_numbers = {row for _, row in sheet.numbers.keys() | sheet.formulas.keys()}
        numeric_per_column: dict[int, int] = defaultdict(int)
        for col, _ in list(sheet.numbers) + [c for c in sheet.formulas if sheet.is_numeric(c)]:
            numeric_per_column[col] += 1
        by_column: dict[int, list[Cell]] = defaultdict(list)
        for cell, text in sheet.texts.items():
            stripped = text.strip()
            if not _NUMBER_TEXT.fullmatch(stripped):
                continue
            digits = stripped.lstrip("+-")
            if len(digits) > 1 and unicodedata.digit(digits[0]) == 0 and digits[1].isdigit():
                continue
            if sum(ch.isdigit() for ch in digits) > 15:
                continue
            if cell[1] == top[cell[0]] and cell[1] not in rows_with_numbers:
                continue
            if numeric_per_column[cell[0]] >= 2:
                by_column[cell[0]].append(cell)
        for _col, cells in sorted(by_column.items()):
            cells.sort(key=lambda c: c[1])
            first = cells[0]
            names = [cell_name(*c) for c in cells]
            more = f" ({len(cells)} cells in this column: {_cells_text(names)})" if len(cells) > 1 else ""
            yield _finding(
                "number-as-text",
                sheet.name,
                names[0],
                f"'{sheet.texts[first].strip()}' is stored as text, not a number{more}; "
                "SUM and other totals skip it",
                names[1:],
            )


# ---- numbers written into formulas ----

# Numbers that are rarely a hidden assumption: units, a half, calendar sizes (3 months a
# quarter, 4 quarters a year). 10% is 0.1, a rate, so it isn't one of them; 100% is 1.
_PLAIN_NUMBERS = {0, 0.5, 1, 2, 3, 4, 7, 10, 12, 24, 52, 60, 100, 365, 1000}


def hardcoded_numbers(book: Book, graph: Graph) -> Iterator[Finding]:
    """Numbers such as a tax rate written into formulas that also use cells. Formulas copied
    down a column are reported once, with the cells that share them."""
    for sheet in book.sheets:
        groups: dict[tuple[str, str], list[Cell]] = defaultdict(list)
        for cell, formula in sheet.formulas.items():
            if not any(True for _ in refs.references(formula)):
                continue
            for literal in refs.number_literals(formula):
                try:
                    value = abs(float(literal.text.rstrip("%")))
                except ValueError:
                    continue
                if literal.text.endswith("%"):
                    value /= 100
                if literal.whole_argument or value in _PLAIN_NUMBERS:
                    continue
                groups[(graph.shapes(sheet)[cell], literal.text)].append(cell)
        for (_, number), cells in sorted(groups.items(), key=lambda kv: min((c[1], c[0]) for c in kv[1])):
            cells.sort(key=lambda c: (c[1], c[0]))
            names = [cell_name(*c) for c in cells]
            where = f" (in {len(cells)} cells: {_cells_text(names)})" if len(cells) > 1 else ""
            yield _finding(
                "hardcoded-number",
                sheet.name,
                names[0],
                f"{number} is written into {sheet.formulas[cells[0]]}{where}; put it in its own labelled cell "
                "so it can be seen and changed in one place",
                names[1:],
            )


# ---- links, hidden sheets, volatile functions ----


def external_links(book: Book, graph: Graph) -> Iterator[Finding]:
    for sheet in book.sheets:
        cells = [c for c, f in sheet.formulas.items() if any(refs.is_external(r) for r in refs.references(f))]
        if not cells:
            continue
        cells.sort(key=lambda c: (c[1], c[0]))
        names = [cell_name(*c) for c in cells]
        files = f" ({', '.join(book.links)})" if book.links else ""
        yield _finding(
            "external-link",
            sheet.name,
            names[0],
            f"{_cells_text(names)} take{'s' if len(names) == 1 else ''} numbers from another workbook{files}; "
            "they go wrong when that file moves, is renamed or isn't open",
            names[1:],
        )


def hidden_sheets(book: Book, graph: Graph) -> Iterator[Finding]:
    for sheet in book.sheets:
        if sheet.state == "veryHidden":
            yield _finding(
                "hidden-sheet",
                sheet.name,
                "",
                "the sheet is 'very hidden': it doesn't show in Excel's Unhide list and only VBA can show it",
            )
        elif sheet.state == "hidden":
            used = len(sheet.formulas) + len(sheet.numbers) + len(sheet.texts)
            yield _finding(
                "hidden-sheet", sheet.name, "", f"the sheet is hidden ({used:,} filled cell{'s' if used != 1 else ''})"
            )


_VOLATILE = {"INDIRECT", "OFFSET"}


def volatile_functions(book: Book, graph: Graph) -> Iterator[Finding]:
    for sheet in book.sheets:
        by_function: dict[str, list[Cell]] = defaultdict(list)
        for cell, formula in sheet.formulas.items():
            for name in set(refs.functions(formula)) & _VOLATILE:
                by_function[name].append(cell)
        for name, cells in sorted(by_function.items()):
            cells.sort(key=lambda c: (c[1], c[0]))
            names = [cell_name(*c) for c in cells]
            yield _finding(
                "volatile-function",
                sheet.name,
                names[0],
                f"{name} in {_cells_text(names)}: the cells it really uses are worked out while Excel "
                "calculates, so neither people nor this check can see them",
                names[1:],
            )


def no_saved_results(book: Book, graph: Graph) -> Iterator[Finding]:
    if not book.has_results:
        yield _finding(
            "no-saved-results",
            "",
            "",
            "the file holds formulas but no calculated results (it was saved by a program that doesn't "
            "calculate), so cells showing errors can't be found. Open and save it in Excel, then check again",
        )


CHECKS: dict[str, Callable[[Book, Graph], Iterable[Finding]]] = {
    "error-value": error_values,
    "broken-reference": broken_references,
    "broken-name": broken_names,
    "circular": circular,
    "sum-skips-cells": sum_skips_cells,
    "inconsistent-formula": inconsistent_formulas,
    "overwritten-formula": overwritten_formulas,
    "number-as-text": numbers_as_text,
    "hardcoded-number": hardcoded_numbers,
    "external-link": external_links,
    "hidden-sheet": hidden_sheets,
    "volatile-function": volatile_functions,
    "no-saved-results": no_saved_results,
}
