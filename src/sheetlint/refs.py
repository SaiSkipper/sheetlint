"""Cell references in formulas: reading them, and describing a formula by its shape.

Two formulas have the same *shape* when they do the same thing relative to their own cell,
the way Excel's R1C1 notation sees them. `=B2*C2` in D2 and `=B3*C3` in D3 have the same
shape; `=B3*1.16` in D3 has another. Comparing shapes is how a copied-down formula that was
changed or overwritten in one row is found.
"""

from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass
from enum import Enum
from functools import lru_cache

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter

MAX_COLUMN = 16_384
MAX_ROW = 1_048_576

_CELL = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
_COLUMN = re.compile(r"(\$?)([A-Za-z]{1,3})")
_ROW = re.compile(r"(\$?)(\d+)")


@dataclass(frozen=True)
class Area:
    """A rectangle of cells. `sheet` is None for the formula's own sheet."""

    sheet: str | None
    min_col: int
    min_row: int
    max_col: int
    max_row: int

    @property
    def size(self) -> int:
        return (self.max_col - self.min_col + 1) * (self.max_row - self.min_row + 1)

    def contains(self, col: int, row: int) -> bool:
        return self.min_col <= col <= self.max_col and self.min_row <= row <= self.max_row


def cell_name(col: int, row: int) -> str:
    return f"{get_column_letter(col)}{row}"


def split_sheet(ref: str) -> tuple[str | None, str]:
    """`'Q1 Sales'!A1:B2` -> ("Q1 Sales", "A1:B2"); `A1` -> (None, "A1")."""
    if "!" not in ref:
        return None, ref
    sheet, _, address = ref.rpartition("!")
    if len(sheet) >= 2 and sheet[0] == "'" and sheet[-1] == "'":
        sheet = sheet[1:-1].replace("''", "'")
    return sheet, address


def is_external(ref: str) -> bool:
    """True for references into another workbook, like `[1]Sheet1!A1` or `'[Budget.xlsx]Q1'!B2`."""
    sheet, _ = split_sheet(ref)
    return sheet is not None and sheet.startswith("[")


# One end of a reference: (column, column is absolute, row, row is absolute); a whole-column
# reference has no row and a whole-row reference no column.
_End = tuple[int | None, bool, int | None, bool]


def _parse_end(text: str, kind: str) -> _End | None:
    if kind == "cell":
        m = _CELL.fullmatch(text)
        if not m:
            return None
        col, row = column_index_from_string(m[2].upper()), int(m[4])
        if not (1 <= col <= MAX_COLUMN and 1 <= row <= MAX_ROW):
            return None
        return col, bool(m[1]), row, bool(m[3])
    if kind == "column":
        m = _COLUMN.fullmatch(text)
        if not m:
            return None
        col = column_index_from_string(m[2].upper())
        return (col, bool(m[1]), None, False) if col <= MAX_COLUMN else None
    m = _ROW.fullmatch(text)
    if not m:
        return None
    row = int(m[2])
    return (None, False, row, bool(m[1])) if 1 <= row <= MAX_ROW else None


def _parse_address(address: str) -> tuple[_End, _End] | None:
    first, sep, second = address.partition(":")
    if not sep:
        end = _parse_end(first, "cell")
        return (end, end) if end else None
    for kind in ("cell", "column", "row"):
        a, b = _parse_end(first, kind), _parse_end(second, kind)
        if a and b:
            return a, b
    return None


def parse_area(ref: str) -> Area | None:
    """The cells a reference covers, or None for names, tables and other workbooks."""
    if is_external(ref):
        return None
    sheet, address = split_sheet(ref)
    ends = _parse_address(address)
    if ends is None:
        return None
    (c1, _, r1, _), (c2, _, r2, _) = ends
    c1, c2 = c1 or 1, c2 or MAX_COLUMN
    r1, r2 = r1 or 1, r2 or MAX_ROW
    return Area(sheet, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2))


def is_absolute(ref: str) -> bool:
    """True when the reference points at the same cells wherever it is used: `$B$2`, `$B:$C`."""
    ends = _parse_address(split_sheet(ref)[1])
    return ends is not None and all((c is None or c_abs) and (r is None or r_abs) for c, c_abs, r, r_abs in ends)


def _relative(ref: str, col: int, row: int) -> str:
    """A reference as seen from the cell (col, row): relative parts become offsets."""
    if is_external(ref):
        return ref
    sheet, address = split_sheet(ref)
    ends = _parse_address(address)
    if ends is None:
        return ref  # a name or a table: the same text means the same thing anywhere

    def end(e: _End) -> str:
        c, c_abs, r, r_abs = e
        text = ""
        if r is not None:
            text += f"R{r}" if r_abs else f"R[{r - row}]"
        if c is not None:
            text += f"C{c}" if c_abs else f"C[{c - col}]"
        return text

    shaped = end(ends[0]) if ends[0] == ends[1] and ":" not in address else f"{end(ends[0])}:{end(ends[1])}"
    return f"{sheet}!{shaped}" if sheet is not None else shaped


@lru_cache(maxsize=100_000)
def tokens(formula: str) -> tuple[Token, ...]:
    """The tokens of a formula, without spaces. An unreadable formula gives no tokens. Kept,
    because every check reads the same formulas."""
    try:
        items = Tokenizer(formula).items
    except Exception:  # openpyxl raises a bare TokenizerError or ValueError on bad input
        return ()
    return tuple(t for t in items if t.type != Token.WSPACE)


def shape(formula: str, col: int, row: int) -> str:
    """The formula with its relative references written as offsets from its own cell."""
    parts = []
    for t in tokens(formula):
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            parts.append(_relative(t.value, col, row))
        elif t.type == Token.FUNC and t.subtype == Token.OPEN:
            start, name = _split_function(t.value)
            parts.append(f"{_relative(start, col, row)}:{name}(" if start else f"{name}(")
        else:
            parts.append(t.value)
    return "\x1f".join(parts)


def _split_function(text: str) -> tuple[str, str]:
    """In `SUM(B2:OFFSET(B9,-1,0))` the tokenizer reads `B2:OFFSET(` as one function name:
    ("B2", "OFFSET"). An ordinary function has nothing in front: ("", "SUM")."""
    start, _, name = text[:-1].rpartition(":")
    return start, name.upper().removeprefix("_XLFN.").removeprefix("_XLWS.")


class Use(Enum):
    """What a formula does with a reference."""

    RESULT = "result"  # reads what the cells hold
    SOME = "some"  # reads some of the cells: INDEX picks them while Excel calculates
    PLACE = "place"  # only asks where the cells are, like ROW, or starts from there, like OFFSET


_PLACE_FUNCTIONS = {"ROW", "ROWS", "COLUMN", "COLUMNS", "AREAS", "SHEET", "SHEETS", "ISREF", "ISFORMULA", "FORMULATEXT"}


def uses(formula: str) -> Iterator[tuple[str, Use]]:
    """Every reference in the formula as written (cells, ranges, names, tables), and its use."""
    inside: list[tuple[str, int]] = []  # the functions around this token, and which argument it is in
    for t in tokens(formula):
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            function, argument = inside[-1] if inside else ("", 0)
            if function in _PLACE_FUNCTIONS or (function == "OFFSET" and argument == 0):
                yield t.value, Use.PLACE
            elif function == "INDEX" and argument == 0:
                yield t.value, Use.SOME
            else:
                yield t.value, Use.RESULT
        elif t.subtype == Token.OPEN:
            if t.type == Token.FUNC:
                start, name = _split_function(t.value)
                if start:
                    yield start, Use.RESULT
                inside.append((name, 0))
            else:  # plain brackets don't change what a function does with its argument
                inside.append(inside[-1] if inside and t.type == Token.PAREN else ("", 0))
        elif t.subtype == Token.CLOSE and inside:
            inside.pop()
        elif t.type == Token.SEP and inside:
            function, argument = inside[-1]
            inside[-1] = (function, argument + 1)


def references(formula: str) -> Iterator[str]:
    """Every reference in the formula as written: cells, ranges, names, tables."""
    for ref, _ in uses(formula):
        yield ref


@dataclass(frozen=True)
class Literal:
    text: str
    whole_argument: bool  # the number is a whole function argument, like the 2 in ROUND(x, 2)


def number_literals(formula: str) -> Iterator[Literal]:
    """The numbers written into a formula."""
    items = tokens(formula)
    for i, t in enumerate(items):
        if t.type != Token.OPERAND or t.subtype != Token.NUMBER:
            continue
        before = i - 1
        text = t.value
        if before >= 0 and items[before].type == Token.OP_PRE:
            text = items[before].value + text
            before -= 1
        after = i + 1
        if after < len(items) and items[after].type == Token.OP_POST:
            text += items[after].value
            after += 1
        opens = before >= 0 and (
            (items[before].type == Token.FUNC and items[before].subtype == Token.OPEN)
            or (items[before].type == Token.SEP and items[before].subtype == Token.ARG)
        )
        closes = after < len(items) and (
            (items[after].type == Token.FUNC and items[after].subtype == Token.CLOSE)
            or (items[after].type == Token.SEP and items[after].subtype == Token.ARG)
        )
        yield Literal(text, opens and closes)


def functions(formula: str) -> Iterator[str]:
    """The names of the functions a formula calls, in upper case, like SUM or VLOOKUP."""
    for t in tokens(formula):
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            yield _split_function(t.value)[1]


def has_error_literal(formula: str, code: str = "#REF!") -> bool:
    """True when the formula holds an error such as #REF! where a reference used to be."""
    for t in tokens(formula):
        if t.type == Token.OPERAND and t.subtype in (Token.ERROR, Token.RANGE) and code in t.value.upper():
            return True
    return False
