"""Opening a workbook safely and reading what the checks need from it."""

from __future__ import annotations

import re
import warnings
import zipfile
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath, PureWindowsPath

import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

from .refs import Area, is_absolute, parse_area, split_sheet

DEFAULT_MAX_MB = 1024

Cell = tuple[int, int]  # (column, row), both from 1


class UnreadableFile(Exception):
    """The file can't be checked; the message says why in plain words."""


@dataclass
class Sheet:
    name: str
    state: str  # "visible", "hidden" or "veryHidden"
    formulas: dict[Cell, str] = field(default_factory=dict)  # "=B2*C2"
    results: dict[Cell, object] = field(default_factory=dict)  # the saved result of each formula
    numbers: dict[Cell, float] = field(default_factory=dict)  # numbers typed into cells
    texts: dict[Cell, str] = field(default_factory=dict)  # text typed into cells
    errors: dict[Cell, str] = field(default_factory=dict)  # cells showing #DIV/0!, #REF!, ...

    def is_numeric(self, cell: Cell) -> bool:
        """A typed number, or a formula whose saved result is a number (or unknown)."""
        if cell in self.numbers:
            return True
        if cell in self.formulas:
            result = self.results.get(cell)
            return result is None or (isinstance(result, int | float) and not isinstance(result, bool))
        return False


@dataclass
class Book:
    path: Path
    sheets: list[Sheet]
    # (sheet, name) to the cells the name covers, upper case. The sheet is "" for a name of the
    # whole workbook; a sheet can have its own name spelled the same.
    names: dict[tuple[str, str], list[Area]]
    broken_names: list[str]  # defined names that point at #REF!
    links: list[str]  # other workbooks the formulas take numbers from, by file name
    has_results: bool  # False when the file was saved without calculated values

    def named(self, name: str, sheet: str) -> list[Area]:
        """The cells a name used on `sheet` covers. The sheet's own names come first."""
        own = self.names.get((sheet.upper(), name.upper()))
        return own if own is not None else self.names.get(("", name.upper()), [])

    def sheet(self, name: str | None, default: Sheet) -> Sheet | None:
        if name is None:
            return default
        for s in self.sheets:
            if s.name.lower() == name.lower():
                return s
        return None


def _check_container(path: Path, max_mb: int) -> None:
    if not path.is_file():
        raise UnreadableFile(f"can't find '{path}'")
    with path.open("rb") as f:
        head = f.read(8)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        raise UnreadableFile(
            f"'{path.name}' is an old .xls file or a password-protected workbook. "
            "Open it in Excel and save it as .xlsx (without a password) first."
        )
    if not head.startswith(b"PK"):
        raise UnreadableFile(f"'{path.name}' is not an Excel workbook (.xlsx or .xlsm)")
    try:
        with zipfile.ZipFile(path) as z:
            members = z.infolist()
    except zipfile.BadZipFile as e:
        raise UnreadableFile(f"'{path.name}' is damaged: {e}") from e
    names = {m.filename for m in members}
    if "xl/workbook.bin" in names:
        raise UnreadableFile(f"'{path.name}' is a binary workbook (.xlsb). Save it as .xlsx first.")
    if "xl/workbook.xml" not in names:
        raise UnreadableFile(f"'{path.name}' is a zip file but not an Excel workbook")
    # A small file that unpacks to gigabytes (a "zip bomb") would use up the memory.
    unpacked = sum(m.file_size for m in members)
    if unpacked > max_mb * 1024 * 1024:
        raise UnreadableFile(
            f"'{path.name}' unpacks to {unpacked / 2**20:,.0f} MB, more than the {max_mb:,} MB limit. "
            "If you trust the file, raise the limit with --max-size."
        )


def _formula_text(value: object) -> str | None:
    if isinstance(value, ArrayFormula):
        return value.text if value.text.startswith("=") else f"={value.text}"
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        return value
    return None


def _link_names(wb: openpyxl.Workbook) -> list[str]:
    names = []
    for link in getattr(wb, "_external_links", []):
        target = getattr(getattr(link, "file_link", None), "Target", None) or "another workbook"
        # Only the file name: the folder is the author's business, not the report's.
        names.append(PureWindowsPath(PurePosixPath(target).name).name or target)
    return names


_NAME_PART = re.compile(r"(?:'(?:[^']|'')*'|[^,'])+")  # up to a comma that isn't in a sheet name


def _defined_names(wb: openpyxl.Workbook) -> tuple[dict[tuple[str, str], list[Area]], list[str]]:
    names: dict[tuple[str, str], list[Area]] = {}
    broken: list[str] = []
    scopes = [(None, wb.defined_names)] + [(ws.title, ws.defined_names) for ws in wb.worksheets]
    for scope, defined in scopes:
        for name, definition in defined.items():
            text = definition.attr_text or ""
            if "#REF!" in text.upper():
                broken.append(name if scope is None else f"{scope}!{name}")
                continue
            areas = []
            for part in map(str.strip, _NAME_PART.findall(text)):
                area = parse_area(part)
                # A name without $ means other cells in every cell that uses it; Excel saves
                # only what it means in one of them.
                if area is not None and is_absolute(part):
                    sheet, _ = split_sheet(part)
                    areas.append(Area(sheet or scope, area.min_col, area.min_row, area.max_col, area.max_row))
            names[((scope or "").upper(), name.upper())] = areas
    return names, broken


def load(path: Path, max_mb: int = DEFAULT_MAX_MB) -> Book:
    """Reads a workbook twice: once for its formulas and once for the results Excel saved."""
    _check_container(path, max_mb)
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # openpyxl warns about features it doesn't keep
            formulas = openpyxl.load_workbook(path, data_only=False, keep_links=True)
            values = openpyxl.load_workbook(path, data_only=True, keep_links=False)
    except UnreadableFile:
        raise
    except Exception as e:  # openpyxl raises many kinds on a damaged file
        raise UnreadableFile(f"can't read '{path.name}': {e}") from e

    sheets = []
    any_formula = False
    any_result = False
    for ws in formulas.worksheets:
        sheet = Sheet(ws.title, ws.sheet_state)
        cached = values[ws.title]
        for row in ws.iter_rows():
            for c in row:
                value = c.value
                if value is None:
                    continue
                key = (c.column, c.row)
                formula = _formula_text(value)
                if formula is not None:
                    any_formula = True
                    saved = cached.cell(row=c.row, column=c.column)
                    result = saved.value
                    sheet.formulas[key] = formula
                    sheet.results[key] = result
                    if result is not None:
                        any_result = True
                    if saved.data_type == "e" and isinstance(result, str):
                        sheet.errors[key] = result
                elif c.data_type == "e" or (isinstance(value, str) and value in ERROR_CODES):
                    sheet.errors[key] = str(value)
                elif isinstance(value, bool):
                    continue
                elif isinstance(value, int | float):
                    sheet.numbers[key] = float(value)
                elif isinstance(value, str):
                    sheet.texts[key] = value
        sheets.append(sheet)

    names, broken = _defined_names(formulas)
    return Book(
        path=path,
        sheets=sheets,
        names=names,
        broken_names=broken,
        links=_link_names(formulas),
        has_results=any_result or not any_formula,
    )


ERROR_CODES = frozenset(
    {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!"}
)
