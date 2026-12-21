"""What a check finds."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import IntEnum


class Severity(IntEnum):
    INFO = 1  # worth knowing: hidden sheets, functions that make a workbook hard to check
    WARNING = 2  # probably a mistake: look at it
    ERROR = 3  # the workbook gives wrong or no numbers here

    @property
    def label(self) -> str:
        return {Severity.INFO: "note", Severity.WARNING: "warning", Severity.ERROR: "error"}[self]

    @classmethod
    def parse(cls, text: str) -> Severity:
        for s in cls:
            if text.lower() in (s.name.lower(), s.label):
                return s
        raise ValueError(text)


@dataclass(frozen=True)
class Finding:
    rule: str
    severity: Severity
    sheet: str  # "" for the workbook as a whole
    cell: str  # like "B11"; "" for a whole sheet or workbook
    message: str
    others: tuple[str, ...] = field(default=())  # more cells with the same problem

    def to_dict(self) -> dict[str, object]:
        return {
            "rule": self.rule,
            "severity": self.severity.label,
            "sheet": self.sheet,
            "cell": self.cell,
            "message": self.message,
            "other_cells": list(self.others),
        }


@dataclass(frozen=True)
class Rule:
    name: str
    severity: Severity
    summary: str


RULES: dict[str, Rule] = {
    r.name: r
    for r in [
        Rule("error-value", Severity.ERROR, "a cell shows an error such as #DIV/0!, #REF! or #N/A"),
        Rule("broken-reference", Severity.ERROR, "a formula points at cells that were deleted (#REF!)"),
        Rule("broken-name", Severity.ERROR, "a defined name points at cells that were deleted"),
        Rule("circular", Severity.ERROR, "formulas that depend on their own result"),
        Rule("sum-skips-cells", Severity.WARNING, "a total whose range stops short of numbers right above (or left of) it"),
        Rule("inconsistent-formula", Severity.WARNING, "a formula that differs from the same formula on both sides of it"),
        Rule("overwritten-formula", Severity.WARNING, "a typed number between cells that all hold the same formula"),
        Rule("number-as-text", Severity.WARNING, "numbers stored as text, which SUM and other totals skip"),
        Rule("hardcoded-number", Severity.WARNING, "a number such as a rate written into a formula instead of its own cell"),
        Rule("external-link", Severity.WARNING, "formulas that take numbers from another workbook"),
        Rule("hidden-sheet", Severity.INFO, "sheets that are hidden, or can only be shown with VBA"),
        Rule("volatile-function", Severity.INFO, "INDIRECT and OFFSET, which hide what a formula really uses"),
        Rule("no-saved-results", Severity.INFO, "the file was saved without results, so error values can't be checked"),
    ]
}
