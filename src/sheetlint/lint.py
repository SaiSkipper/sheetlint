"""Running the checks on one workbook."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .model import RULES, Finding, Severity
from .rules import CHECKS, Graph
from .workbook import DEFAULT_MAX_MB, Book, load


@dataclass(frozen=True)
class Report:
    path: Path
    sheets: list[str]
    findings: list[Finding]
    formulas: int
    cells: int

    def count(self, severity: Severity) -> int:
        return sum(1 for f in self.findings if f.severity == severity)

    def worst(self) -> Severity | None:
        return max((f.severity for f in self.findings), default=None)


def lint_book(book: Book, skip: frozenset[str] = frozenset()) -> Report:
    unknown = skip - RULES.keys()
    if unknown:
        raise ValueError(f"there is no check called {', '.join(sorted(unknown))}")
    graph = Graph(book)
    findings: list[Finding] = []
    for name, check in CHECKS.items():
        if name not in skip:
            findings.extend(check(book, graph))
    order = {s.name: i for i, s in enumerate(book.sheets)}
    findings.sort(key=lambda f: (order.get(f.sheet, -1), -f.severity, _cell_order(f.cell), f.rule))
    return Report(
        path=book.path,
        sheets=[s.name for s in book.sheets],
        findings=findings,
        formulas=sum(len(s.formulas) for s in book.sheets),
        cells=sum(len(s.formulas) + len(s.numbers) + len(s.texts) + len(s.errors) for s in book.sheets),
    )


def lint(path: Path, skip: frozenset[str] = frozenset(), max_mb: int = DEFAULT_MAX_MB) -> Report:
    return lint_book(load(path, max_mb), skip)


def _cell_order(cell: str) -> tuple[int, int]:
    letters = cell.rstrip("0123456789")
    digits = cell[len(letters) :]
    col = 0
    for ch in letters:
        col = col * 26 + ord(ch) - 64
    return (int(digits) if digits else 0, col)
