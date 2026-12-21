"""Helpers for building small workbooks in tests.

openpyxl writes formulas without results (only a program that calculates can fill those in),
so `save` can add the results Excel would have saved, straight into the sheet's XML.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest

from sheetlint.lint import Report, lint
from sheetlint.workbook import ERROR_CODES


def save(wb: openpyxl.Workbook, path: Path, results: dict[tuple[str, str], object] | None = None) -> Path:
    """Saves `wb` to `path`, with `results` as the saved values of formula cells:
    {("Sheet", "B5"): "#DIV/0!", ("Sheet", "C2"): 12}."""
    buffer = io.BytesIO()
    wb.save(buffer)
    if not results:
        path.write_bytes(buffer.getvalue())
        return path
    files = {ws.title: f"xl/worksheets/sheet{i}.xml" for i, ws in enumerate(wb.worksheets, start=1)}
    source = zipfile.ZipFile(buffer)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            for (sheet, cell), value in results.items():
                if files[sheet] != item.filename:
                    continue
                xml = data.decode("utf-8")
                pattern = re.compile(rf'<c r="{cell}"([^>]*)><f>(.*?)</f><v\s*/>(</c>)')
                if isinstance(value, str) and value in ERROR_CODES:
                    attrs, saved = ' t="e"', value
                elif isinstance(value, str):
                    attrs, saved = ' t="str"', value
                else:
                    attrs, saved = "", str(value)
                xml, n = pattern.subn(lambda m, c=cell, a=attrs, s=saved: f'<c r="{c}"{a}><f>{m[2]}</f><v>{s}</v></c>', xml)
                assert n == 1, f"no formula in {sheet}!{cell}"
                data = xml.encode("utf-8")
            target.writestr(item, data)
    path.write_bytes(out.getvalue())
    return path


@pytest.fixture
def book(tmp_path):
    """Builds a one-sheet workbook from {cell: value}, saves it and checks it."""

    def build(cells: dict[str, object], results: dict[str, object] | None = None, skip: frozenset[str] | None = None) -> Report:
        # Without results every book with formulas gets the no-saved-results note: leave it out
        # unless the test asks for it.
        if skip is None:
            skip = frozenset() if results else frozenset({"no-saved-results"})
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet"
        for cell, value in cells.items():
            ws[cell] = value
        saved = {("Sheet", c): v for c, v in (results or {}).items()}
        return lint(save(wb, tmp_path / "book.xlsx", saved), skip)

    return build


def rules(report: Report) -> list[tuple[str, str]]:
    """(check, cell) for each finding, in report order."""
    return [(f.rule, f.cell) for f in report.findings]
