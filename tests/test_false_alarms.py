"""Workbooks that are right, and look wrong at first sight, next to ones that are wrong."""

import openpyxl
from conftest import rules, save
from openpyxl.workbook.defined_name import DefinedName

from sheetlint import refs
from sheetlint.lint import lint


def column(letter, *values):
    return {f"{letter}{row}": value for row, value in enumerate(values, start=1)}


# ---- loops ----


def test_asking_where_a_cell_is_does_not_use_its_result(book):
    assert rules(book({f"A{r}": f"=ROWS(A$2:A{r})" for r in range(2, 6)})) == []
    assert rules(book({f"A{r}": f"=ROW(A{r})-ROW(A$1)" for r in range(2, 6)})) == []


def test_a_total_that_measures_from_its_own_cell_is_not_a_loop(book):
    cells = column("B", "Qty", 5, 6)
    assert rules(book(cells | {"B4": "=SUM(B2:INDEX(B:B,ROW()-1))"})) == []
    assert rules(book(cells | {"B4": "=SUM(B2:OFFSET(B4,-1,0))"})) == [("volatile-function", "B4")]


def test_index_can_still_be_part_of_a_loop(book):
    assert ("circular", "B2") in rules(book({"B2": "=INDEX(C1:C9,B2)"}))
    assert ("circular", "A1") in rules(book({"A1": "=INDEX(B1:B5,2)", "B2": "=A1"}))
    assert ("circular", "B4") in rules(book({"B4": "=SUM(B2:B4)+ROW(INDEX(A:A,B4))"}))


def test_the_same_name_on_two_sheets_means_two_things(tmp_path):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "A"
    b = wb.create_sheet("B")
    a["A1"] = 1
    a["C1"] = "=tot*A1"
    b["C1"] = "=A!C1"
    a.defined_names["tot"] = DefinedName("tot", attr_text="A!$A$1")
    b.defined_names["tot"] = DefinedName("tot", attr_text="B!$C$1")
    assert "circular" not in [r for r, _ in rules(lint(save(wb, tmp_path / "n.xlsx")))]
    a["C1"] = "=B!tot*A1"  # now it does read B's
    assert "circular" in [r for r, _ in rules(lint(save(wb, tmp_path / "n.xlsx")))]


def test_a_name_that_moves_with_the_cell_is_not_a_loop(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"], ws["B1"], ws["C1"] = 1, "=left", "=left"
    wb.defined_names["left"] = DefinedName("left", attr_text="S!B1")
    assert "circular" not in [r for r, _ in rules(lint(save(wb, tmp_path / "n.xlsx")))]


def test_a_name_on_a_sheet_with_a_comma(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Q1, Q2"
    ws["A1"] = "=nm"
    wb.defined_names["nm"] = DefinedName("nm", attr_text="'Q1, Q2'!$A$1")
    assert ("circular", "A1") in rules(lint(save(wb, tmp_path / "n.xlsx")))


# ---- numbers stored as text ----


def test_years_as_headings_are_not_numbers_as_text(book):
    cells = column("A", "City", "Amman", "Irbid", "Zarqa") | column("B", "2024", 5, 6, 7) | column("C", "2025", 8, 9, 10)
    assert rules(book(cells)) == []


def test_text_in_the_first_row_of_a_sheet_without_headings_is_found(book):
    assert rules(book(column("A", 1, 2, 3) | column("B", "45", 6, 7))) == [("number-as-text", "B1")]


def test_codes_excel_cannot_hold_as_numbers_are_left_alone(book):
    # Excel keeps 15 digits, so card and account numbers have to be text.
    assert rules(book(column("B", "Card", "4111111111111111", 6, 7))) == []
    assert rules(book(column("B", "Phone", "٠٧٩٥٥٥", 6, 7))) == []
    assert rules(book(column("B", "Qty", "٤٥", 6, 7))) == [("number-as-text", "B2")]


# ---- totals ----


def test_a_total_under_an_average_or_a_subtotal_leaves_nothing_out(book):
    cells = column("B", "Qty", 5, 6, 7)
    for summary in ("=AVERAGE(B2:B4)", "=SUBTOTAL(9,B2:B4)", "=COUNT(B2:B4)", "=MAX(B2:B4)"):
        assert rules(book(cells | {"B5": summary, "B6": "=SUM(B2:B4)"})) == [], summary
    assert ("sum-skips-cells", "B6") in rules(book(cells | {"B5": "=B4*2", "B6": "=SUM(B2:B4)"}))


def test_a_total_that_names_its_own_sheet_is_checked(book):
    assert ("sum-skips-cells", "B6") in rules(book(column("B", "Qty", 5, 6, 7, 8) | {"B6": "=SUM(Sheet!B2:B4)"}))


# ---- numbers in formulas ----


def test_a_percentage_is_a_rate(book):
    for formula in ("=A1*10%", "=A1*(1+3%)", "=A1*1%"):
        assert ("hardcoded-number", "B1") in rules(book({"A1": 5, "B1": formula})), formula
    for formula in ("=A1*100%", "=A1^-2", "=A1/1000"):
        assert rules(book({"A1": 5, "B1": formula})) == [], formula


# ---- ranges that end in a function ----


def test_ranges_that_end_in_a_function():
    assert list(refs.functions("=SUM(B2:OFFSET(B9,-1,0))")) == ["SUM", "OFFSET"]
    assert list(refs.references("=SUM(B2:OFFSET(B9,-1,0))")) == ["B2", "B9"]
    assert refs.shape("=SUM(B2:INDEX(B:B,5))", 2, 9) == refs.shape("=SUM(C2:INDEX(C:C,5))", 3, 9)
