import openpyxl
from conftest import rules, save
from openpyxl.workbook.defined_name import DefinedName

from sheetlint.lint import lint
from sheetlint.model import Severity

# ---- errors ----


def test_error_values_are_reported_where_they_start(book):
    report = book(
        {"A1": 10, "A2": 0, "B1": "=A1/A2", "C1": "=B1*2", "D1": "=C1+1", "E1": "=A1+1"},
        results={"B1": "#DIV/0!", "C1": "#DIV/0!", "D1": "#DIV/0!", "E1": 11},
    )
    errors = [f for f in report.findings if f.rule == "error-value"]
    assert [(f.cell, f.severity) for f in errors] == [("B1", Severity.ERROR)]
    assert "division by zero" in errors[0].message
    assert "2 other cells show an error because of it" in errors[0].message
    single = book({"A1": 0, "B1": "=1/A1", "C1": "=B1"}, results={"B1": "#DIV/0!", "C1": "#DIV/0!"})
    assert "1 other cell shows an error" in single.findings[0].message
    assert sorted(errors[0].others) == ["C1", "D1"]


def test_a_typed_error_counts_too(book):
    assert ("error-value", "A1") in rules(book({"A1": "#N/A"}))


def test_broken_references_and_names(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "=B2-#REF!"
    wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="#REF!")
    report = lint(save(wb, tmp_path / "b.xlsx"))
    assert ("broken-reference", "A1") in rules(report)
    assert ("broken-name", "") in rules(report)
    assert "TaxRate" in next(f.message for f in report.findings if f.rule == "broken-name")


# ---- loops ----


def test_a_formula_that_uses_itself(book):
    report = book({"A1": "=A1+1"})
    assert rules(report) == [("circular", "A1")]
    assert report.findings[0].message == "the formula uses its own result"


def test_a_loop_across_sheets_is_reported_once(tmp_path):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "A"
    b = wb.create_sheet("B")
    a["A1"] = "=B!A1+1"
    b["A1"] = "=A!B1*2"
    a["B1"] = "=A1"
    a["C1"] = "=A1"  # reads the loop but isn't in it
    report = lint(save(wb, tmp_path / "loop.xlsx"))
    loops = [f for f in report.findings if f.rule == "circular"]
    assert len(loops) == 1
    assert loops[0].message.startswith("3 formulas depend on each other in a loop")
    assert sorted([loops[0].cell, *loops[0].others]) == ["A1", "B!A1", "B1"]


def test_a_loop_through_a_name_and_a_whole_column(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = 5
    ws["A2"] = "=SUM(A:A)"  # adds itself
    ws["B1"] = "=Total*2"
    ws["B2"] = "=B1"
    wb.defined_names["Total"] = DefinedName("Total", attr_text="Data!$B$2")
    found = rules(lint(save(wb, tmp_path / "names.xlsx")))
    assert ("circular", "A2") in found
    assert ("circular", "B1") in found


def test_no_loop_in_a_plain_chain(book):
    report = book({"A1": 1, "A2": "=A1+1", "A3": "=A2+1", "A4": "=SUM(A1:A3)"})
    assert not [f for f in report.findings if f.rule == "circular"]


# ---- copied formulas ----


def _table(overrides: dict[str, object]) -> dict[str, object]:
    """Price x quantity in D2:D6, the kind of column people fill down."""
    cells: dict[str, object] = {}
    for row in range(2, 7):
        cells[f"B{row}"] = row * 10
        cells[f"C{row}"] = row
        cells[f"D{row}"] = f"=B{row}*C{row}"
    cells.update(overrides)
    return cells


def test_a_formula_typed_over_with_a_number(book):
    report = book(_table({"D4": 120}))
    found = [f for f in report.findings if f.rule == "overwritten-formula"]
    assert [f.cell for f in found] == ["D4"]
    assert "120" in found[0].message and "from D3 (=B3*C3) to D5" in found[0].message


def test_a_formula_changed_in_one_row(book):
    report = book(_table({"D4": "=B4*C4*1.16"}))
    assert [f.cell for f in report.findings if f.rule == "inconsistent-formula"] == ["D4"]


def test_two_mistakes_next_to_each_other_are_both_found(book):
    report = book(_table({"D3": 120, "D4": "=B4*C4+50"}))
    assert [(f.rule, f.cell) for f in report.findings if f.rule != "hardcoded-number"] == [
        ("overwritten-formula", "D3"),
        ("inconsistent-formula", "D4"),
    ]


def test_a_total_under_a_column_is_not_a_changed_formula(book):
    report = book(_table({"D7": "=SUM(D2:D6)"}))
    assert report.findings == []


def test_alternating_formulas_are_a_pattern_not_a_mistake(book):
    cells = {f"A{r}": r for r in range(1, 9)}
    cells.update({f"B{r}": f"=A{r}*A{r}" if r % 2 else f"=A{r}+A{r}" for r in range(1, 9)})
    assert book(cells).findings == []


def test_a_clean_column_has_no_findings(book):
    assert book(_table({})).findings == []


def test_the_last_row_of_a_column_is_not_flagged(book):
    # D7 only has a neighbour on one side: nothing to compare against.
    report = book(_table({"B7": 1, "C7": 1, "D7": "=B7+C7"}))
    assert not [f for f in report.findings if f.rule == "inconsistent-formula"]


# ---- totals ----


def test_a_total_that_stops_one_row_short(book):
    cells = {f"B{r}": r for r in range(2, 11)}
    cells["B11"] = "=SUM(B2:B9)"
    report = book(cells)
    found = [f for f in report.findings if f.rule == "sum-skips-cells"]
    assert [f.cell for f in found] == ["B11"]
    assert "B10" in found[0].message


def test_a_total_across_a_row(book):
    report = book({"A1": 1, "B1": 2, "C1": 3, "D1": "=SUM(A1:B1)"})
    assert ("sum-skips-cells", "D1") in rules(report)


def test_a_total_under_a_gap_or_a_subtotal_is_fine(book):
    assert book({"B2": 1, "B3": 2, "B4": None, "B5": "=SUM(B2:B3)"}).findings == []
    report = book({"B2": 1, "B3": 2, "B4": "=SUM(B2:B3)", "B5": "=SUM(B2:B3)"})
    assert not [f for f in report.findings if f.rule == "sum-skips-cells"]
    assert book({"B2": 1, "B3": 2, "B4": "Total", "B5": "=SUM(B2:B3)"}).findings == []


# ---- numbers stored as text ----


def test_numbers_stored_as_text_in_a_number_column(book):
    report = book({"A1": 100, "A2": "250", "A3": 50, "A4": " 1,200.50 ", "A5": "=SUM(A1:A4)"})
    found = [f for f in report.findings if f.rule == "number-as-text"]
    assert len(found) == 1
    assert (found[0].cell, found[0].others) == ("A2", ("A4",))
    assert "2 cells in this column" in found[0].message


def test_codes_with_leading_zeros_and_text_columns_are_left_alone(book):
    assert book({"A1": 1, "A2": 2, "A3": "0791234567", "A4": "007"}).findings == []
    assert book({"A1": "12", "A2": "Amman", "A3": "15"}).findings == []  # no real numbers in the column


# ---- numbers written into formulas ----


def test_a_rate_written_into_a_copied_formula_is_reported_once(book):
    cells = {f"B{r}": r for r in range(2, 6)}
    cells.update({f"C{r}": f"=B{r}*1.16" for r in range(2, 6)})
    found = [f for f in book(cells).findings if f.rule == "hardcoded-number"]
    assert len(found) == 1
    assert found[0].cell == "C2"
    assert found[0].others == ("C3", "C4", "C5")
    assert "1.16 is written into =B2*1.16 (in 4 cells" in found[0].message


def test_plain_numbers_and_function_arguments_are_fine(book):
    cells = {
        "A1": 5,
        "B1": "=ROUND(A1*100,2)",
        "C1": "=A1/12",
        "D1": "=LEFT(A1,3)",
        "E1": "=42",  # no cell in it: a constant, not a hidden assumption
        "F1": "=A1*-1",
    }
    assert not [f for f in book(cells).findings if f.rule == "hardcoded-number"]


# ---- links, hidden sheets, volatile functions ----


def test_hidden_and_very_hidden_sheets(tmp_path):
    wb = openpyxl.Workbook()
    wb.create_sheet("Old").sheet_state = "hidden"
    secret = wb.create_sheet("Secret")
    secret.sheet_state = "veryHidden"
    secret["A1"] = 1
    report = lint(save(wb, tmp_path / "hidden.xlsx"))
    hidden = {f.sheet: f.message for f in report.findings if f.rule == "hidden-sheet"}
    assert "only VBA can show it" in hidden["Secret"]
    assert hidden["Old"] == "the sheet is hidden (0 filled cells)"


def test_indirect_and_offset(book):
    report = book({"A1": 1, "B1": '=INDIRECT("A"&1)', "B2": "=OFFSET(A1,0,0)", "B3": "=OFFSET(A1,0,0)+1"})
    found = {f.message.split(" ")[0]: f for f in report.findings if f.rule == "volatile-function"}
    assert set(found) == {"INDIRECT", "OFFSET"}
    assert found["OFFSET"].others == ("B3",)
    assert found["OFFSET"].severity == Severity.INFO


def test_links_to_other_workbooks(book):
    report = book({"A1": "=[1]Prices!B2*2", "A2": "='[Rates.xlsx]Q1'!C3"})
    found = [f for f in report.findings if f.rule == "external-link"]
    assert len(found) == 1
    assert found[0].others == ("A2",)


def test_formulas_saved_without_results(book):
    report = book({"A1": 1, "A2": "=A1+1"}, skip=frozenset())
    assert rules(report) == [("no-saved-results", "")]
    assert book({"A1": 1, "A2": "=A1+1"}, results={"A2": 2}).findings == []
    assert book({"A1": 1}, skip=frozenset()).findings == []  # no formulas at all


# ---- the whole report ----


def test_skip_leaves_checks_out(book):
    assert book({"A1": "=A1+1"}, skip=frozenset({"circular", "no-saved-results"})).findings == []


def test_findings_come_in_sheet_order_worst_first(tmp_path):
    wb = openpyxl.Workbook()
    first = wb.active
    first.title = "First"
    second = wb.create_sheet("Second")
    second["A1"] = "=A1"
    first["A9"] = '=INDIRECT("B1")'
    first["A2"] = "=A2"
    report = lint(save(wb, tmp_path / "order.xlsx"))
    assert [(f.sheet, f.rule) for f in report.findings] == [
        ("", "no-saved-results"),
        ("First", "circular"),
        ("First", "volatile-function"),
        ("Second", "circular"),
    ]


def test_running_totals_stay_fast(tmp_path):
    """=SUM($A$1:A{n}) copied down reads every row above it: the loop check must not grow with
    the square of the sheet (it once took minutes on 30,000 rows)."""
    import time

    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 5001):
        ws.cell(row=r, column=1, value=r)
        ws.cell(row=r, column=2, value=f"=SUM($A$1:A{r})")
        ws.cell(row=r, column=3, value=f"=SUM($B$1:B{r})")
    path = save(wb, tmp_path / "running.xlsx")
    started = time.perf_counter()
    report = lint(path, frozenset({"no-saved-results"}))
    assert time.perf_counter() - started < 20
    assert report.findings == []


def test_array_formulas_tables_merged_cells_and_chart_sheets(tmp_path):
    from openpyxl.chart import BarChart, Reference
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Item", "Amount"])
    for i in range(5):
        ws.append([f"item {i}", i * 10])
    ws.add_table(Table(displayName="Sales", ref="A1:B6"))
    ws["D1"] = "=SUM(Sales[Amount])"
    ws["D2"] = ArrayFormula("D2", "=SUM(B2:B6*2)")
    ws.merge_cells("F1:G2")
    ws["F1"] = "merged"
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=6), titles_from_data=True)
    wb.create_chartsheet("Chart").add_chart(chart)
    report = lint(save(wb, tmp_path / "features.xlsx"), frozenset({"no-saved-results"}))
    assert report.findings == []
    assert report.formulas == 2
