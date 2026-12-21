from sheetlint import refs
from sheetlint.refs import Area


def test_parse_area_reads_cells_ranges_columns_and_rows():
    assert refs.parse_area("B2") == Area(None, 2, 2, 2, 2)
    assert refs.parse_area("$B$2:C$9") == Area(None, 2, 2, 3, 9)
    assert refs.parse_area("C9:B2") == Area(None, 2, 2, 3, 9)
    assert refs.parse_area("A:B") == Area(None, 1, 1, 2, refs.MAX_ROW)
    assert refs.parse_area("3:5") == Area(None, 1, 3, refs.MAX_COLUMN, 5)
    assert refs.parse_area("'Q1 Sales'!A1") == Area("Q1 Sales", 1, 1, 1, 1)
    assert refs.parse_area("'Bob''s'!A1").sheet == "Bob's"


def test_parse_area_leaves_names_tables_and_other_workbooks_alone():
    assert refs.parse_area("TaxRate") is None
    assert refs.parse_area("Table1[Amount]") is None
    assert refs.parse_area("[1]Sheet1!A1") is None
    assert refs.parse_area("'[Budget.xlsx]Q1'!B2") is None
    assert refs.parse_area("XFE1") is None  # past the last column


def test_copied_formulas_have_the_same_shape():
    assert refs.shape("=B2*C2", 4, 2) == refs.shape("=B3*C3", 4, 3)
    assert refs.shape("=SUM(B2:B9)", 2, 10) == refs.shape("=SUM(C2:C9)", 3, 10)
    assert refs.shape("=B2*$F$1", 4, 2) == refs.shape("=B3*$F$1", 4, 3)
    assert refs.shape("=sum(B2)", 3, 2) == refs.shape("=SUM(B2)", 3, 2)


def test_changed_formulas_have_another_shape():
    assert refs.shape("=B3*1.16", 4, 3) != refs.shape("=B2*C2", 4, 2)
    assert refs.shape("=B2*$F$1", 4, 2) != refs.shape("=B3*$F$2", 4, 3)  # absolute row moved
    assert refs.shape("=Other!B2", 4, 2) != refs.shape("=B2", 4, 2)


def test_number_literals_know_whole_function_arguments():
    found = [(lit.text, lit.whole_argument) for lit in refs.number_literals("=ROUND(B2*1.16,2)+VLOOKUP(A2,T,3,FALSE)")]
    assert found == [("1.16", False), ("2", True), ("3", True)]
    assert [lit.text for lit in refs.number_literals("=15%*C3-ROUND(D3,-2)")] == ["15%", "-2"]


def test_functions_and_error_literals():
    assert list(refs.functions("=_xlfn.XLOOKUP(A1,B:B,C:C)+sum(D1)")) == ["XLOOKUP", "SUM"]
    assert refs.has_error_literal("=B2-#REF!")
    assert refs.has_error_literal("=SUM(Sheet2!#REF!)")
    assert not refs.has_error_literal('="#REF!"')
    assert not refs.has_error_literal("=B2")


def test_a_formula_that_cannot_be_read_has_no_tokens():
    assert refs.tokens('="unclosed') == ()
    assert refs.shape('="unclosed', 1, 1) == ""
