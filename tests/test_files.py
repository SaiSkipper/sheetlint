"""Opening files safely, and the command line."""

import json
import zipfile

import openpyxl
import openpyxl.xml
import pytest
from conftest import save

from sheetlint.cli import main
from sheetlint.lint import lint
from sheetlint.workbook import UnreadableFile, load


def _workbook(tmp_path, cells=None, name="book.xlsx"):
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet"
    for cell, value in (cells or {"A1": 1}).items():
        wb.active[cell] = value
    return save(wb, tmp_path / name)


# ---- what it refuses ----


def test_files_that_are_not_workbooks_are_refused_with_a_reason(tmp_path):
    (tmp_path / "old.xls").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
    (tmp_path / "data.csv").write_text("a,b\n1,2\n")
    with zipfile.ZipFile(tmp_path / "other.zip", "w") as z:
        z.writestr("readme.txt", "hello")
    cases = {
        "old.xls": "old .xls file or a password-protected workbook",
        "data.csv": "not an Excel workbook",
        "other.zip": "not an Excel workbook",
        "missing.xlsx": "can't find",
    }
    for name, reason in cases.items():
        with pytest.raises(UnreadableFile, match=reason):
            load(tmp_path / name)


def test_a_file_that_unpacks_too_big_is_refused(tmp_path):
    path = tmp_path / "bomb.xlsx"
    with zipfile.ZipFile(_workbook(tmp_path)) as source, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for item in source.infolist():
            z.writestr(item, source.read(item.filename))
        z.writestr("xl/padding.bin", b"\0" * (3 * 1024 * 1024))  # 3 MB of zeros, a few KB packed
    with pytest.raises(UnreadableFile, match="more than the 2 MB limit"):
        load(path, max_mb=2)
    assert load(path, max_mb=10).sheets[0].numbers == {(1, 1): 1.0}


def test_xml_entity_tricks_are_refused(tmp_path):
    """A 'billion laughs' workbook would fill the memory; defusedxml stops it."""
    assert openpyxl.xml.DEFUSEDXML
    source = _workbook(tmp_path)
    path = tmp_path / "laughs.xlsx"
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as z:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "xl/workbook.xml":
                text = data.decode()
                body = text[text.index("<workbook") :]
                data = ('<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY lol "lol">'
                        '<!ENTITY lol2 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;">]>' + body).encode()
            z.writestr(item, data)
    with pytest.raises(UnreadableFile, match="can't read"):
        load(path)


def test_a_damaged_file_is_refused(tmp_path):
    path = tmp_path / "cut.xlsx"
    path.write_bytes(_workbook(tmp_path).read_bytes()[:300])
    with pytest.raises(UnreadableFile):
        load(path)


def test_the_workbook_is_never_changed(tmp_path):
    path = _workbook(tmp_path, {"A1": 1, "A2": "=A2"})
    before = path.read_bytes()
    lint(path)
    assert path.read_bytes() == before


# ---- command line ----


def run(capsys, *args):
    code = main([str(a) for a in args])
    out, err = capsys.readouterr()
    return code, out, err


def test_text_report_and_exit_codes(tmp_path, capsys):
    clean = _workbook(tmp_path, {"A1": 1, "A2": 2}, "clean.xlsx")
    loop = _workbook(tmp_path, {"A1": "=A1+1"}, "loop.xlsx")
    code, out, _ = run(capsys, clean)
    assert code == 0
    assert out == "clean.xlsx: 1 sheet, 2 filled cells, 0 formulas: no problems found\n"
    code, out, _ = run(capsys, loop)
    assert code == 1
    assert "loop.xlsx:Sheet!A1: error: the formula uses its own result [circular]" in out
    assert out.rstrip().endswith("1 error, 1 note")


def test_fail_on_decides_what_counts(tmp_path, capsys):
    notes_only = _workbook(tmp_path, {"A1": 1, "B1": "=OFFSET(A1,0,0)"})
    assert run(capsys, notes_only)[0] == 0
    assert run(capsys, notes_only, "--fail-on", "note")[0] == 1
    loop = _workbook(tmp_path, {"A1": "=A1"}, "loop.xlsx")
    assert run(capsys, loop, "--fail-on", "never")[0] == 0


def test_an_unreadable_file_exits_with_2_and_the_rest_are_still_checked(tmp_path, capsys):
    good = _workbook(tmp_path)
    code, out, err = run(capsys, tmp_path / "missing.xlsx", good)
    assert code == 2
    assert "sheetlint: can't find" in err
    assert "book.xlsx: 1 sheet" in out


def test_json_report(tmp_path, capsys):
    path = _workbook(tmp_path, {"A1": "=A1"})
    code, out, _ = run(capsys, path, "--format", "json")
    data = json.loads(out)
    assert code == 1
    assert data[0]["errors"] == 1
    circular = [f for f in data[0]["findings"] if f["rule"] == "circular"]
    assert circular[0] == {
        "rule": "circular",
        "severity": "error",
        "sheet": "Sheet",
        "cell": "A1",
        "message": "the formula uses its own result",
        "other_cells": [],
    }


def test_html_report_is_one_safe_file(tmp_path, capsys):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "<b onmouseover=alert(1)>x"
    ws["A1"] = 1
    ws["A2"] = "=A2"
    path = save(wb, tmp_path / "book.xlsx")
    out_file = tmp_path / "report.html"
    code, out, err = run(capsys, path, "--format", "html", "-o", out_file)
    page = out_file.read_text(encoding="utf-8")
    assert code == 1 and out == "" and "wrote" in err
    assert "<b onmouseover" not in page
    assert "&lt;b onmouseover=alert(1)&gt;x" in page
    assert "Content-Security-Policy" in page
    assert not (tmp_path / "report.html.part").exists()


def test_skip_and_checks_list(tmp_path, capsys):
    path = _workbook(tmp_path, {"A1": "=A1"})
    assert run(capsys, path, "--skip", "circular,no-saved-results")[0] == 0
    code, out, _ = run(capsys, "--checks")
    assert code == 0 and "sum-skips-cells" in out
    with pytest.raises(SystemExit) as e:
        main(["--skip", "nonsense", str(path)])
    assert e.value.code == 2


def test_no_files_is_a_usage_error(capsys):
    with pytest.raises(SystemExit) as e:
        main([])
    assert e.value.code == 2


def test_runs_as_a_module(tmp_path):
    import subprocess
    import sys

    path = _workbook(tmp_path)
    done = subprocess.run([sys.executable, "-m", "sheetlint", str(path)], capture_output=True, text=True, check=False)
    assert done.returncode == 0
    assert "no problems found" in done.stdout


def test_text_report_handles_arabic_sheet_names(tmp_path, capsys):
    wb = openpyxl.Workbook()
    wb.active.title = "المبيعات"
    wb.active["A1"] = "=A1"
    path = save(wb, tmp_path / "مبيعات.xlsx")
    code, out, _ = run(capsys, path)
    assert code == 1
    assert "مبيعات.xlsx:المبيعات!A1: error" in out


