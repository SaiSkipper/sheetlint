"""The window, driven without showing it. Skipped where there is no display (Linux CI)."""

import tkinter as tk

import openpyxl
import pytest
from conftest import save

from sheetlint.app import App
from sheetlint.lint import lint


@pytest.fixture
def root():
    try:
        window = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    window.withdraw()
    yield window
    window.destroy()


def test_the_window_lists_the_findings(root, tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=A1"
    wb.active["B1"] = "=OFFSET(A1,0,0)"
    result = lint(save(wb, tmp_path / "book.xlsx"))
    app = App(root)
    app.show(result)
    rows = [app.tree.item(i, "values") for i in app.tree.get_children()]
    assert [r[0] for r in rows] == ["note", "error", "note"]
    assert rows[1][1] == "Sheet!A1" and rows[1][3] == "circular"
    assert str(app.save_button.cget("state")) == "normal"
    assert "1 error, 2 notes" in app.summary.cget("text")


def test_an_unexpected_error_is_shown_once(monkeypatch):
    import types

    from sheetlint import app as module

    shown = []
    window = types.SimpleNamespace()
    module.show_errors(window)
    error = ValueError("odd file")

    def showerror(title, text):
        shown.append(text)
        window.report_callback_exception(ValueError, error, None)  # it repeats while the message is open

    monkeypatch.setattr(module.messagebox, "showerror", showerror)
    window.report_callback_exception(ValueError, error, None)
    assert len(shown) == 1 and "ValueError: odd file" in shown[0]
