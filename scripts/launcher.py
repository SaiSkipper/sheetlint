"""What SheetLint.exe runs: the app, or, with --check FOLDER, a quick try-out of the packed program.

The release workflow runs the check before it publishes, because a packed program can miss a file
that is there when the same code runs from its folder.
"""

import sys
import traceback
from pathlib import Path


def check(folder: Path) -> None:
    import tkinter as tk

    import openpyxl

    from sheetlint import app, report
    from sheetlint.lint import lint

    if not openpyxl.DEFUSEDXML:
        raise RuntimeError("defusedxml is not packed")
    book = openpyxl.Workbook()
    for row in ([1], [2], [3], ["=SUM(A1:A2)"], ["=#REF!+1"]):
        book.active.append(row)
    book.save(folder / "book.xlsx")
    result = lint(folder / "book.xlsx")
    if not result.findings or "book.xlsx" not in report.to_html([result]):
        raise RuntimeError("the mistakes in the test workbook were not found")
    root = tk.Tk()
    app.App(root)
    root.update()
    root.destroy()


def main() -> int:
    if sys.argv[1:2] != ["--check"]:
        from sheetlint.app import main as start

        start()
        return 0
    folder = Path(sys.argv[2])
    folder.mkdir(parents=True, exist_ok=True)
    try:
        check(folder)
    except BaseException:  # a packed window has no console, so the reason goes to a file
        (folder / "error.txt").write_text(traceback.format_exc(), encoding="utf-8")
        return 1
    (folder / "ok.txt").write_text("ok", encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
