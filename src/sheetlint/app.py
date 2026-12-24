"""A small window for people who don't use the command line: choose a workbook, see what is
wrong with it, save the report as a page to send. Built on tkinter, which comes with Python."""

from __future__ import annotations

import os
import sys
import tempfile
import threading
import tkinter as tk
import traceback
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import __version__, report
from .lint import Report, lint
from .model import Severity
from .workbook import UnreadableFile

_LEVEL_COLOURS = {"error": "#c62828", "warning": "#b26a00", "note": "#1f6f8b"}


class App:
    def __init__(self, root: tk.Tk, start: Path | None = None):
        self.root = root
        self.report: Report | None = None
        root.title("sheetlint")
        root.geometry("1000x620")
        root.minsize(720, 420)

        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        style.configure("Title.TLabel", font=("Segoe UI", 15, "bold"))
        style.configure("Summary.TLabel", font=("Segoe UI", 11))
        style.configure("Treeview", rowheight=26)

        top = ttk.Frame(root, padding=(16, 14, 16, 8))
        top.pack(fill="x")
        ttk.Label(top, text="Check an Excel workbook", style="Title.TLabel").pack(side="left")
        self.save_button = ttk.Button(top, text="Save report…", command=self.save, state="disabled")
        self.save_button.pack(side="right")
        self.open_button = ttk.Button(top, text="Open report in browser", command=self.open_in_browser, state="disabled")
        self.open_button.pack(side="right", padx=8)
        ttk.Button(top, text="Choose workbook…", command=self.choose).pack(side="right")

        self.summary = ttk.Label(
            root,
            text="Choose an .xlsx or .xlsm file. It is only read, never changed.",
            style="Summary.TLabel",
            padding=(16, 0, 16, 8),
        )
        self.summary.pack(fill="x")

        table = ttk.Frame(root, padding=(16, 0, 16, 16))
        table.pack(fill="both", expand=True)
        columns = ("level", "where", "problem", "check")
        self.tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="browse")
        for name, title, width, stretch in (
            ("level", "Level", 80, False),
            ("where", "Where", 150, False),
            ("problem", "Problem", 600, True),
            ("check", "Check", 160, False),
        ):
            self.tree.heading(name, text=title, anchor="w")
            self.tree.column(name, width=width, stretch=stretch, anchor="w")
        for level, colour in _LEVEL_COLOURS.items():
            self.tree.tag_configure(level, foreground=colour)
        scroll = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", self.show_details)

        if start is not None:
            root.after(100, lambda: self.check(start))

    def choose(self) -> None:
        name = filedialog.askopenfilename(
            title="Choose a workbook", filetypes=[("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if name:
            self.check(Path(name))

    def check(self, path: Path) -> None:
        self.summary.configure(text=f"Checking {path.name}…")
        self.root.config(cursor="watch")

        def work() -> None:
            try:
                result: Report | str = lint(path)
            except UnreadableFile as e:
                result = str(e)
            except Exception as e:  # whatever it is, the window must stop waiting and say so
                result = f"an unexpected error stopped the check ({type(e).__name__}: {e})"
            self.root.after(0, lambda: self.show(result))

        threading.Thread(target=work, daemon=True).start()

    def show(self, result: Report | str) -> None:
        self.root.config(cursor="")
        self.tree.delete(*self.tree.get_children())
        if isinstance(result, str):
            self.report = None
            self.summary.configure(text="")
            self.save_button.configure(state="disabled")
            self.open_button.configure(state="disabled")
            messagebox.showerror("Can't check this file", result[0].upper() + result[1:] + ".")
            return
        self.report = result
        self.summary.configure(text=summary_line(result))
        for i, f in enumerate(result.findings):
            where = f"{f.sheet}!{f.cell}" if f.sheet and f.cell else (f.sheet or "workbook")
            problem = f.message
            self.tree.insert("", "end", iid=str(i), values=(f.severity.label, where, problem, f.rule),
                             tags=(f.severity.label,))
        self.save_button.configure(state="normal")
        self.open_button.configure(state="normal")

    def show_details(self, _event: object) -> None:
        if self.report is None or not self.tree.selection():
            return
        f = self.report.findings[int(self.tree.selection()[0])]
        text = f.message
        if f.others:
            text += "\n\nAlso in: " + ", ".join(f.others[:60]) + (" …" if len(f.others) > 60 else "")
        messagebox.showinfo(f"{f.sheet}!{f.cell}" if f.cell else (f.sheet or "Workbook"), text)

    def save(self) -> None:
        if self.report is None:
            return
        name = filedialog.asksaveasfilename(
            title="Save the report",
            defaultextension=".html",
            initialfile=f"{self.report.path.stem} check.html",
            filetypes=[("Web page", "*.html")],
        )
        if name:
            try:
                Path(name).write_text(report.to_html([self.report]), encoding="utf-8")
            except OSError as e:
                messagebox.showerror("Can't save the report", f"{name}\n\n{e.strerror or e}")

    def open_in_browser(self) -> None:
        if self.report is None:
            return
        handle, name = tempfile.mkstemp(prefix="sheetlint-", suffix=".html")
        with os.fdopen(handle, "w", encoding="utf-8") as page:
            page.write(report.to_html([self.report]))
        webbrowser.open(Path(name).as_uri())


def summary_line(r: Report) -> str:
    counts = [(r.count(Severity.ERROR), "error"), (r.count(Severity.WARNING), "warning"), (r.count(Severity.INFO), "note")]
    found = ", ".join(f"{n:,} {word}{'s' if n != 1 else ''}" for n, word in counts if n) or "no problems found"
    return f"{r.path.name}: {found}  ·  {len(r.sheets)} sheets, {r.cells:,} cells, {r.formulas:,} formulas"


def show_errors(root: tk.Tk) -> None:
    """Show an unexpected error in the window: the Windows download has no console to print one to."""
    showing = False

    def show(_kind: type[BaseException], error: BaseException, _trace: object) -> None:
        nonlocal showing
        if sys.stderr:
            traceback.print_exception(error)
        if not showing:  # an error that repeats must not pile up windows
            showing = True
            messagebox.showerror("Something went wrong",
                                 f"That did not work because of an unexpected error:\n\n{type(error).__name__}: {error}")
            showing = False

    root.report_callback_exception = show


def main() -> None:
    root = tk.Tk()
    if getattr(sys, "frozen", False):
        root.iconbitmap(default=sys.executable)
    show_errors(root)
    start = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    App(root, start)
    root.title(f"sheetlint {__version__}")
    root.mainloop()


if __name__ == "__main__":
    main()
