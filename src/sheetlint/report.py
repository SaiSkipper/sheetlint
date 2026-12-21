"""Writing reports: plain text for the terminal, JSON for scripts, HTML to share."""

from __future__ import annotations

import html
import json
from datetime import datetime

from . import __version__
from .lint import Report
from .model import Finding, Severity

_COLOURS = {Severity.ERROR: "\033[31m", Severity.WARNING: "\033[33m", Severity.INFO: "\033[36m"}
_RESET = "\033[0m"


def _where(f: Finding) -> str:
    if not f.sheet:
        return "workbook"
    return f"{f.sheet}!{f.cell}" if f.cell else f.sheet


def _summary(reports: list[Report]) -> str:
    errors = sum(r.count(Severity.ERROR) for r in reports)
    warnings = sum(r.count(Severity.WARNING) for r in reports)
    notes = sum(r.count(Severity.INFO) for r in reports)
    if errors == warnings == notes == 0:
        return "no problems found"
    parts = [(errors, "error"), (warnings, "warning"), (notes, "note")]
    return ", ".join(f"{n:,} {word}{'s' if n != 1 else ''}" for n, word in parts if n)


def text(reports: list[Report], colour: bool = False) -> str:
    lines = []
    for report in reports:
        for f in report.findings:
            label = f.severity.label
            if colour:
                label = f"{_COLOURS[f.severity]}{label}{_RESET}"
            lines.append(f"{report.path.name}:{_where(f)}: {label}: {f.message} [{f.rule}]")
        lines.append(
            f"{report.path.name}: {len(report.sheets)} sheet{'s' if len(report.sheets) != 1 else ''}, "
            f"{report.cells:,} filled cells, {report.formulas:,} formulas: {_summary([report])}"
        )
    return "\n".join(lines) + "\n"


def to_json(reports: list[Report]) -> str:
    data = [
        {
            "file": str(r.path),
            "sheets": r.sheets,
            "cells": r.cells,
            "formulas": r.formulas,
            "errors": r.count(Severity.ERROR),
            "warnings": r.count(Severity.WARNING),
            "notes": r.count(Severity.INFO),
            "findings": [f.to_dict() for f in r.findings],
        }
        for r in reports
    ]
    return json.dumps(data, ensure_ascii=False, indent=2) + "\n"


_STYLE = """
:root { color-scheme: light; --ink:#1d2433; --muted:#5d6778; --line:#e3e7ee; --paper:#ffffff; --wash:#f6f8fb;
        --error:#c62828; --warning:#b26a00; --note:#1f6f8b; }
* { box-sizing: border-box; }
body { margin:0; font:15px/1.5 "Segoe UI", system-ui, sans-serif; color:var(--ink); background:var(--wash); }
main { max-width:1100px; margin:0 auto; padding:32px 24px 64px; }
h1 { font-size:26px; margin:0 0 4px; }
.meta { color:var(--muted); margin:0 0 28px; }
section { background:var(--paper); border:1px solid var(--line); border-radius:10px; margin:0 0 28px; overflow:hidden; }
section > header { padding:18px 22px; border-bottom:1px solid var(--line); }
section h2 { font-size:19px; margin:0; word-break:break-all; }
.counts { display:flex; gap:10px; flex-wrap:wrap; margin-top:10px; }
.pill { border-radius:999px; padding:2px 12px; font-size:13px; font-weight:600; background:var(--wash); color:var(--muted); }
.pill.error { background:#fdecea; color:var(--error); } .pill.warning { background:#fff4e0; color:var(--warning); }
.pill.note { background:#e6f3f7; color:var(--note); } .pill.ok { background:#e7f5ea; color:#2e7d32; }
table { width:100%; border-collapse:collapse; }
th, td { text-align:left; vertical-align:top; padding:10px 14px; border-bottom:1px solid var(--line); }
th { font-size:12px; text-transform:uppercase; letter-spacing:.04em; color:var(--muted); background:var(--wash); }
tr:last-child td { border-bottom:0; }
td.where { white-space:nowrap; font-family:Consolas, "Cascadia Mono", monospace; font-size:14px; }
td.rule { white-space:nowrap; color:var(--muted); font-size:13px; }
.sev { font-weight:700; font-size:13px; text-transform:uppercase; }
.sev.error { color:var(--error); } .sev.warning { color:var(--warning); } .sev.note { color:var(--note); }
details { margin-top:6px; color:var(--muted); font-size:13px; } summary { cursor:pointer; }
.empty { padding:22px; color:#2e7d32; font-weight:600; }
footer { color:var(--muted); font-size:13px; text-align:center; }
"""


def to_html(reports: list[Report]) -> str:
    e = html.escape
    sections = []
    for r in reports:
        pills = []
        for severity, word in ((Severity.ERROR, "error"), (Severity.WARNING, "warning"), (Severity.INFO, "note")):
            n = r.count(severity)
            if n:
                pills.append(f'<span class="pill {word}">{n:,} {word}{"s" if n != 1 else ""}</span>')
        if not pills:
            pills.append('<span class="pill ok">no problems found</span>')
        pills.append(f'<span class="pill">{len(r.sheets)} sheets · {r.cells:,} cells · {r.formulas:,} formulas</span>')
        if r.findings:
            rows = []
            for f in r.findings:
                more = ""
                if f.others:
                    shown = ", ".join(e(c) for c in f.others[:200])
                    extra = f" and {len(f.others) - 200:,} more" if len(f.others) > 200 else ""
                    more = f"<details><summary>{len(f.others):,} more cells</summary>{shown}{extra}</details>"
                label = f.severity.label
                rows.append(
                    f'<tr><td><span class="sev {label}">{label}</span></td><td class="where">{e(_where(f))}</td>'
                    f'<td>{e(f.message)}{more}</td><td class="rule">{e(f.rule)}</td></tr>'
                )
            body = (
                "<table><thead><tr><th>Level</th><th>Where</th><th>Problem</th><th>Check</th></tr></thead>"
                f"<tbody>{''.join(rows)}</tbody></table>"
            )
        else:
            body = '<p class="empty">No problems found.</p>'
        sections.append(
            f'<section><header><h2>{e(r.path.name)}</h2><div class="counts">{"".join(pills)}</div></header>'
            f"{body}</section>"
        )
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    return (
        '<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width, initial-scale=1">'
        "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">"
        f"<title>sheetlint report</title><style>{_STYLE}</style></head><body><main>"
        f"<h1>Workbook check</h1><p class=\"meta\">{e(_summary(reports))} · {stamp}</p>"
        f"{''.join(sections)}<footer>sheetlint {e(__version__)}</footer></main></body></html>\n"
    )
