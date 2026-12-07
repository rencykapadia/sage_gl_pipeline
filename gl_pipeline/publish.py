"""Write the published files (plan: "Outputs (the data contract)"), through storage.py."""
from __future__ import annotations

import csv
from datetime import datetime

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import config
from mapper import MAPPED_COLUMNS

RUNLOG_HEADER = ["When", "Who", "Months", "Pull ID", "Mapping version", "Result"]


def write_gl_mapped(storage, name: str, mapped_by_month: dict) -> int:
    count = 0

    def write(tmp):
        nonlocal count
        with open(tmp, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(config.EXPECTED_COLUMNS + MAPPED_COLUMNS)
            for ym in sorted(mapped_by_month):
                for r in mapped_by_month[ym]:
                    w.writerow(r["_raw"] + [r[c] for c in MAPPED_COLUMNS])
                    count += 1
    storage.write(name, write)
    return count


def _xlsx(storage, name: str, sheets: dict) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, (header, rows) in sheets.items():
        ws = wb.create_sheet(title[:31])
        ws.append(header)
        for c in ws[1]:
            c.font = Font(bold=True)
        for row in rows:
            ws.append([float(v) if hasattr(v, "as_tuple") else v for v in row])
        for i, h in enumerate(header, 1):
            ws.column_dimensions[get_column_letter(i)].width = max(12, min(70, len(str(h)) + 6))
        ws.freeze_panes = "A2"
    storage.write(name, wb.save)


def write_exceptions(storage, name: str, exceptions: list, checks: list, findings: list) -> None:
    """Unmapped codes and accounts with months, rows and amounts; failed checks (mapping and result)."""
    failed = [[f.level, f.code, "", f"{f.key}: {f.message}"] for f in findings]
    failed += [[c["level"], c["check"], c["month"], c["detail"]] for c in checks]
    _xlsx(storage, name, {
        "Unmapped": (["Location", "Location name", "Account", "Why", "Months", "Rows", "Net amount"],
                     [[e["location"], e["location_name"], e["account"], e["reason"], e["months"], e["rows"], e["net"]]
                      for e in exceptions]),
        "Failed checks": (["Level", "Check", "Month", "Detail"], failed),
    })


def write_changes(storage, name: str, comparisons: list) -> None:
    """Month-by-month movement against the previous pull."""
    rows = []
    for c in comparisons:
        for k in ("rows", "revenue", "cogs", "opex", "net"):
            rows.append([c["month"], c["status"], k, c["new"][k], c["old"][k] if c["old"] else None, c["deltas"].get(k)])
    _xlsx(storage, name, {"Movement": (["Month", "Status", "Measure", "This pull", "Previous pull", "Change"], rows)})


def append_runlog(storage, name: str, when: datetime, who: str, months: str, pull_id: str, version: str, result: str):
    storage.append_line(name, RUNLOG_HEADER,
                        [when.strftime("%Y-%m-%d %H:%M"), who, months, pull_id, version, result])
