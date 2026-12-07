"""Reading raw monthly CSVs (the six-column files sage.py writes) and finding pulls in raw/."""
from __future__ import annotations

import calendar
import csv
import re
import shutil
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

import config

_FILE = re.compile(r"^([A-Z][a-z]{2})(\d{2})\.csv$")
_PULL = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{4}")
_ABBR = {name: i for i, name in enumerate(calendar.month_abbr) if name}


def month_file_name(year: int, month: int) -> str:
    return f"{calendar.month_abbr[month]}{str(year)[-2:]}.csv"


def parse_month(text: str) -> tuple[int, int]:
    """'Oct26' or 'Oct26.csv' -> (2026, 10)."""
    name = text.strip()
    match = _FILE.match(name if name.endswith(".csv") else name + ".csv")
    if not match or match.group(1) not in _ABBR:
        raise ValueError(f"Not a month: {text!r} (expected like Oct26)")
    return 2000 + int(match.group(2)), _ABBR[match.group(1)]


def to_decimal(text) -> Decimal:
    s = str(text if text is not None else "").strip().replace(",", "").replace("$", "")
    if s in ("", "nan", "None"):
        return Decimal(0)
    negative = s.startswith("(") and s.endswith(")")
    try:
        value = Decimal(s.strip("()"))
    except InvalidOperation as exc:
        raise ValueError(f"Not a number: {text!r}") from exc
    return -value if negative else value


def read_raw(path: Path) -> list[dict]:
    cols = config.EXPECTED_COLUMNS
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames != cols:
            raise ValueError(f"{path.name}: columns are {reader.fieldnames}, expected {cols}")
        rows = []
        for r in reader:
            account = (r[cols[0]] or "").strip()
            number = re.match(r"\s*(\d{4,6})", account)      # "40100--Revenue - Vertical" -> 40100
            rows.append({
                "account": account,
                "acct_no": number.group(1) if number else None,
                "location": (r[cols[1]] or "").strip(),
                "location_name": (r[cols[2]] or "").strip(),
                "opening": to_decimal(r[cols[3]]),
                "period": to_decimal(r[cols[4]]),
                "closing": to_decimal(r[cols[5]]),
                "_raw": [r[c] for c in cols],                  # published exactly as received
            })
        return rows


def pull_dirs() -> list[Path]:
    if not config.RAW_OUTPUT_DIR.exists():
        return []
    return sorted(p for p in config.RAW_OUTPUT_DIR.iterdir() if p.is_dir() and _PULL.match(p.name))


def latest_by_month() -> dict[tuple[int, int], tuple[str, Path]]:
    """For each month, the newest pull holding it: {(year, month): (pull_id, file)}."""
    out = {}
    for d in pull_dirs():
        for f in d.glob("*.csv"):
            try:
                out[parse_month(f.name)] = (d.name, f)
            except ValueError:
                continue
    return out


def previous_pull(ym: tuple[int, int], before_pull_id: str):
    best = None
    for d in pull_dirs():
        if d.name >= before_pull_id:
            continue
        f = d / month_file_name(*ym)
        if f.exists():
            best = (d.name, f)
    return best


def prune(now: datetime | None = None) -> list[str]:
    cutoff = (now or datetime.now()) - timedelta(days=30 * config.RAW_RETENTION_MONTHS)
    removed = []
    for d in pull_dirs():
        if datetime.strptime(d.name[:10], "%Y-%m-%d") < cutoff:
            shutil.rmtree(d)
            removed.append(d.name)
    return removed
