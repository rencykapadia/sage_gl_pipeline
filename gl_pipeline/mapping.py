"""
Load and check one version of GL Mapping Master.xlsx (Master_vN layout, from v2 on).

Workbook layout this reads:
- Version: a "Current version" label in column A with the version in column B (B3 today; the plan says B2,
  but the banner row moved it), then a table whose header row starts with "Version".
- Master_vN: banner on row 1, headers on row 2, data from row 3. Each row is unique on Row type + Key + Context.
  Location rows (Row type = Location): one per GL code.
  Account rows (Row type = Account): Context = Account (name, statement, Y/N flags, status), then one row each
  for the contexts Retail, Grow, Expense Tracker and Corp (Class, P&L line).
- Lists: banner on row 1, headers on row 2.
- Cell values: a real value, "NA" (does not apply), "** MISSING **" (red, still to fill),
  or an amber cell holding two values separated by " / " (sources disagree).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

import config

MISSING = "** MISSING **"
NA = "NA"
AMBER_FILL = "FFFFE699"

# Master_vN column headers
C_ROWTYPE, C_KEY, C_CONTEXT, C_NAME = "Row type", "Key (GL code / account no.)", "Context", "Name (GL)"
C_STATE, C_TYPE = "State", "Type / statement"
C_PROJ, C_MAPLOC = "Projection location (Projection Master)", "Map Loc #"
C_FTAB, C_PROD = "Forecast tab (Retail Forecast)", "Production rollup (Expense Tracker)"
C_CLASS, C_LINE = "Class", "P&L line"
C_KEEP, C_INRF = "Keep account detail (Y/N)", "In Retail Forecast (Y/N)"
C_STATUS, C_NOTE = "Status", "Note / question"
REQUIRED_HEADERS = [C_ROWTYPE, C_KEY, C_CONTEXT, C_NAME, C_STATE, C_TYPE, C_PROJ, C_MAPLOC, C_FTAB, C_PROD,
                    C_CLASS, C_LINE, C_KEEP, C_INRF, C_STATUS]

ACCOUNT_CONTEXTS = ["Retail", "Grow", "Expense Tracker", "Corp"]

# How the script treats each Status value. Anything else is an error.
STATUS_USE = {
    "Mapped": "use",
    "Excluded": "exclude",
    "Excluded (proposed)": "exclude",
    "Retired": "exclude",
    "Needs decision": "undecided",
    "New (not in v1)": "undecided",
    "Not yet in GL": "not_in_gl",
    "Not in GL": "not_in_gl",
}

# Fields a workbook needs, by row. A red or amber cell here stops the run (config.MISSING_BLOCKS_PUBLISH).
LOCATION_NEEDS = {
    "*": [C_STATE, C_TYPE, C_PROJ],
    "Retail": [C_FTAB],
    "Grow": [C_PROD], "Lab": [C_PROD], "Production": [C_PROD],
}
ACCOUNT_NEEDS = {
    "Account": [C_TYPE, C_KEEP, C_INRF],
    "Retail": [C_CLASS, C_LINE],
    "Grow": [C_CLASS, C_LINE],
    "Expense Tracker": [C_CLASS],
    "Corp": [C_CLASS],
}

# Allowed values: (row type, context or "*", column) -> Lists column
LIST_CHECKS = {
    ("Location", "*", C_STATE): "State",
    ("Location", "*", C_TYPE): "Location type",
    ("Location", "*", C_PROJ): "Projection store",
    ("Location", "*", C_FTAB): "Forecast tab",
    ("Location", "*", C_PROD): "Production rollup",
    ("Account", "Account", C_TYPE): "Statement",
    ("Account", "Account", C_KEEP): "Yes / No",
    ("Account", "Account", C_INRF): "Yes / No",
    ("Account", "Retail", C_LINE): "Retail P&L line",
    ("Account", "Grow", C_LINE): "Grow P&L line",
    ("Account", "Grow", C_CLASS): "Grow class",
    ("Account", "Expense Tracker", C_CLASS): "Production class",
}
# "Not Assigned" is the value Glenn uses for a field that has no target yet (rows that are not Mapped).
PLACEHOLDERS = {NA, MISSING, "Not Assigned", None}


@dataclass
class Finding:
    level: str      # "error" stops publishing; "warning" is reported
    code: str
    key: str
    message: str


@dataclass
class Mapping:
    version: str
    status: str
    sheet: str
    locations: dict                      # GL code -> {column: value}
    accounts: dict                       # account no. -> {context: {column: value}}
    amber: set                           # (row type, key, context, column) cells still amber
    findings: list = field(default_factory=list)

    @property
    def errors(self):
        return [f for f in self.findings if f.level == "error"]

    @property
    def warnings(self):
        return [f for f in self.findings if f.level == "warning"]


def _clean(value):
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, str):
        value = value.strip()
        return value or None
    return value


def _key(value) -> str | None:
    value = _clean(value)
    return None if value is None else str(value)


def is_blank(value) -> bool:
    return value is None or value == MISSING


def value_or_empty(value) -> str:
    """For GL_Mapped: NA becomes empty; a red cell becomes **MISSING** (the Projection Master's marker)."""
    value = _clean(value)
    if value == MISSING:
        return "**MISSING**"
    return "" if value in (None, NA) else str(value)


# ---------------------------------------------------------------- Version sheet

def read_versions(wb) -> tuple[str | None, list[dict]]:
    ws = wb["Version"]
    current, rows, header = None, [], None
    for row in ws.iter_rows(values_only=True):
        first = _clean(row[0]) if row else None
        if first == "Current version":
            current = _clean(row[1])
        elif first == "Version" and header is None:
            header = [str(h).strip() if h else "" for h in row]
        elif header and isinstance(first, str) and re.fullmatch(r"v\d+", first):
            rows.append({header[i]: _clean(row[i]) for i in range(len(header)) if header[i]})
    if header is None:
        raise ValueError("Version sheet: no header row starting with 'Version'.")
    return current, rows


def version_sheet(version_row: dict) -> str | None:
    """The mapping sheet named on a version row (first column whose header starts 'Mapping sheet' or 'Location sheet')."""
    for name, value in version_row.items():
        if name.startswith(("Mapping sheet", "Location sheet", "Master sheet")):
            return value
    return None


# ---------------------------------------------------------------- loading

def _read_lists(wb) -> dict[str, set]:
    ws = wb["Lists"]
    header_row = next(i for i, r in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), 1)
                      if r and "Location type" in r)
    header = [_clean(c.value) for c in ws[header_row]]
    lists = {h: set() for h in header if h}
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        for i, h in enumerate(header):
            if h and i < len(row) and _clean(row[i]) is not None:
                lists[h].add(_clean(row[i]))
    return lists


def _read_store_names(wb) -> set:
    if "Store_Hierarchy" not in wb.sheetnames:
        return set()
    ws = wb["Store_Hierarchy"]
    names, col = set(), None
    for row in ws.iter_rows(values_only=True):
        if col is None:
            if row and "Lookup / Map Name" in row:
                col = row.index("Lookup / Map Name")
            continue
        if _clean(row[col]):
            names.add(_clean(row[col]))
    return names


def load_mapping(path: str | Path | None = None, version: str | None = None) -> Mapping:
    path = path or config.MAPPING_WORKBOOK_PATH
    wb = openpyxl.load_workbook(path)        # formatting is needed to see amber cells
    current, version_rows = read_versions(wb)
    version = version or current
    findings: list[Finding] = []

    for vr in version_rows:
        sheet = version_sheet(vr)
        if sheet not in wb.sheetnames:
            level = "error" if vr["Version"] == version else "warning"
            findings.append(Finding(level, "VERSION_SHEET_MISSING", vr["Version"],
                                    f"Version {vr['Version']} names sheet '{sheet}', which is not in this workbook"))

    vrow = next((r for r in version_rows if r["Version"] == version), None)
    if vrow is None:
        raise ValueError(f"Version {version!r} is not listed on the Version sheet.")
    sheet = version_sheet(vrow)
    status = vrow.get("Status") or ""
    if sheet not in wb.sheetnames:
        return Mapping(version, status, sheet, {}, {}, set(), findings)

    ws = wb[sheet]
    header = [_clean(c.value) for c in ws[2]]
    missing_headers = [h for h in REQUIRED_HEADERS if h not in header]
    if missing_headers:
        findings.append(Finding("error", "MASTER_LAYOUT", sheet, f"Row 2 is missing columns: {missing_headers}"))
        return Mapping(version, status, sheet, {}, {}, set(), findings)
    col = {h: i for i, h in enumerate(header) if h}

    lists = _read_lists(wb)
    store_names = _read_store_names(wb)
    locations, accounts, amber, seen = {}, {}, set(), set()

    for row in ws.iter_rows(min_row=3):
        values = [_clean(c.value) for c in row]
        if not any(v is not None for v in values):
            continue
        rtype, key, ctx = values[col[C_ROWTYPE]], _key(values[col[C_KEY]]), values[col[C_CONTEXT]]
        rid = f"{rtype} {key} {ctx}"
        if rtype not in ("Location", "Account") or key is None or ctx is None:
            findings.append(Finding("error", "BAD_ROW", f"row {row[0].row}", "Row type, Key or Context is empty or unknown"))
            continue
        if (rtype, key, ctx) in seen:
            findings.append(Finding("error", "DUPLICATE_KEY", rid, "Row type + Key + Context appears more than once"))
            continue
        seen.add((rtype, key, ctx))
        record = {h: values[i] for h, i in col.items()}
        for h, i in col.items():
            cell = row[i]
            fill = cell.fill.fgColor.rgb if cell.fill is not None and cell.fill.fill_type else None
            if fill == AMBER_FILL and isinstance(values[i], str) and " / " in values[i]:
                amber.add((rtype, key, ctx, h))
        if rtype == "Location":
            locations[key] = record
        else:
            accounts.setdefault(key, {})[ctx] = record

    m = Mapping(version, status, sheet, locations, accounts, amber, findings)
    _check(m, lists, store_names)
    return m


# ---------------------------------------------------------------- checks

def _gap_level() -> str:
    return "error" if config.MISSING_BLOCKS_PUBLISH else "warning"


def _check_needed(m, rtype, key, ctx, record, needed):
    for column in needed:
        value = record.get(column)
        if is_blank(value):
            m.findings.append(Finding(_gap_level(), "MISSING", f"{rtype} {key} {ctx}", f"{column} is red / blank"))
        elif (rtype, key, ctx, column) in m.amber:
            m.findings.append(Finding(_gap_level(), "AMBER", f"{rtype} {key} {ctx}",
                                      f"{column} still holds two values: '{value}'"))


def _check_lists(m, rtype, key, ctx, record, lists):
    for (lrtype, lctx, column), list_name in LIST_CHECKS.items():
        if lrtype != rtype or (lctx != "*" and lctx != ctx):
            continue
        value = record.get(column)
        if value in PLACEHOLDERS or (rtype, key, ctx, column) in m.amber:
            continue
        if value not in lists.get(list_name, set()):
            m.findings.append(Finding("error", "NOT_ON_LISTS", f"{rtype} {key} {ctx}",
                                      f"{column} = '{value}' is not on Lists ({list_name})"))


def _check(m: Mapping, lists: dict, store_names: set) -> None:
    # locations
    tab_owner = {}
    for code, rec in m.locations.items():
        status = rec.get(C_STATUS)
        if status not in STATUS_USE:
            m.findings.append(Finding("error", "UNKNOWN_STATUS", f"Location {code}", f"Status '{status}' is not one the script knows"))
            continue
        if STATUS_USE[status] == "undecided":
            m.findings.append(Finding("warning", "NEEDS_DECISION", f"Location {code}", rec.get(C_NOTE) or status))
        if STATUS_USE[status] != "use":
            continue
        loc_type = rec.get(C_TYPE)
        _check_needed(m, "Location", code, "Location", rec, LOCATION_NEEDS["*"] + LOCATION_NEEDS.get(loc_type, []))
        _check_lists(m, "Location", code, "Location", rec, lists)
        if loc_type not in config.CONTEXT_BY_LOCATION_TYPE:
            m.findings.append(Finding("error", "NO_CONTEXT", f"Location {code}",
                                      f"Type '{loc_type}' has no context in config.CONTEXT_BY_LOCATION_TYPE"))
        if loc_type == "Retail" and store_names and rec.get(C_PROJ) not in PLACEHOLDERS \
                and rec.get(C_PROJ) not in store_names:
            m.findings.append(Finding("warning", "NOT_IN_HIERARCHY", f"Location {code}",
                                      f"Projection location '{rec.get(C_PROJ)}' is not on Store_Hierarchy"))
        tab = rec.get(C_FTAB)
        if loc_type == "Retail" and tab not in PLACEHOLDERS:
            if tab in tab_owner:
                m.findings.append(Finding("error", "TWO_CODES_ONE_STORE", f"Location {code}",
                                          f"Forecast tab '{tab}' is also mapped from {tab_owner[tab]}"))
            tab_owner[tab] = code

    # accounts
    for acct, contexts in m.accounts.items():
        base = contexts.get("Account")
        if base is None:
            m.findings.append(Finding("error", "NO_ACCOUNT_ROW", f"Account {acct}", "No row with Context = Account"))
            continue
        status = base.get(C_STATUS)
        if status not in STATUS_USE:
            m.findings.append(Finding("error", "UNKNOWN_STATUS", f"Account {acct}", f"Status '{status}' is not one the script knows"))
            continue
        if STATUS_USE[status] == "undecided":
            m.findings.append(Finding("warning", "NEEDS_DECISION", f"Account {acct}", base.get(C_NOTE) or status))
        missing_ctx = [c for c in ACCOUNT_CONTEXTS if c not in contexts]
        if missing_ctx:
            m.findings.append(Finding("error", "MISSING_CONTEXT_ROW", f"Account {acct}", f"No row for context(s) {missing_ctx}"))
        if STATUS_USE[status] != "use":
            continue
        for ctx, rec in contexts.items():
            _check_needed(m, "Account", acct, ctx, rec, ACCOUNT_NEEDS.get(ctx, []))
            _check_lists(m, "Account", acct, ctx, rec, lists)

    # values that differ only by capitals, e.g. 'Inv/Other' and 'Inv/other', split totals in the workbooks
    for column, scope in ((C_CLASS, None), (C_LINE, None), (C_PROJ, "Location")):
        by_lower = {}
        for rec in list(m.locations.values()) + [r for c in m.accounts.values() for r in c.values()]:
            if scope and rec.get(C_ROWTYPE) != scope:
                continue
            v = rec.get(column)
            if isinstance(v, str) and v not in PLACEHOLDERS:
                by_lower.setdefault(v.lower(), set()).add(v)
        for spellings in by_lower.values():
            if len(spellings) > 1:
                m.findings.append(Finding("warning", "CASE_VARIANT", column, f"Spellings differ only by capitals: {sorted(spellings)}"))


# ---------------------------------------------------------------- version diff

def _flat(m: Mapping) -> dict:
    out = {("Location", k, "Location"): r for k, r in m.locations.items()}
    for acct, contexts in m.accounts.items():
        for ctx, r in contexts.items():
            out[("Account", acct, ctx)] = r
    return out


def diff_versions(old: str, new: str, path: str | Path | None = None) -> list[dict]:
    a, b = _flat(load_mapping(path, old)), _flat(load_mapping(path, new))
    diffs = []
    for k in sorted(set(a) | set(b)):
        label = f"{k[0]} {k[1]} {k[2]}"
        if k not in a:
            diffs.append(dict(key=label, field="(row)", old="–", new="added"))
        elif k not in b:
            diffs.append(dict(key=label, field="(row)", old="present", new="removed"))
        else:
            for column in a[k]:
                if column in (C_NOTE, "Source"):
                    continue
                if a[k].get(column) != b[k].get(column):
                    diffs.append(dict(key=label, field=column, old=a[k].get(column), new=b[k].get(column)))
    return diffs


# ---------------------------------------------------------------- Changes sheet (plan: "the script fills the Changes sheet and protects v4")

CHANGED_BY = "GL pipeline"


def _changes_rows(ws):
    header_row = next((r[0].row for r in ws.iter_rows() if r[0].value == "Version" and r[1].value == "Date"), None)
    if header_row is None:
        raise ValueError("Changes sheet: no header row starting 'Version', 'Date'.")
    rows = [list(r) for r in ws.iter_rows(min_row=header_row + 1, values_only=True) if any(v is not None for v in r)]
    last = max([header_row] + [c.row for c in ws["A"] if c.value is not None])
    return header_row, rows, last


def fill_changes_sheet(path, version: str) -> tuple[object | None, str]:
    """On the first run with a newly approved version: compare it with the version before it, add one row per
    difference to the workbook's Changes sheet, and protect the previous Master sheet.
    Returns (workbook to save, or None if nothing to do, message)."""
    from datetime import date, datetime
    wb = openpyxl.load_workbook(path)
    ws = wb["Changes"]
    _, existing, last = _changes_rows(ws)
    if any(r[0] == version and r[8] == CHANGED_BY for r in existing if len(r) > 8):
        return None, f"Changes sheet already holds {version}"
    _, version_rows = read_versions(wb)
    order = [r["Version"] for r in version_rows]
    if version not in order or order.index(version) == 0:
        return None, f"{version} has no earlier version to compare with"
    prev_row = version_rows[order.index(version) - 1]
    cur_row = version_rows[order.index(version)]
    prev, prev_sheet, cur_sheet = prev_row["Version"], version_sheet(prev_row), version_sheet(cur_row)
    reason = cur_row.get("Reason / summary of changes") or f"{version} approved"
    today = datetime.combine(date.today(), datetime.min.time())

    new_rows, protected = [], ""
    if prev_sheet not in wb.sheetnames:
        new_rows.append([version, today, cur_sheet, "All", "–", "–", "–",
                         f"Not compared: {prev}'s sheet ({prev_sheet}) is not in this workbook.", CHANGED_BY])
    else:
        logged = {(r[0], str(r[3]), str(r[4]), str(r[6])) for r in existing if len(r) > 6}
        for d in diff_versions(prev, version, path):
            rtype, key, ctx = d["key"].split(" ", 2)
            field = d["field"] if rtype == "Location" or ctx == "Account" else f"{ctx}: {d['field']}"
            if (version, key, field, str(d["new"])) in logged:
                continue                      # Glenn already logged this one by hand
            new_rows.append([version, today, cur_sheet, key, field, d["old"], d["new"], reason, CHANGED_BY])
        if not new_rows:
            new_rows.append([version, today, cur_sheet, "All", "–", "–", "–",
                             f"No differences from {prev} beyond those already logged.", CHANGED_BY])
        wb[prev_sheet].protection.sheet = True
        protected = f"; {prev_sheet} protected"
    for i, row in enumerate(new_rows, start=last + 1):
        for j, value in enumerate(row, start=1):
            ws.cell(i, j).value = value
    return wb, f"{len(new_rows)} row(s) added to the Changes sheet for {version}{protected}"
