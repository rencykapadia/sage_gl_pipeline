"""Join raw GL rows to the Master, check the result, compare with the previous pull, list exceptions."""
from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal

import config
from mapping import (Mapping, STATUS_USE, MISSING, C_STATUS, C_STATE, C_TYPE, C_PROJ, C_FTAB, C_PROD,
                     C_CLASS, C_LINE, LOCATION_NEEDS, ACCOUNT_NEEDS, is_blank, value_or_empty)

# GL_Mapped columns after the six GL columns, exactly as the plan's data contract lists them.
MAPPED_COLUMNS = [
    "Month", "State", "Type", "Context", "Model store", "Forecast tab", "Production rollup",
    "Account class", "Retail line", "Grow line", "Production class", "Pull ID", "Mapping version",
]
FLAG = "**MISSING**"          # the marker the Projection Master already uses


def _gap(m: Mapping, rtype, key, ctx, record, columns) -> str | None:
    for c in columns:
        if is_blank(record.get(c)) or (rtype, key, ctx, c) in m.amber:
            return f"{rtype} {key} {ctx}: {c} not settled"
    return None


def _field(m: Mapping, rtype, key, ctx, record, column) -> str:
    """A Master cell for GL_Mapped: NA -> empty; red or unsettled amber -> **MISSING**."""
    value = (record or {}).get(column)
    if value == MISSING or (rtype, key, ctx, column) in m.amber:
        return FLAG
    return value_or_empty(value)


def map_rows(rows: list[dict], ym: tuple[int, int], m: Mapping, pull_id: str) -> list[dict]:
    """Add the mapping to each raw row. Nothing is dropped: rows the Master does not cover are published
    with **MISSING** in the fields that could not be filled, and listed in Exceptions."""
    month = date(ym[0], ym[1], 1).isoformat()
    out = []
    for r in rows:
        reasons = []
        code, acct = r["location"], r["acct_no"]
        loc = m.locations.get(code)
        contexts = m.accounts.get(acct) if acct else None
        base = (contexts or {}).get("Account")

        loc_use = STATUS_USE.get(loc.get(C_STATUS)) if loc else None
        if loc is None:
            reasons.append("location not in Master")
        elif loc_use == "undecided":
            reasons.append(f"location {loc.get(C_STATUS)}")
        elif loc_use == "not_in_gl":
            reasons.append("location marked not in GL but has GL activity")
        elif loc_use == "use":
            gap = _gap(m, "Location", code, "Location", loc, LOCATION_NEEDS["*"] + LOCATION_NEEDS.get(loc.get(C_TYPE), []))
            if gap:
                reasons.append(gap)
        loc_ok = loc_use in ("use", "exclude")
        context = config.CONTEXT_BY_LOCATION_TYPE.get(loc.get(C_TYPE)) if loc and loc_ok else None

        acct_use = STATUS_USE.get(base.get(C_STATUS)) if base else None
        if base is None:
            reasons.append("account not in Master")
        elif acct_use == "undecided" and loc_use != "exclude":
            reasons.append(f"account {base.get(C_STATUS)}")
        elif acct_use == "use" and loc_use == "use" and context:
            for ctx in (context, "Expense Tracker"):
                gap = _gap(m, "Account", acct, ctx, contexts.get(ctx, {}), ACCOUNT_NEEDS[ctx])
                if gap:
                    reasons.append(gap)
        acct_ok = acct_use in ("use", "exclude") or (acct_use == "undecided" and loc_use == "exclude")

        if reasons and not (loc_use == "exclude" and base is not None):
            status = "MISSING"
        elif loc_use == "exclude" or acct_use == "exclude":
            status = "Excluded"
        else:
            status = "Mapped"

        lf = lambda col: _field(m, "Location", code, "Location", loc, col) if loc_ok else FLAG
        af = lambda ctx, col: _field(m, "Account", acct, ctx, (contexts or {}).get(ctx), col) if acct_ok else FLAG
        d = dict(r)
        d.update({
            "Month": month,
            "State": value_or_empty((loc or {}).get(C_STATE)),
            "Type": value_or_empty((loc or {}).get(C_TYPE)),
            "Context": context or "",
            "Model store": lf(C_PROJ),
            "Forecast tab": lf(C_FTAB),
            "Production rollup": lf(C_PROD),
            "Account class": value_or_empty((base or {}).get(C_TYPE)) or FLAG,
            "Retail line": af("Retail", C_LINE),
            "Grow line": af("Grow", C_LINE),
            "Production class": af("Expense Tracker", C_CLASS),
            "Pull ID": pull_id,
            "Mapping version": m.version,
            "_status": status,
            "_reason": "; ".join(reasons),
        })
        out.append(d)
    return out


# ---------------------------------------------------------------- compare with the previous pull

def month_stats(mapped: list[dict]) -> dict:
    s = defaultdict(Decimal)
    for r in mapped:
        s["net"] += r["period"]
        key = {"Revenue": "revenue", "COGS": "cogs", "Opex": "opex"}.get(r["Account class"])
        if key:
            s[key] += r["period"]
    s["rows"] = Decimal(len(mapped))
    return {k: s[k] for k in ("rows", "revenue", "cogs", "opex", "net")}


def compare(new: dict, old: dict | None) -> tuple[str, dict]:
    if old is None:
        return "NEW", {}
    deltas = {k: new[k] - old[k] for k in new}
    if any(abs(deltas[k]) > Decimal(str(config.CHANGE_THRESHOLD)) for k in ("revenue", "cogs", "opex", "net")):
        return "CHANGED", deltas
    if any(deltas[k] != 0 for k in deltas):
        return "Minor change", deltas
    return "Unchanged", deltas


# ---------------------------------------------------------------- result checks

def result_checks(raw_by_month: dict, mapped_by_month: dict) -> list[dict]:
    """Failed checks for the pulled months. level 'error' stops publishing."""
    fails = []
    for ym, raw in raw_by_month.items():
        label = f"{ym[0]}-{ym[1]:02d}"
        mapped = mapped_by_month[ym]
        if not raw:
            fails.append(dict(level="error", check="EMPTY_MONTH", month=label, detail="Sage returned no rows"))
            continue
        a, b = defaultdict(Decimal), defaultdict(Decimal)
        for r in raw:
            a[r["location"]] += r["period"]
        for r in mapped:
            b[r["location"]] += r["period"]
        for loc in sorted(set(a) | set(b)):
            if a[loc] != b[loc]:
                fails.append(dict(level="error", check="TIE_OUT", month=label, detail=f"{loc}: raw {a[loc]} vs mapped {b[loc]}"))
        if len(raw) != len(mapped):
            fails.append(dict(level="error", check="ROW_COUNT", month=label, detail=f"raw {len(raw)} rows, mapped {len(mapped)}"))
        # a store mapped and active in the GL that month should have revenue
        rev, active = defaultdict(Decimal), set()
        for r in mapped:
            if r["Type"] == "Retail" and r["_status"] == "Mapped":
                active.add((r["location"], r["location_name"]))
                if r["Account class"] == "Revenue":
                    rev[r["location"]] += r["period"]
        for code, name in sorted(active):
            if rev[code] == 0:
                fails.append(dict(level="warning", check="ZERO_REVENUE", month=label,
                                  detail=f"{code} {name} has GL activity but no revenue"))
    return fails


def exceptions(mapped_by_month: dict) -> list[dict]:
    """Unmapped rows (published with **MISSING**), grouped by location + account + reason, with months, rows and amounts."""
    groups = {}
    for ym, rows in mapped_by_month.items():
        for r in rows:
            if r["_status"] != "MISSING":
                continue
            k = (r["location"], r["acct_no"] or r["account"], r["_reason"])
            g = groups.setdefault(k, dict(location=r["location"], location_name=r["location_name"],
                                         account=r["account"], reason=r["_reason"], months=set(),
                                         rows=0, net=Decimal(0)))
            g["months"].add(f"{ym[0]}-{ym[1]:02d}")
            g["rows"] += 1
            g["net"] += r["period"]
    out = sorted(groups.values(), key=lambda g: (g["reason"], g["location"], g["account"]))
    for g in out:
        g["months"] = ", ".join(sorted(g["months"]))
    return out
