"""
GL Data Pipeline - one command, three modes (plan: "The new script").

    python pipeline.py run                     pull the open months, map, check, publish
    python pipeline.py run --months Oct26      pull one month on demand
    python pipeline.py run --from-dir <folder> use existing Jan26.csv ... files instead of calling Sage
    python pipeline.py check-only [--version v3]
    python pipeline.py rebuild --month Oct26 --pull-id 2026-12-07T1812 --version v2

Exit codes: 0 ok, 1 unexpected error, 2 mapping failed checks, 3 result check failed,
4 pull failed, 5 mapping version not approved. On any non-zero code nothing new is published.
"""
from __future__ import annotations

import argparse
import getpass
import logging
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl

import config
import mapper
import publish
import rawio
import sage
from mapping import load_mapping, read_versions, diff_versions, fill_changes_sheet
from notify import send_summary
from storage import get_storage

OK, UNEXPECTED, MAPPING_FAILED, RESULT_FAILED, PULL_FAILED, NOT_APPROVED = 0, 1, 2, 3, 4, 5

GL_MAPPED = config.MAPPED_OUTPUT_FILE.name
EXCEPTIONS = config.EXCEPTIONS_OUTPUT_FILE.name
CHANGES = config.CHANGES_OUTPUT_FILE.name
RUN_LOG = config.RUN_LOG_FILE.name

log = logging.getLogger("gl_extractor")


def _label(ym) -> str:
    return f"{ym[0]}-{ym[1]:02d}"


def _months_text(months) -> str:
    names = [rawio.month_file_name(*m)[:-4] for m in months]
    return names[0] if len(names) == 1 else f"{names[0]}-{names[-1]}" if len(names) > 2 else ",".join(names)


def _attach(store) -> list[tuple[str, bytes]]:
    """This run's exceptions report, for the email."""
    return [(EXCEPTIONS, store.read_bytes(EXCEPTIONS))]


def _stage_from_dir(source: Path, months, now: datetime) -> tuple[str, Path]:
    """Treat existing monthly CSVs as a pull (to test against today's files without calling Sage)."""
    pull_id = now.strftime(config.PULL_ID_FORMAT)
    final = config.RAW_OUTPUT_DIR / pull_id
    if final.exists():
        raise sage.ExtractionError(f"A pull named {pull_id} already exists.")
    staging = config.STAGING_DIR / pull_id
    shutil.rmtree(staging, ignore_errors=True)
    staging.mkdir(parents=True)
    try:
        for ym in months:
            src = source / rawio.month_file_name(*ym)
            if not src.exists():
                raise sage.ExtractionError(f"{src} not found")
            shutil.copy(src, staging / src.name)
        final.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(staging), str(final))
    except Exception:
        shutil.rmtree(staging, ignore_errors=True)
        raise
    return pull_id, final


# ---------------------------------------------------------------- run

def local_now() -> datetime:
    """Current time in config.REPORT_TIMEZONE (the container runs in UTC)."""
    return datetime.now(ZoneInfo(config.REPORT_TIMEZONE)).replace(tzinfo=None)


def run(months=None, from_dir: Path | None = None, allow_draft=False, version=None,
        now: datetime | None = None) -> int:
    store = get_storage()
    started = now or local_now()
    months = months or sage.open_months(started.date())
    who = os.environ.get("GL_RUN_BY") or getpass.getuser()
    summary = {"date": started.strftime("%Y-%m-%d"), "run_time": started.strftime("%Y-%m-%d %H:%M"),
               "months": _months_text(months), "pull_id": "", "version": "", "rows": None,
               "moved": None, "unmapped": [], "checks": [], "status": "", "error": ""}

    def finish(code, status, error="", attach=False):
        summary.update(status=status, error=error)
        result = "OK" if code == OK else f"{status.capitalize()}: {error}"
        publish.append_runlog(store, RUN_LOG, started, who, summary["months"], summary["pull_id"],
                              summary["version"], result)
        send_summary(summary, _attach(store) if attach else None)
        (log.info if code == OK else log.error)("Run finished: %s", result)
        return code

    # 1-2. sign in and pull (all or nothing)
    try:
        if from_dir:
            pull_id, folder = _stage_from_dir(Path(from_dir), months, started)
        else:
            pull_id, folder = sage.extract(months, log, now=started)
    except Exception as exc:
        return finish(PULL_FAILED, "PULL FAILED", f"{type(exc).__name__}: {exc}")
    summary["pull_id"] = pull_id
    raw = {ym: rawio.read_raw(folder / rawio.month_file_name(*ym)) for ym in months}

    # 4-5. load and check the mapping
    try:
        with store.mapping_workbook() as path:
            m = load_mapping(path, version)
    except Exception as exc:
        return finish(MAPPING_FAILED, "MAPPING UNREADABLE", str(exc))
    summary["version"] = m.version
    log.info("Mapping %s (%s, %s): %s errors, %s warnings.", m.version, m.sheet, m.status, len(m.errors), len(m.warnings))
    if m.status not in config.PUBLISHABLE_STATUSES and not allow_draft:
        return finish(NOT_APPROVED, "NOT APPROVED",
                      f"mapping {m.version} has status '{m.status}'; approve it on the Version sheet first")
    if m.errors:
        publish.write_exceptions(store, EXCEPTIONS, [], [], m.findings)
        summary["checks"] = [dict(level=f.level, check=f.code, month="", detail=f"{f.key}: {f.message}")
                             for f in m.findings]
        return finish(MAPPING_FAILED, "MAPPING CHECK FAILED",
                      f"{len(m.errors)} problem(s) in {m.sheet}", attach=True)

    # 6. map every month held, each from its newest pull
    mapped = {}
    for ym, (pid, f) in sorted(rawio.latest_by_month().items()):
        mapped[ym] = mapper.map_rows(raw[ym] if ym in raw else rawio.read_raw(f), ym, m, pid)

    # 3. compare each pulled month with its previous pull
    comparisons = []
    for ym in months:
        prev = rawio.previous_pull(ym, pull_id)
        old = mapper.month_stats(mapper.map_rows(rawio.read_raw(prev[1]), ym, m, prev[0])) if prev else None
        new = mapper.month_stats(mapped[ym])
        status, deltas = mapper.compare(new, old)
        comparisons.append(dict(month=_label(ym), new=new, old=old, status=status, deltas=deltas))

    # 7. check the result
    checks = mapper.result_checks(raw, {ym: mapped[ym] for ym in months})
    excs = mapper.exceptions(mapped)
    publish.write_exceptions(store, EXCEPTIONS, excs, checks, m.findings)
    summary["unmapped"] = excs
    summary["checks"] = checks + [dict(level=f.level, check=f.code, month="", detail=f"{f.key}: {f.message}")
                                  for f in m.warnings]
    hard = [c for c in checks if c["level"] == "error"]
    if hard:
        return finish(RESULT_FAILED, "RESULT CHECK FAILED", f"{len(hard)} failed check(s)", attach=True)
    log.info("Tie-out: every month and location equals the raw pull to the cent.")

    # 8. publish
    summary["rows"] = publish.write_gl_mapped(store, GL_MAPPED, mapped)
    publish.write_changes(store, CHANGES, comparisons)
    summary["moved"] = [dict(month=c["month"], status=c["status"], net=c["deltas"].get("net"))
                        for c in comparisons if c["status"] in ("CHANGED", "Minor change")]
    log.info("Published %s (%s rows).", store.location(GL_MAPPED), f"{summary['rows']:,}")
    pruned = rawio.prune(started)
    if pruned:
        log.info("Deleted %s pull(s) older than %s months.", len(pruned), config.RAW_RETENTION_MONTHS)

    # first run with a newly approved version: fill the mapping workbook's Changes sheet
    try:
        with store.mapping_workbook() as path:
            wb, message = fill_changes_sheet(path, m.version)
        if wb is not None:
            store.save_mapping_workbook(wb)
        log.info("%s.", message)
    except PermissionError:
        log.warning("Mapping workbook is open or locked; its Changes sheet will be filled on the next run.")
    except Exception:
        log.warning("Could not fill the Changes sheet; will try again on the next run.", exc_info=True)

    # 9. summary email
    return finish(OK, "OK", attach=True)


# ---------------------------------------------------------------- check-only

def check_only(version: str | None = None) -> tuple[int, str]:
    """Validate a draft mapping and list what would change in the outputs. Publishes and saves nothing."""
    store = get_storage()
    with store.mapping_workbook() as path:
        wb = openpyxl.load_workbook(path, read_only=True)
        current, version_rows = read_versions(wb)
        wb.close()
        if version is None:
            drafts = [r["Version"] for r in version_rows if r.get("Status") == "Draft"]
            version = drafts[-1] if drafts else current
        m = load_mapping(path, version)
        lines = [f"Check-only: mapping {m.version} ({m.sheet}, status {m.status}). Live version: {current}.",
                 f"Errors: {len(m.errors)}. Warnings: {len(m.warnings)}.", ""]
        groups = {}
        for f in m.findings:
            groups.setdefault((f.level, f.code), []).append(f)
        for (level, code), items in sorted(groups.items()):
            lines.append(f"{level.upper()} {code}: {len(items)}")
            lines += [f"    {f.key}: {f.message}" for f in items[:15]]
            if len(items) > 15:
                lines.append(f"    ... and {len(items) - 15} more")

        live = None
        if version != current:
            try:
                live = load_mapping(path, current)
                if any(f.code == "VERSION_SHEET_MISSING" for f in live.errors):
                    raise ValueError(f"{current}'s sheet is not in this workbook")
                diffs = diff_versions(current, version, path)
                lines += ["", f"Changes against {current}: {len(diffs)}"]
                lines += [f"    {d['key']}: {d['field']}  {d['old']} -> {d['new']}" for d in diffs[:100]]
                if len(diffs) > 100:
                    lines.append(f"    ... and {len(diffs) - 100} more")
            except Exception as exc:
                live = None
                lines += ["", f"Could not compare with {current}: {exc}"]

    held = rawio.latest_by_month()
    if held:
        missing = changed = 0
        compare_cols = [c for c in mapper.MAPPED_COLUMNS if c not in ("Pull ID", "Mapping version")]
        for ym, (pid, f) in sorted(held.items()):
            rows = rawio.read_raw(f)
            new = mapper.map_rows(rows, ym, m, pid)
            missing += sum(r["_status"] == "MISSING" for r in new)
            if live and not live.errors:
                old = mapper.map_rows(rows, ym, live, pid)
                changed += sum(any(a[k] != b[k] for k in compare_cols) for a, b in zip(old, new))
        lines += ["", f"On the {len(held)} month(s) held: {missing} row(s) would be unmapped"
                  + (f"; {changed} row(s) would map differently from {current}." if live and not live.errors else ".")]
    else:
        lines += ["", "No pulls held yet, so the effect on the outputs cannot be shown."]
    return (MAPPING_FAILED if m.errors else OK), "\n".join(lines)


# ---------------------------------------------------------------- rebuild

def rebuild(month: str, pull_id: str, version: str) -> int:
    """Reproduce one past month from a named pull and mapping version. Written next to the live files
    under its own name; GL_Mapped.csv is not touched."""
    store = get_storage()
    ym = rawio.parse_month(month)
    f = config.RAW_OUTPUT_DIR / pull_id / rawio.month_file_name(*ym)
    if not f.exists():
        raise FileNotFoundError(f)
    with store.mapping_workbook() as path:
        m = load_mapping(path, version)
    mapped = {ym: mapper.map_rows(rawio.read_raw(f), ym, m, pull_id)}
    name = f"GL_Mapped_{rawio.month_file_name(*ym)[:-4]}_{pull_id}_{version}.csv"
    count = publish.write_gl_mapped(store, name, mapped)
    log.info("Rebuilt %s from pull %s with mapping %s: %s (%s rows, %s unmapped).",
             month, pull_id, version, store.location(name), count, len(mapper.exceptions(mapped)))
    return OK


# ---------------------------------------------------------------- command line

def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="GL Data Pipeline")
    sub = p.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("run", help="pull, map, check, publish")
    r.add_argument("--months", help="e.g. Oct26 or Oct26,Nov26 (default: open months)")
    r.add_argument("--from-dir", help="folder of existing Jan26.csv ... files to use instead of Sage")
    r.add_argument("--allow-draft", action="store_true", help="test run with a Draft mapping")
    r.add_argument("--version", help="mapping version to use instead of the Version sheet's current one")
    c = sub.add_parser("check-only", help="validate a draft mapping; publish nothing")
    c.add_argument("--version")
    b = sub.add_parser("rebuild", help="reproduce a past month")
    b.add_argument("--month", required=True)
    b.add_argument("--pull-id", required=True)
    b.add_argument("--version", required=True)
    a = p.parse_args(argv)

    sage.setup_logging()
    try:
        if a.cmd == "run":
            months = [rawio.parse_month(s) for s in a.months.split(",") if s.strip()] if a.months else None
            return run(months, Path(a.from_dir) if a.from_dir else None, a.allow_draft, a.version)
        if a.cmd == "check-only":
            code, text = check_only(a.version)
            print(text)
            return code
        if a.cmd == "rebuild":
            return rebuild(a.month, a.pull_id, a.version)
    except Exception:
        log.critical("Pipeline stopped with an unexpected error.", exc_info=True)
        return UNEXPECTED
    return OK


if __name__ == "__main__":
    sys.exit(main())
