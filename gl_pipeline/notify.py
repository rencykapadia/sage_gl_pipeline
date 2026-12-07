"""Send the GL pipeline run summary email (plan step 9).

One email after every run, with:
  * the date, Pull ID, run time, overall status and mapping version
  * the months pulled, rows published and what moved since the previous pull
  * every item that needs attention (unmapped items, failed checks), with its reason
  * this run's Exceptions.xlsx as the attachment

Email settings come from config.py: EMAIL_FROM, recipients, and the Mail-Service-Password secret.
A failed email never fails the run.
"""
from __future__ import annotations

import logging
import smtplib
from email.message import EmailMessage

import config

log = logging.getLogger("gl_extractor")

XLSX = ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# =========================
# EMAIL CONTENT
# =========================
def build_subject(s: dict) -> str:
    to_review = len(s.get("unmapped", [])) + len([c for c in s.get("checks", []) if c["level"] == "error"])
    suffix = f" ({to_review} item(s) to review)" if to_review else ""
    return f"GL Pipeline - {s['date']} - {s['status']}{suffix}"


def _amount(value) -> str:
    return f"{float(value):,.2f}" if value is not None else ""


def build_body(s: dict, attachment: str | None) -> str:
    lines = ["Hi all,", "", f"Please find the GL pipeline run summary for {s['date']}.", "",
             f"Date            : {s['date']}",
             f"Run time        : {s['run_time']}",
             f"Pull ID         : {s.get('pull_id') or '-'}",
             f"Status          : {s['status']}",
             f"Months pulled   : {s['months']}",
             f"Mapping version : {s.get('version') or '-'}",
             f"Rows published  : {s['rows']:,}" if s.get("rows") is not None else "Rows published  : none"]

    if s.get("error"):
        lines += ["", f"The run stopped: {s['error']}",
                  "Nothing new was published; the last good GL_Mapped.csv stays in place."]

    moved = s.get("moved")
    if moved is not None:
        lines += ["", f"Moved since the previous pull: {len(moved) or 'none'}"]
        lines += [f"  - {m['month']} | {m['status']} | net change {_amount(m['net'])}" for m in moved]

    shown = 0
    errors = [c for c in s.get("checks", []) if c["level"] == "error"]
    if errors:
        lines += ["", f"FAILED CHECKS (stopped the run): {len(errors)}"]
        for c in errors[:config.MAX_ITEMS_IN_BODY]:
            lines.append(f"  - {c['check']}{' | ' + c['month'] if c['month'] else ''}")
            lines.append(f"      {c['detail']}")
            shown += 1

    unmapped = s.get("unmapped", [])
    if unmapped:
        lines += ["", f"UNMAPPED (published as **MISSING**): {len(unmapped)}"]
        for e in unmapped:
            if shown >= config.MAX_ITEMS_IN_BODY:
                break
            lines.append(f"  - {e['location']} {e['location_name']} | {e['account']}")
            lines.append(f"      {e['reason']} | {e['rows']} row(s), {_amount(e['net'])} | {e['months']}")
            shown += 1

    warnings = [c for c in s.get("checks", []) if c["level"] == "warning"]
    if warnings:
        lines += ["", f"Warnings: {len(warnings)} (listed on the Failed checks sheet of the attachment)"]

    total = len(errors) + len(unmapped)
    if total > shown:
        lines += ["", f"... and {total - shown} more. See the attached Exceptions.xlsx."]
    if s["status"] == "OK" and not unmapped and not warnings:
        lines += ["", "Every GL row was mapped and tied out to the Sage pull."]
    if attachment:
        lines += ["", f"Attached: {attachment}"]
    lines += ["", "Thanks"]
    return "\n".join(lines)


# =========================
# SEND
# =========================
def send_summary(summary: dict, attachments: list[tuple[str, bytes]] | None = None) -> bool:
    """summary: the run's facts (see pipeline.run). attachments: [(file name, content)]."""
    attachments = [a for a in (attachments or []) if a[1]]
    subject = build_subject(summary)
    body = build_body(summary, ", ".join(n for n, _ in attachments) or None)
    log.info("Summary email: %s", subject)
    try:
        if not (config.EMAIL_FROM and config.recipients):
            raise ValueError("Missing email settings in config.py (EMAIL_FROM or recipients)")
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = config.EMAIL_FROM
        msg["To"] = ", ".join(config.recipients)
        msg.set_content(body)
        for name, content in attachments:
            msg.add_attachment(content, maintype=XLSX[0], subtype=XLSX[1], filename=name)
            log.info("Attached %s", name)
        log.info("Sending email to %d recipient(s)...", len(config.recipients))
        with smtplib.SMTP(config.SMTP_HOST, config.SMTP_PORT, timeout=60) as smtp:
            smtp.starttls()
            smtp.login(config.EMAIL_FROM, config.get_mail_service_password())
            smtp.send_message(msg)
        log.info("Email sent successfully")
        return True
    except Exception:
        log.warning("The summary email could not be sent. Its text:\n%s", body, exc_info=True)
        return False
