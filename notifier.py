"""Sends the results Excel by email (Gmail). Settings come from Streamlit secrets:
    EMAIL_FROM          the Gmail address that sends
    EMAIL_APP_PASSWORD  a Google "app password" for it (not the normal password)
    EMAIL_TO            who gets the results, until the list is changed on the
                        app's Settings page; separate addresses with commas
"""
import os
import re
import smtplib
from email.message import EmailMessage

XLSX = ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# engine.py replaces this. It returns the list from the Settings page, or None
# if that list was never changed.
saved_recipients = lambda: None  # noqa: E731


def _settings():
    get = lambda k: os.environ.get(k, "").strip()  # noqa: E731
    to = [a.strip() for a in re.split(r"[,;]", get("EMAIL_TO")) if a.strip()]
    saved = saved_recipients()
    if saved is not None:
        to = list(saved)
    return get("EMAIL_FROM"), get("EMAIL_APP_PASSWORD").replace(" ", ""), to


def is_configured():
    return all(_settings())


def sender_ready():
    sender, password, _ = _settings()
    return bool(sender and password)


def recipients():
    return _settings()[2]


def explain(e):
    if isinstance(e, smtplib.SMTPAuthenticationError):
        return ("Gmail refused the sign-in. Check EMAIL_FROM and "
                "EMAIL_APP_PASSWORD in the app's secrets.")
    if isinstance(e, smtplib.SMTPRecipientsRefused):
        return "Gmail refused an address on the email list. Check it in Settings."
    return f"The email could not be sent ({e.__class__.__name__})."


def _send(subject, body, attachment=None, file_name=""):
    sender, password, to = _settings()
    m = EmailMessage()
    m["Subject"] = re.sub(r"[\r\n]+", " ", subject)
    m["From"], m["To"] = sender, ", ".join(to)
    m.set_content(body)
    if attachment:
        m.add_attachment(attachment, maintype=XLSX[0], subtype=XLSX[1],
                         filename=file_name)
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as s:
        s.login(sender, password)
        s.send_message(m)


def send_test():
    _send("Coastal company finder: test email",
          "Email is set up correctly. Results will be sent to this address.")


def send_results(kind, job, excel, districts=()):
    """kind: "Finished", "Paused" or "Backup"."""
    base = re.sub(r"[\r\n]+", " ", os.path.splitext(job["file_name"])[0])
    left = len(job["pending"])
    lines = [f"File: {base}",
             f"Checked: {job['checked']:,} of {job['to_check']:,}",
             f"Coastal companies found: {len(job['coastal']):,}",
             f"Needs a manual check (no address): {len(job['review']):,}", ""]
    if districts:
        lines += ["District sheets in the Excel:"]
        lines += [f"  {name}: {len(rows):,}" for name, rows in districts] + [""]
    again = "upload the attached Excel in the app"
    if kind == "Finished":
        lines.append("All companies are checked. The final Excel is attached.")
    elif kind == "Paused":
        lines += [f"Reason: {job['stopped']}",
                  f"{left:,} companies are left. To continue, open the app and "
                  f"press Resume. If your file is no longer there, {again}."]
    else:
        lines.append("This is a backup. The run is still going, so there is "
                     f"nothing to do. If the app ever loses its progress, {again} "
                     "to continue from here.")
    lines += ["", "Companies only. LLPs are not checked."]
    _send(f"Coastal company finder: {kind} - {job['checked']:,} of "
          f"{job['to_check']:,} checked, {len(job['coastal']):,} coastal ({base})",
          "\n".join(lines), excel, base + "_Coastal_Karnataka.xlsx")
