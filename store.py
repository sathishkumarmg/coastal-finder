"""Keeps every checked company in a Google Sheet, so none is paid for twice.
Talks to google_sheet_script.js, which runs inside the sheet. Secrets:
    SHEET_URL   the web app address (https://script.google.com/macros/s/.../exec)
    SHEET_KEY   the key printed by the script's "setup"
"""
import os

import requests

BATCH = 400
OLD_SCRIPT = ("The script in the Google Sheet is an older version. Paste the new "
              "google_sheet_script.js and deploy a new version.")


class SheetError(Exception):
    """The message is written for the person using the app."""


def _settings():
    return (os.environ.get("SHEET_URL", "").strip(),
            os.environ.get("SHEET_KEY", "").strip())


def is_configured():
    return all(_settings())


def _call(action, **data):
    url, key = _settings()
    # The key must only ever go to Google
    if not (url.startswith("https://script.google.com/") and url.endswith("/exec")):
        raise SheetError("SHEET_URL is not right. It should start with "
                         "https://script.google.com/ and end with /exec.")
    try:
        r = requests.post(url, json={"key": key, "action": action, **data},
                          timeout=90)
    except requests.RequestException as e:
        raise SheetError("Google Sheets did not answer "
                         f"({e.__class__.__name__}).") from None
    try:
        j = r.json()
    except ValueError:
        raise SheetError(
            "Google did not accept the request. In Apps Script, check that the "
            'web app is deployed with "Execute as: Me" and "Who has access: '
            f'Anyone" (HTTP {r.status_code}).') from None
    if not isinstance(j, dict) or not j.get("ok"):
        err = str(j.get("error", "")) if isinstance(j, dict) else ""
        if err == "wrong key":
            raise SheetError("The sheet refused the key. Check SHEET_KEY in the "
                             "app's secrets.")
        if err == "unknown action":
            raise SheetError(OLD_SCRIPT)
        raise SheetError(f"The Google Sheet reported a problem: {err[:150]}")
    return j


def load():
    """Everything in the sheet: "rows" ([CIN, address, lookup URL, email, website,
    name, registration date, bookmarked] for each company), "coastal" (full rows), "files", "settings" and "url"."""
    j = _call("load")
    if "coastal" not in j:
        raise SheetError(OLD_SCRIPT)
    return j


def save_bookmarks(marks):
    """marks is {CIN: "Yes" or ""}. Returns the CINs the sheet has saved."""
    return _call("bookmarks", marks=marks).get("saved") or []


def save_settings(settings):
    _call("settings", settings=settings)


def save_file(row):
    """Record how far one file has got. Returns all rows of the Files tab."""
    return _call("file", row=row).get("files") or []


def save(rows):
    """Add rows to the sheet. Companies already there are skipped by the sheet."""
    return sum(int(_call("save", rows=rows[i:i + BATCH]).get("added") or 0)
               for i in range(0, len(rows), BATCH))
