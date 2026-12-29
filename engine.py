"""Processing, saved progress and Excel output for the portal (no UI code here)."""
import hashlib
import io
import json
import os
import random
import re
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import datetime, timedelta, timezone

import pandas as pd

import coastal_companies as cc
import groups
import notifier
import store
from openpyxl.styles import Alignment, Font, PatternFill
from industry import CHOICES, COLOURS, DEFAULT_HIGHLIGHT, industry, rank
from coastal_companies import CIN_RE, LLPIN_RE, classify, find_col, load_rows

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
os.makedirs(DATA_DIR, exist_ok=True)
CACHE_PATH = os.path.join(DATA_DIR, "lookup_cache.json")
JOB_PATH = os.path.join(DATA_DIR, "current_job.json")
LIMIT_PATH = os.path.join(DATA_DIR, "limit.json")
STATUS_PATH = os.path.join(DATA_DIR, "run_status.json")
SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
COASTAL_PATH = os.path.join(DATA_DIR, "coastal.json")
MARKS_PATH = os.path.join(DATA_DIR, "bookmarks_unsent.json")
SHEET_INFO_PATH = os.path.join(DATA_DIR, "sheet.json")
SHEET_EVERY = 50        # save to the Google Sheet after this many companies
BACKUP_EVERY = 250      # email a backup after this many companies
IST = timezone(timedelta(hours=5, minutes=30))

ADDED_COLS = ["Registered Address", "PIN Code", "District", "Industry",
              "Company Email", "Company Website", "Lookup URL", "Lookup Status"]
OPTIONAL_COLS = ["Industry", "Company Email", "Company Website"]
SUM_TOTAL = "Rows in MCA file"
SUM_KA = "Karnataka rows to check"
SUM_CHECKED = "Checked"
SUM_COASTAL = "Coastal companies found"
SUM_REJECTED = "Not coastal"
SUM_REVIEW = "Needs manual check (no address found)"
SUM_PENDING = "Not checked yet (upload this file to continue)"


# ---------------------------------------------------------------- storage
def _read_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def _write_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f)
    os.replace(tmp, path)


def load_cache():
    return _read_json(CACHE_PATH, {})


def save_cache(cache):
    try:
        _write_json(CACHE_PATH, cache)
    except Exception:
        pass


def _ids(rec):
    """(CIN, name, registration date) from a row, whatever its columns are called."""
    def pick(*words):
        return next((k for k in rec if any(w in str(k).lower() for w in words)), None)
    id_key = pick("cin", "llpin") or next(iter(rec), None)
    name_key, date_key = pick("name"), pick("date")
    return (str(rec.get(id_key) or "").strip().upper(),
            str(rec.get(name_key) or "").strip(),
            str(rec.get(date_key) or "").strip())


def _month(date):
    """"04-05-2026" -> "2026-05"."""
    m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", date)
    if m:
        return f"{m[3]}-{int(m[2]):02d}"
    m = re.match(r"(\d{4})-(\d{2})-\d{2}", date)
    return f"{m[1]}-{m[2]}" if m else ""


def _remember(cache, cid, rec, address, url, file_name, details=None):
    """Keep an address for next time. "row" waits there until the Google Sheet
    has it, so a failed save is simply tried again later."""
    if cache.get(cid, {}).get("status") == "ok":
        return
    _, name, date = _ids(rec)
    district, pin = classify(address)
    coastal = ("Check" if district and "(check)" in district
               else "Yes" if district else "No")
    details = details or {}
    email, website = details.get("email", ""), details.get("website", "")
    cache[cid] = {"address": address, "url": url, "status": "ok",
                  "email": email, "website": website, "row": [
        cid, name, date, district or "", coastal, address, pin, _month(date),
        file_name, url, datetime.now(IST).strftime("%Y-%m-%d"),
        industry(cid), email, website]}
    _add_listed([cache[cid]["row"]])


_coastal_lock = threading.Lock()
_send_lock = threading.Lock()
BOOKMARK = 14           # position of "Bookmarked" in a coastal row


def listed_rows():
    """Every company on the app's list, from all months: those in the districts of
    groups.py, the same as the Excel's district sheets. Each row has the columns of
    the sheet's Companies tab, with the district always filled in."""
    return list(_read_json(COASTAL_PATH, {}).values())


def _add_listed(rows, start_again=False):
    """Put rows on the list. Those outside the districts of groups.py are skipped."""
    with _coastal_lock:
        old = _read_json(COASTAL_PATH, {})
        known = {} if start_again else old
        marks = _read_json(MARKS_PATH, {})
        for r in rows:
            r = (list(r) + [""] * (BOOKMARK + 1))[:BOOKMARK + 1]
            r[3] = groups.district_of(r[5], r[6], r[3])
            if not r[3]:
                continue
            # A bookmark the sheet doesn't have yet wins over what it sent
            r[BOOKMARK] = marks.get(r[0], r[BOOKMARK])
            known[r[0]] = r
        _write_json(COASTAL_PATH, known)


def set_bookmarks(marks):
    """marks is {CIN: True or False}. Shown at once; the sheet gets it in the
    background so nobody has to wait."""
    with _coastal_lock:
        known, unsent = _read_json(COASTAL_PATH, {}), _read_json(MARKS_PATH, {})
        for cin, on in marks.items():
            if cin in known:
                known[cin][BOOKMARK] = unsent[cin] = "Yes" if on else ""
        _write_json(COASTAL_PATH, known)
        _write_json(MARKS_PATH, unsent)
    if store.is_configured():
        threading.Thread(target=_send_quietly, daemon=True).start()


def unsent_bookmarks():
    return len(_read_json(MARKS_PATH, {}))


def send_bookmarks():
    """Send waiting bookmarks. A company the sheet doesn't have yet keeps waiting
    until it is there."""
    with _send_lock:
        sending = _read_json(MARKS_PATH, {})
        if not sending or not store.is_configured():
            return
        saved = store.save_bookmarks(sending)
        with _coastal_lock:
            now = _read_json(MARKS_PATH, {})
            for cin in saved:
                if now.get(cin) == sending[cin]:    # not changed meanwhile
                    now.pop(cin, None)
            _write_json(MARKS_PATH, now)


def _send_quietly():
    try:
        send_bookmarks()
    except Exception:
        pass  # still waiting, so it goes with the next save or sync


def settings():
    """What was chosen on the Settings page. Missing keys mean "never changed"."""
    s = _read_json(SETTINGS_PATH, {})
    return s if isinstance(s, dict) else {}


def save_settings(**changes):
    """Keep the settings here and in the Google Sheet. Raises SheetError if the
    sheet could not be reached; the change is then sent on the next sync."""
    s = {**settings(), **changes, "unsent": True}
    _write_json(SETTINGS_PATH, s)
    if store.is_configured():
        _send_settings()


def _send_settings():
    s = {k: v for k, v in settings().items() if k != "unsent"}
    store.save_settings(s)
    _write_json(SETTINGS_PATH, s)


notifier.saved_recipients = lambda: settings().get("emails")


def highlighted():
    """Industries to show in colour at the top, in the order they were picked."""
    chosen = settings().get("highlight")
    if chosen is None:
        chosen = DEFAULT_HIGHLIGHT
    return [c for c in chosen if c in CHOICES][:len(COLOURS)]


def highlight_first(items, name_of):
    """(items with highlighted industries first, the rank of each). Within a
    group the order stays as it was."""
    chosen = highlighted()
    ranked = [(rank(name_of(x), chosen), x) for x in items]
    ranked.sort(key=lambda p: len(chosen) if p[0] is None else p[0])
    return [x for _, x in ranked], [r for r, _ in ranked]


def paint_rows(ws, ranks):
    """Colour the rows of an Excel sheet; ranks[0] belongs to row 2."""
    for row, r in enumerate(ranks, start=2):
        if r is not None:
            fill = PatternFill("solid", fgColor=COLOURS[r][1])
            for cell in ws[row]:
                cell.fill = fill


def hidden_cols():
    """Optional columns the user has switched off for the Excel."""
    return [c for c in settings().get("hidden", []) if c in OPTIONAL_COLS]


def base_name(file_name):
    """The file's name without the endings added by results files and browsers."""
    name = os.path.splitext(os.path.basename(file_name))[0]
    while True:
        short = re.sub(r"(_Coastal_Karnataka|\s*\(\d+\))$", "", name).strip()
        if short == name or not short:
            return name
        name = short


def file_row(job):
    """One line for the Files tab: how far this file has got."""
    months = {}
    rows = [p[3] for p in job["pending"]]
    for key in ("coastal", "review", "rejected"):
        rows += job.get(key, [])
    for rec in rows:
        m = _month(_ids(rec)[2])
        if m:
            months[m] = months.get(m, 0) + 1
    left = len(job["pending"])
    return [base_name(job["file_name"]),
            max(months, key=months.get) if months else "",
            job["to_check"], job["checked"], len(job["coastal"]),
            len(job["review"]), left, "Not finished" if left else "Complete",
            datetime.now(IST).strftime("%d %b %Y, %I:%M %p")]


def push_file(job):
    files = store.save_file(file_row(job))
    info = sheet_info()
    info["files"] = files
    _write_json(SHEET_INFO_PATH, info)


def sheet_info():
    """{"url", "count", "files", "pid"} from the last time the sheet was read."""
    return _read_json(SHEET_INFO_PATH, {})


def pull_sheet():
    """Bring companies saved in the Google Sheet into the app's memory."""
    _send_quietly()
    sheet = store.load()
    rows, saved = sheet["rows"], sheet.get("settings")
    files, url = sheet.get("files") or [], str(sheet.get("url") or "")
    if settings().get("unsent"):
        try:
            _send_settings()
        except store.SheetError:
            pass  # still marked as unsent, so it is tried again next time
    elif isinstance(saved, dict):
        _write_json(SETTINGS_PATH, saved)
    cache, others = load_cache(), []
    coastal = {r[0] for r in sheet["coastal"]}
    for cid, address, link, *more in rows:
        email, website, name, date, mark = (more + [""] * 5)[:5]
        if name and cid not in coastal:
            others.append([cid, name, date, "", "No", address, classify(address)[1],
                           _month(date), "", link, "", industry(cid), email,
                           website, mark])
        entry = cache.get(cid, {})
        if entry.get("status") == "ok":
            entry.pop("row", None)      # already in the sheet
        else:
            cache[cid] = {"address": address, "url": link, "status": "ok",
                          "email": email, "website": website}
    save_cache(cache)
    # The sheet decides what is listed, plus anything not sent to it yet
    waiting = [e["row"] for e in cache.values() if e.get("row")]
    _add_listed(sheet["coastal"] + others + waiting, start_again=True)
    _write_json(SHEET_INFO_PATH, {"read": time.time(), "url": url, "count": len(rows), "files": files,
                                  "old_script": bool(rows) and len(rows[0]) < 8,
                                  "pid": os.getpid()})
    return len(rows)


def push_sheet(cache):
    """Send companies the sheet doesn't have yet. Returns how many were sent."""
    waiting = [c for c, e in cache.items() if e.get("row")]
    if waiting and store.is_configured():
        store.save([cache[c]["row"] for c in waiting])
        for c in waiting:
            cache[c].pop("row", None)
        _send_quietly()
        return len(waiting)
    return 0


def sync_sheet(job=None):
    """Read the sheet, then send it anything it is missing. Only call this when
    no run is going."""
    if not store.is_configured():
        return 0
    pull_sheet()
    send_bookmarks()
    cache = load_cache()
    sent = push_sheet(cache)
    if sent:
        save_cache(cache)
        info = sheet_info()
        info["count"] = info.get("count", 0) + sent
        _write_json(SHEET_INFO_PATH, info)
    if job and job["checked"]:
        push_file(job)
    return sent


def load_job():
    return _read_json(JOB_PATH, None)


def save_job(job):
    _write_json(JOB_PATH, job)


def file_id(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


# ---------------------------------------------------------------- daily limit
def next_reset(now=None):
    """When the API's free daily allowance is expected to be available again.
    LIMIT_RESET = "midnight" (default, Indian time) or "24h" (24 hours after
    the limit was hit)."""
    now = now or datetime.now(IST)
    if os.environ.get("LIMIT_RESET", "midnight").lower() == "24h":
        return now + timedelta(hours=24)
    tomorrow = (now + timedelta(days=1)).date()
    return datetime(tomorrow.year, tomorrow.month, tomorrow.day,
                    0, 5, tzinfo=IST)  # 12:05 AM, small safety margin


def limit_until():
    t = _read_json(LIMIT_PATH, {}).get("until")
    if not t:
        return None
    until = datetime.fromisoformat(t)
    return until if until > datetime.now(IST) else None


def clear_limit():
    try:
        os.remove(LIMIT_PATH)
    except OSError:
        pass


def set_limit():
    until = next_reset()
    _write_json(LIMIT_PATH, {"until": until.isoformat()})
    return until


# ---------------------------------------------------------------- reading files
def _clean(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, (str, int, float, bool)):
        return v
    return str(v)


def _clean_rec(rec):
    return {str(k).strip(): _clean(v) for k, v in rec.items()}


def select_rows(file, include_llps=False):
    """Return (items, total_rows). Each item: [id, name, file_address, record]."""
    items, total = [], 0
    for df in load_rows(file):
        id_col = find_col(df, "cin", "llpin") or df.columns[0]
        name_col = find_col(df, "name")
        addr_col = find_col(df, "address")
        state_col = find_col(df, "state")
        for _, row in df.iterrows():
            total += 1
            cid = str(row[id_col]).strip().upper()
            m = CIN_RE.match(cid)
            if state_col and pd.notna(row[state_col]):
                if "karnataka" not in str(row[state_col]).lower():
                    continue
            elif m:
                if m.group(1) != "KA":
                    continue
            elif LLPIN_RE.match(cid):
                if not include_llps:
                    continue
            else:
                continue
            name = str(row[name_col]) if name_col else ""
            addr = ""
            if addr_col and pd.notna(row[addr_col]):
                addr = str(row[addr_col]).strip()
            items.append([cid, name, addr, _clean_rec(row.to_dict())])
    return items, total


def is_result_file(data: bytes) -> bool:
    try:
        names = pd.ExcelFile(io.BytesIO(data)).sheet_names
    except Exception:
        return False
    return "Coastal Karnataka" in names


def _sheet_records(sheets, name):
    df = sheets.get(name)
    if df is None or df.empty:
        return []
    return [_clean_rec(r) for r in df.to_dict("records")]


def create_job(data: bytes, file_name: str, include_llps=False):
    """Start a job from an MCA file, or continue one from a downloaded result file."""
    jid = file_id(data)
    file_name = base_name(file_name) + ".xlsx"
    if is_result_file(data):
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=str)
        summary = {}
        if "Summary" in sheets:
            for _, r in sheets["Summary"].iterrows():
                try:
                    summary[str(r.iloc[0])] = int(float(r.iloc[1]))
                except (TypeError, ValueError):
                    pass
        pending = []
        pdf = sheets.get("Not Checked Yet")
        # Older result files kept unchecked companies in "Needs Manual Check"
        mdf = sheets.get("Needs Manual Check")
        if mdf is not None and not mdf.empty and "Lookup Status" in mdf.columns:
            older = mdf["Lookup Status"].fillna("").str.startswith("not checked")
            if older.any():
                pdf = pd.concat([pdf, mdf[older]]) if pdf is not None else mdf[older]
                sheets["Needs Manual Check"] = mdf[~older]
        if pdf is not None and not pdf.empty:
            id_col = find_col(pdf, "cin", "llpin") or pdf.columns[0]
            name_col = find_col(pdf, "name")
            for rec in pdf.to_dict("records"):
                rec = {k: v for k, v in _clean_rec(rec).items() if k not in ADDED_COLS}
                cid = str(rec.get(str(id_col).strip(), "")).strip().upper()
                name = str(rec.get(str(name_col).strip(), "")) if name_col else ""
                if cid:
                    pending.append([cid, name, "", rec])
        coastal = _sheet_records(sheets, "Coastal Karnataka")
        review = _sheet_records(sheets, "Needs Manual Check")
        rejected = _sheet_records(sheets, "Not Coastal")
        to_check = summary.get(SUM_KA, 0) or (len(pending) + len(coastal)
                                              + len(review) + len(rejected))
        # Judge saved addresses again, in case the matching rules have improved,
        # and remember them so they are never looked up again
        cache, checked_rows = load_cache(), coastal + rejected
        coastal, rejected = [], []
        for row in checked_rows:
            address = str(row.get("Registered Address") or "")
            district, pin = classify(address)
            cid = _ids(row)[0]
            saved = cache.get(cid, {})
            details = {"email": row.get("Company Email") or saved.get("email", ""),
                       "website": row.get("Company Website") or saved.get("website", "")}
            row.update({"District": district or "", "PIN Code": pin,
                        "Industry": industry(cid),
                        "Company Email": details["email"],
                        "Company Website": details["website"]})
            (coastal if district else rejected).append(row)
            if cid and address:
                rec = {k: v for k, v in row.items() if k not in ADDED_COLS}
                _remember(cache, cid, rec, address,
                          str(row.get("Lookup URL") or ""), file_name, details)
        save_cache(cache)
        job = {"id": jid, "file_name": file_name, "total": summary.get(SUM_TOTAL, 0),
               "to_check": to_check, "checked": to_check - len(pending),
               "pending": pending, "coastal": coastal, "review": review,
               "rejected": rejected,
               "stopped": "", "from_result": True}
    else:
        items, total = select_rows(io.BytesIO(data), include_llps)
        job = {"id": jid, "file_name": file_name, "total": total,
               "to_check": len(items), "checked": 0, "pending": items,
               "coastal": [], "review": [], "rejected": [], "stopped": "", "from_result": False}
    save_job(job)
    return job


# ---------------------------------------------------------------- running
_start_lock = threading.Lock()
_pause = threading.Event()


def _finish_company(job, item, address, url, status, details=None):
    """Put a checked company on the right list and take it off the queue."""
    cid, name, _, rec = item
    district, pin = classify(address)
    out = dict(rec)
    out.update({"Registered Address": address, "PIN Code": pin,
                "District": district or "", "Industry": industry(cid),
                "Company Email": (details or {}).get("email", ""),
                "Company Website": (details or {}).get("website", ""),
                "Lookup URL": url,
                "Lookup Status": status})
    if district:
        job["coastal"].append(out)
    elif not address:
        job["review"].append(out)
    else:
        job.setdefault("rejected", []).append(out)
    for i, other in enumerate(job["pending"]):
        if other is item:
            del job["pending"][i]
            break
    job["checked"] += 1


def _lookup_one(cid, name):
    """Runs in a worker thread. Must not touch the job."""
    try:
        result = cc.lookup(cid, name)
    except Exception as e:
        result = ("", "", f"error: {e.__class__.__name__}")
    if not cc.apify_token():  # Apify has its own speed limit
        time.sleep(0.3 if cc.infyner_key() else 2.5 + random.uniform(0, 1.5))
    return result


def run_job(job, tick=None, backup=None, should_pause=lambda: False,
            to_sheet=None):
    """Check pending companies until done or stopped. Saves progress as it goes.
    Only this thread changes the job; worker threads just do lookups."""
    workers = cc.APIFY_WORKERS if cc.apify_token() else 1
    cache = load_cache()
    job["stopped"] = ""
    tries, failed_in_a_row = {}, 0
    in_flight = {}          # future -> item
    last_saved = last_backup = last_sheet = job["checked"]

    with ThreadPoolExecutor(max_workers=workers) as pool:
        while True:
            if should_pause() and not job["stopped"]:
                job["stopped"] = "you pressed Pause"

            # Hand out work, unless we are stopping
            if not job["stopped"] and len(in_flight) < workers:
                busy = {id(it) for it in in_flight.values()}
                for item in list(job["pending"]):
                    if len(in_flight) >= workers:
                        break
                    if id(item) in busy:
                        continue
                    cid, name, file_addr, _ = item
                    saved = cache.get(cid, {})
                    if file_addr:
                        _remember(cache, cid, item[3], file_addr, "", job["file_name"])
                        _finish_company(job, item, file_addr, "", "from file")
                    elif saved.get("status") == "ok":
                        _finish_company(job, item, saved["address"], saved["url"],
                                        "ok", saved)
                    else:
                        in_flight[pool.submit(_lookup_one, cid, name)] = item

            if not in_flight:
                if job["stopped"] or not job["pending"]:
                    break
                continue

            # Collect finished lookups
            done, _ = wait(in_flight, timeout=1, return_when=FIRST_COMPLETED)
            for fut in done:
                item = in_flight.pop(fut)
                cid = item[0]
                address, url, status, *more = fut.result()
                details = more[0] if more else {}
                if status.startswith("stop:"):
                    job["stopped"] = status[6:]
                    if status.startswith("stop: daily limit"):
                        set_limit()
                    continue
                if status.startswith("blocked"):
                    job["stopped"] = "the lookup site is blocking requests"
                    continue
                if status.startswith("retry:"):
                    # Temporary problem: try this company again later, and pause
                    # if several lookups fail one after another
                    tries[cid] = tries.get(cid, 0) + 1
                    failed_in_a_row += 1
                    if tries[cid] < 3:
                        job["pending"] = ([p for p in job["pending"] if p is not item]
                                          + [item])
                        if failed_in_a_row >= 5 and not job["stopped"]:
                            job["stopped"] = (status[7:]
                                              + ". Try again in a few minutes")
                        continue
                    status = "lookup failed 3 times"
                else:
                    failed_in_a_row = 0
                if status == "ok":
                    _remember(cache, cid, item[3], address, url, job["file_name"],
                              details)
                else:
                    cache[cid] = {"address": address, "url": url, "status": status}
                _finish_company(job, item, address, url, status, details)

            if job["checked"] - last_saved >= 10:
                last_saved = job["checked"]
                save_job(job)
                save_cache(cache)
            if to_sheet and job["checked"] - last_sheet >= SHEET_EVERY:
                last_sheet = job["checked"]
                to_sheet(cache)
                save_cache(cache)
            if backup and job["pending"] and not job["stopped"] \
                    and job["checked"] - last_backup >= BACKUP_EVERY:
                last_backup = job["checked"]
                backup(job)
            if tick:
                tick(job)

    save_job(job)
    save_cache(cache)
    if to_sheet:
        to_sheet(cache)
        save_cache(cache)
    return job


# ---------------------------------------------------------------- background run
def run_status():
    return _read_json(STATUS_PATH, {})


def is_running(status=None):
    """True while a run is alive in this server, even one started before a
    code update (its heartbeat keeps the status file fresh)."""
    s = run_status() if status is None else status
    return (bool(s.get("running")) and s.get("pid") == os.getpid()
            and time.time() - s.get("heartbeat", 0) < 90)


def was_interrupted():
    s = run_status()
    return bool(s.get("running")) and not is_running(s)


def request_pause():
    _pause.set()
    # Also reaches a run that was started before a code update
    try:
        with open(STATUS_PATH + ".pause", "w") as f:
            f.write("1")
    except OSError:
        pass


def _pause_requested():
    return _pause.is_set() or os.path.exists(STATUS_PATH + ".pause")


def _clear_pause():
    _pause.clear()
    try:
        os.remove(STATUS_PATH + ".pause")
    except OSError:
        pass


def start_background(job):
    """Run the job on the server. Returns False if a run is already going."""
    with _start_lock:
        if is_running():
            return False
        _clear_pause()
        status = {"running": True, "pid": os.getpid(), "heartbeat": time.time(),
                  "started": time.time(), "started_checked": job["checked"],
                  "checked": job["checked"], "to_check": job["to_check"],
                  "coastal": len(job["coastal"]), "left": len(job["pending"]),
                  "file_name": job["file_name"], "email": "", "email_error": "",
                  "sheet_saved": 0, "sheet_error": "",
                  "reused": len(job["pending"]) - lookups_needed(job)}
        _write_json(STATUS_PATH, status)
        threading.Thread(target=_background, args=(job, status),
                         daemon=True).start()
        return True


def _background(job, status):
    last_write = [0.0]

    def write(force=False):
        now = time.time()
        if force or now - last_write[0] >= 1:
            last_write[0] = now
            status.update(heartbeat=now, checked=job["checked"],
                          coastal=len(job["coastal"]), left=len(job["pending"]))
            try:
                _write_json(STATUS_PATH, status)
            except OSError:
                pass

    def email(kind):
        """An email problem must never stop the run."""
        if not notifier.is_configured():
            return
        write(force=True)
        try:
            notifier.send_results(kind, job, job_excel(job),
                                  district_groups(job))
            now = datetime.now(IST).strftime("%I:%M %p")
            status.update(email=f"{kind} email sent at {now}", email_error="")
        except Exception as e:
            status["email_error"] = notifier.explain(e)
        write(force=True)

    def to_sheet(cache):
        """A Google Sheet problem must never stop the run either."""
        if not store.is_configured():
            return
        write(force=True)
        try:
            status["sheet_saved"] += push_sheet(cache)
            push_file(job)
            status["sheet_error"] = ""
        except Exception as e:
            status["sheet_error"] = str(e)
        write(force=True)

    try:
        run_job(job, tick=lambda j: write(), to_sheet=to_sheet, backup=lambda j: email("Backup"),
                should_pause=_pause_requested)
        if not job["pending"]:
            email("Finished")
        elif not _pause_requested():
            email("Paused")
    except Exception as e:
        job["stopped"] = f"something went wrong ({e.__class__.__name__}: {e})"
        try:
            save_job(job)
        except Exception:
            pass
        email("Paused")
    finally:
        status["running"] = False
        write(force=True)
        _clear_pause()


def time_left(status):
    """(minutes left, finish time) from this run's speed, or None."""
    done = status.get("checked", 0) - status.get("started_checked", 0)
    if done < 5 or not status.get("left"):
        return None
    secs = (time.time() - status["started"]) / done * status["left"]
    return max(1, round(secs / 60)), datetime.now(IST) + timedelta(seconds=secs)


def retry_failed(job):
    """Put companies without an address back in the queue. Returns how many."""
    again = []
    for row in job["review"]:
        rec = {k: v for k, v in row.items() if k not in ADDED_COLS}
        cid, name, _ = _ids(rec)
        if cid:
            again.append([cid, name, "", rec])
    if again:
        job["review"] = []
        job["pending"] += again
        job["checked"] -= len(again)
        job["stopped"] = ""
        save_job(job)
    return len(again)


def lookups_needed(job):
    """Pending companies that still need a paid lookup."""
    cache = load_cache()
    return sum(1 for cid, _, addr, _ in job["pending"]
               if not addr and cache.get(cid, {}).get("status") != "ok")


# ---------------------------------------------------------------- output
def _no_blank_column(df):
    """Some MCA files have an empty column without a name, read as "nan"."""
    blank = [c for c in df.columns if str(c).strip().lower() in ("nan", "")
             and df[c].replace("", None).isna().all()]
    return df.drop(columns=blank)


def _table(rows, hidden):
    """Rows as a table: MCA's own columns first, then ours, without hidden ones."""
    df = _no_blank_column(pd.DataFrame(rows))
    ours = [c for c in ADDED_COLS if c in df.columns]
    df = df[[c for c in df.columns if c not in ours]
            + [c for c in ours if c not in hidden]]
    return df


def district_groups(job):
    """[(sheet name, rows)] for the district sheets, from everything checked so far."""
    chosen = highlighted()
    return groups.group_rows(job["coastal"] + job.get("rejected", []), _ids,
                             lambda cin: rank(industry(cin), chosen))


def summary_sheets(job):
    """[(sheet name, CINs on it)] for the Summary, in the order of the sheets."""
    sheets = [(name, [row["CIN"] for row in rows])
              for name, rows in district_groups(job)]
    sheets += [(name, [_ids(row)[0] for row in rows]) for name, rows in (
        ("Coastal Karnataka", job["coastal"]),
        ("Needs Manual Check", job["review"]),
        ("Not Coastal", job.get("rejected", [])))]
    if job["pending"]:
        sheets.append(("Not Checked Yet", [p[0] for p in job["pending"]]))
    return sheets


def industry_counts(cins):
    """How many of these companies are in each highlighted industry."""
    chosen = highlighted()
    ranks = [rank(industry(c), chosen) for c in cins]
    return [ranks.count(i) for i in range(len(chosen))]


def repeat_note():
    n = len(groups.GROUPS)
    return f"Lines 1 to {n} repeat companies from lines {n + 1} and {n + 3}"


def without_address_kept(job):
    """Companies checked by an early version of the app, which did not keep the
    address when it was not coastal. They can't be put on a district sheet."""
    return max(0, job["checked"] - len(job["coastal"]) - len(job["review"])
               - len(job.get("rejected", [])))


def job_excel(job) -> bytes:
    hidden = hidden_cols()
    pending = []
    for cid, name, _, rec in job["pending"]:
        out = dict(rec)
        out["Lookup Status"] = "not checked yet"
        pending.append(out)
    coastal, ranks = highlight_first(job["coastal"],
                                     lambda r: industry(_ids(r)[0]))
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        districts = district_groups(job)
        groups.write_sheets(xw.book, districts, hidden,
                            [c[1] for c in COLOURS])
        _table(coastal or [{"Registered Address": None}], hidden).iloc[
            : len(job["coastal"])].to_excel(xw, sheet_name="Coastal Karnataka", index=False)
        _table(job["review"], hidden).to_excel(xw, sheet_name="Needs Manual Check", index=False)
        _table(job.get("rejected", []), hidden).to_excel(xw, sheet_name="Not Coastal", index=False)
        if pending:
            _no_blank_column(pd.DataFrame(pending)).to_excel(xw, sheet_name="Not Checked Yet", index=False)
        # What is on each sheet, then the totals. create_job reads the totals by
        # their names when a results file is uploaded again
        sheets = summary_sheets(job)
        table = [[f"{i}. {name}", len(cins)] for i, (name, cins) in enumerate(sheets, 1)]
        table += [
            [repeat_note(), None],
            [None, None],
            ["Totals", "Count"],
            [SUM_TOTAL, job["total"]],
            [SUM_KA, job["to_check"]],
            [SUM_CHECKED, job["checked"]],
            [SUM_COASTAL, len(job["coastal"])],
            [SUM_REJECTED, len(job.get("rejected", []))],
            [SUM_REVIEW, len(job["review"])],
            [SUM_PENDING, len(pending)]]
        pd.DataFrame(table, columns=["Sheets", "Companies"]).to_excel(
            xw, sheet_name="Summary", index=False)
        paint_rows(xw.book["Coastal Karnataka"], ranks)
        ws = xw.book["Summary"]
        chosen = highlighted()
        # Beside each sheet: how many companies of each highlighted industry it has
        counts = [industry_counts(cins) for _, cins in sheets]
        for i, name in enumerate(chosen):
            column, fill = 4 + i, PatternFill("solid", fgColor=COLOURS[i][1])
            head = ws.cell(1, column, name)
            head.font, head.fill = Font(name="Calibri", size=11, bold=True), fill
            for line, found in enumerate(counts, start=2):
                cell = ws.cell(line, column, found[i])
                cell.fill, cell.number_format = fill, "#,##0"
        for row in ws.iter_rows(max_col=2):
            if row[1].value in ("Companies", "Count"):
                for cell in row:
                    cell.font = Font(name="Calibri", size=11, bold=True)
                    cell.alignment = Alignment(horizontal="left" if cell is row[0] else "right")
            elif row[1].value is not None:
                row[1].number_format = "#,##0"
        for ws in xw.book.worksheets[len(groups.GROUPS):]:
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)
            ws.freeze_panes = "A2"
        # The Summary comes first and is the sheet that opens
        book = xw.book
        book.move_sheet("Summary", -book.sheetnames.index("Summary"))
        book.active = 0
        for ws in book.worksheets:
            ws.sheet_view.tabSelected = ws.title == "Summary"
    return buf.getvalue()
