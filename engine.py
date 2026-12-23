"""Processing, saved progress and Excel output for the portal (no UI code here)."""
import hashlib
import io
import json
import os
import random
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import datetime, timedelta, timezone

import pandas as pd

import coastal_companies as cc
import notifier
from coastal_companies import CIN_RE, LLPIN_RE, classify, find_col, load_rows

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(HERE, "data")
os.makedirs(DATA_DIR, exist_ok=True)
CACHE_PATH = os.path.join(DATA_DIR, "lookup_cache.json")
JOB_PATH = os.path.join(DATA_DIR, "current_job.json")
LIMIT_PATH = os.path.join(DATA_DIR, "limit.json")
STATUS_PATH = os.path.join(DATA_DIR, "run_status.json")
BACKUP_EVERY = 250      # email a backup after this many companies
IST = timezone(timedelta(hours=5, minutes=30))

ADDED_COLS = ["Registered Address", "PIN Code", "District", "Lookup URL",
              "Lookup Status"]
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
        to_check = summary.get(SUM_KA, 0) or (len(pending) + len(coastal) + len(review))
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


def _finish_company(job, item, address, url, status):
    """Put a checked company on the right list and take it off the queue."""
    cid, name, _, rec = item
    district, pin = classify(address)
    out = dict(rec)
    out.update({"Registered Address": address, "PIN Code": pin,
                "District": district or "", "Lookup URL": url,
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


def run_job(job, tick=None, backup=None, should_pause=lambda: False):
    """Check pending companies until done or stopped. Saves progress as it goes.
    Only this thread changes the job; worker threads just do lookups."""
    workers = cc.APIFY_WORKERS if cc.apify_token() else 1
    cache = load_cache()
    job["stopped"] = ""
    tries, failed_in_a_row = {}, 0
    in_flight = {}          # future -> item
    last_saved = last_backup = job["checked"]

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
                        _finish_company(job, item, file_addr, "", "from file")
                    elif saved.get("status") == "ok":
                        _finish_company(job, item, saved["address"], saved["url"], "ok")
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
                address, url, status = fut.result()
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
                cache[cid] = {"address": address, "url": url, "status": status}
                _finish_company(job, item, address, url, status)

            if job["checked"] - last_saved >= 10:
                last_saved = job["checked"]
                save_job(job)
                save_cache(cache)
            if backup and job["pending"] and not job["stopped"] \
                    and job["checked"] - last_backup >= BACKUP_EVERY:
                last_backup = job["checked"]
                backup(job)
            if tick:
                tick(job)

    save_job(job)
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
                  "file_name": job["file_name"], "email": "", "email_error": ""}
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
            notifier.send_results(kind, job, job_excel(job))
            now = datetime.now(IST).strftime("%I:%M %p")
            status.update(email=f"{kind} email sent at {now}", email_error="")
        except Exception as e:
            status["email_error"] = notifier.explain(e)
        write(force=True)

    try:
        run_job(job, tick=lambda j: write(), backup=lambda j: email("Backup"),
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
        id_key = next((k for k in rec if "cin" in k.lower() or "llpin" in k.lower()),
                      next(iter(rec), None))
        name_key = next((k for k in rec if "name" in k.lower()), None)
        cid = str(rec.get(id_key) or "").strip().upper()
        if cid:
            again.append([cid, str(rec.get(name_key) or ""), "", rec])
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
def job_excel(job) -> bytes:
    pending = []
    for cid, name, _, rec in job["pending"]:
        out = dict(rec)
        out["Lookup Status"] = "not checked yet"
        pending.append(out)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        pd.DataFrame(job["coastal"] or [{"Registered Address": None}]).iloc[
            : len(job["coastal"])].to_excel(xw, sheet_name="Coastal Karnataka", index=False)
        pd.DataFrame(job["review"]).to_excel(xw, sheet_name="Needs Manual Check", index=False)
        pd.DataFrame(job.get("rejected", [])).to_excel(xw, sheet_name="Not Coastal", index=False)
        if pending:
            pd.DataFrame(pending).to_excel(xw, sheet_name="Not Checked Yet", index=False)
        pd.DataFrame([
            [SUM_TOTAL, job["total"]],
            [SUM_KA, job["to_check"]],
            [SUM_CHECKED, job["checked"]],
            [SUM_COASTAL, len(job["coastal"])],
            [SUM_REJECTED, len(job.get("rejected", []))],
            [SUM_REVIEW, len(job["review"])],
            [SUM_PENDING, len(pending)],
        ], columns=["Item", "Count"]).to_excel(xw, sheet_name="Summary", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()
