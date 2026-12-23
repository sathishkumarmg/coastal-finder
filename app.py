import hmac
import os
from datetime import datetime

import streamlit as st

st.set_page_config(page_title="Coastal company finder", page_icon="🌊",
                   layout="centered")

# Secrets -> environment (the background run cannot read st.secrets)
for key in ("APIFY_TOKEN", "INFYNER_API_KEY", "LIMIT_RESET",
            "EMAIL_FROM", "EMAIL_APP_PASSWORD", "EMAIL_TO"):
    try:
        if st.secrets.get(key, ""):
            os.environ[key] = str(st.secrets[key])
    except Exception:
        pass

import coastal_companies as cc  # noqa: E402
import engine as en  # noqa: E402
import notifier  # noqa: E402

MCA_URL = ("https://www.mca.gov.in/content/mca/global/en/data-and-reports/"
           "company-llp-info/incorporated-closed-month.html")


# ---------------------------------------------------------------- password
def password_ok():
    if st.session_state.get("authed"):
        return True
    try:
        expected = str(st.secrets.get("APP_PASSWORD", ""))
    except Exception:
        expected = os.environ.get("APP_PASSWORD", "")
    st.title("Coastal company finder")
    if not expected:
        st.error("This app is locked because no password is set. The owner "
                 "needs to add APP_PASSWORD to the app's secrets in Streamlit.")
        return False
    pw = st.text_input("Password", type="password")
    if st.button("Sign in", disabled=not pw):
        if hmac.compare_digest(pw.encode(), expected.encode()):
            st.session_state.authed = True
            st.rerun()
        else:
            st.error("That password is incorrect. Check it and try again.")
    return False


if not password_ok():
    st.stop()

ss = st.session_state
ss.setdefault("action", None)
ss.setdefault("flash", None)


def set_action(name):
    ss.action = name


def fmt_left(td):
    secs = max(0, int(td.total_seconds()))
    return f"{secs // 3600:02d}:{secs % 3600 // 60:02d}:{secs % 60:02d}"


def fmt_mins(mins):
    return f"{mins // 60} hr {mins % 60} min" if mins >= 60 else f"{mins} min"


@st.fragment(run_every=1)
def countdown(until):
    left = until - datetime.now(en.IST)
    if left.total_seconds() <= 0:
        st.rerun()  # limit has reset: redraw the page
    st.warning(
        f"The lookup service reported a limit. It should reset in "
        f"**{fmt_left(left)}** (at {until.strftime('%I:%M %p, %d %b')} IST).")


@st.cache_data(ttl=60, show_spinner=False)
def credit():
    return cc.apify_credit()


def credit_check(job):
    """(enough?, message), or None if there is nothing to say."""
    if not cc.apify_token():
        return None
    need = en.lookups_needed(job)
    if not need:
        return None
    cost = need * cc.APIFY_PRICE
    c = credit()
    if c is None:
        return True, (f"This needs up to **${cost:.2f}** of Apify credit. The "
                      "credit left could not be checked.")
    left, renews = c
    msg = (f"This needs up to **${cost:.2f}** of Apify credit. You have about "
           f"**${left:.2f}** left (renews after {renews}).")
    if cost <= left:
        return True, msg
    return False, (msg + f" That covers about {int(left / cc.APIFY_PRICE):,} of "
                   f"{need:,} companies. You can still start: it will pause when "
                   "the credit runs out, and you can continue after it renews.")


@st.fragment(run_every=2)
def live_progress():
    s = en.run_status()
    if not en.is_running(s):
        st.rerun()  # finished or paused: redraw the page
    total = s["to_check"]
    st.progress(min(1.0, s["checked"] / total) if total else 1.0)
    c1, c2, c3 = st.columns(3)
    c1.metric("Checked", f"{s['checked']:,} / {total:,}")
    c2.metric("Coastal found", f"{s['coastal']:,}")
    c3.metric("CINs left", f"{s['left']:,}")
    eta = en.time_left(s)
    if eta:
        st.write(f"⏱ About **{fmt_mins(eta[0])}** left (finishes around "
                 f"{eta[1].strftime('%I:%M %p')} IST)")
    else:
        st.write("⏱ Working out the time left...")
    if s.get("email"):
        st.caption(f"💾 {s['email']}")
    if s.get("email_error"):
        st.warning(f"The lookups are fine, but: {s['email_error']}")


# ---------------------------------------------------------------- actions
if ss.action:
    action, ss.action = ss.action, None
    try:
        if en.is_running():
            if action == "pause":
                en.request_pause()
                ss.flash = ("info", "Pausing. This can take a few seconds.")
            else:
                ss.flash = ("warning", "A file is already being checked.")
        elif action == "start":
            f = ss.get("upload")
            if f is None:
                raise ValueError("No file selected.")
            with st.spinner("Reading the file..."):
                job = en.create_job(f.getvalue(), f.name)
            if job["to_check"] == 0:
                ss.flash = ("warning", "No Karnataka companies were found in this file.")
            elif not job["pending"]:
                ss.flash = ("success", "All companies in this file are already checked.")
            else:
                check = credit_check(job)
                if check and not check[0]:
                    ss.flash = ("warning", "Not started yet: there may not be "
                                "enough Apify credit. See the details below.")
                else:
                    en.start_background(job)
        elif action in ("resume", "retry"):
            job = en.load_job()
            if job is None:
                raise ValueError("There's no file in progress. Upload your last "
                                 "results file to continue.")
            if action == "retry":
                en.retry_failed(job)
            if job["pending"]:
                en.clear_limit()  # a paused job can always be tried again
                en.start_background(job)
    except Exception as e:
        ss.flash = ("error", f"Something went wrong: {e}")
    st.rerun()

# ---------------------------------------------------------------- header
st.title("Coastal company finder")
st.write(
    "Upload a monthly **Companies and LLPs registered** file from the MCA "
    "website. You'll get back an Excel sheet of the companies registered in "
    "**Dakshina Kannada, Udupi and Uttara Kannada**, with their addresses.")
st.markdown(f"📥 Download the monthly file from the "
            f"[MCA website ↗]({MCA_URL})")

if ss.flash:
    kind, msg = ss.flash
    getattr(st, kind)(msg)
    ss.flash = None

job = en.load_job()
limit = en.limit_until()
running = en.is_running()
emails = notifier.is_configured()

# ---------------------------------------------------------------- current file
if job:
    left, total = len(job["pending"]), job["to_check"]
    with st.container(border=True):
        st.subheader("Current file")
        st.caption(job["file_name"])
        if running:
            if emails:
                st.success("Running on the server. You can close this tab or turn "
                           "off your laptop. The Excel will be emailed to "
                           f"**{', '.join(notifier.recipients())}** when it's done. "
                           "If no email arrives by the finish time below, open "
                           "this page and check.")
            else:
                st.info("Running on the server. You can close this tab or turn off "
                        "your laptop. Email is not set up, so **come back to this "
                        "page today to download the Excel**.")
            live_progress()
        else:
            st.progress(min(1.0, job["checked"] / total) if total else 1.0)
            c1, c2, c3 = st.columns(3)
            c1.metric("Checked", f"{job['checked']:,} / {total:,}")
            c2.metric("Coastal found", f"{len(job['coastal']):,}")
            c3.metric("CINs left", f"{left:,}")
            if left == 0:
                st.success("All companies checked. Download the final Excel below.")
            elif limit:
                countdown(limit)
                if job.get("stopped"):
                    st.caption(f"Reason: {job['stopped']}")
            elif en.was_interrupted():
                st.warning("The app restarted during the run. The progress above "
                           "was saved. Press Resume to continue.")
            elif job.get("stopped"):
                st.info(f"Paused: {job['stopped']}. Press Resume to continue.")
            if left:
                check = credit_check(job)
                if check:
                    (st.caption if check[0] else st.warning)(check[1])
            last = en.run_status()
            if last.get("file_name") == job["file_name"]:
                if last.get("email"):
                    st.caption(f"💾 {last['email']}")
                if last.get("email_error"):
                    st.warning(last["email_error"])

        b1, b2 = st.columns(2)
        if running:
            b1.button("⏸ Pause", on_click=set_action, args=("pause",))
        elif left:
            label = ("▶ Try again now" if limit
                     else "▶ Resume" if job["checked"] else "▶ Start")
            b1.button(label, type="primary", on_click=set_action, args=("resume",))
        elif job["review"]:
            b1.button(f"🔁 Retry {len(job['review']):,} without an address",
                      on_click=set_action, args=("retry",))
        b2.download_button(
            "⬇ Download Excel" if left == 0
            else "⬇ Download results so far" if running
            else f"⬇ Download results so far ({job['checked']:,} checked)",
            # During a run, build the file when clicked so it is up to date
            data=(lambda: en.job_excel(en.load_job())) if running
            else en.job_excel(job),
            file_name=os.path.splitext(job["file_name"])[0] + "_Coastal_Karnataka.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if left and not running:
            st.caption("Tip: keep the downloaded file. If the app ever forgets "
                       "this progress, upload that file to continue.")
else:
    st.caption("No file in progress. If you had started one, upload the latest "
               "results Excel (from your email or downloads) to continue.")

# ---------------------------------------------------------------- upload
st.subheader("Upload a new file" if job else "Upload a file")
up = st.file_uploader("MCA Excel file, or a results file to continue",
                      type=["xlsx", "xls"], key="upload", disabled=running)
st.caption("ℹ️ **Companies only. LLPs are not checked.** An LLP's number doesn't show "
           "its state, so every LLP in India would have to be looked up. "
           "Coastal LLPs will not appear in the results.")

same = False
if up is not None and not running:
    same = bool(job) and en.file_id(up.getvalue()) == job["id"]
    if same:
        st.info("This file is already loaded above. "
                + ("Use the button above to continue." if job["pending"]
                   else "It's complete."))
    elif job and job["pending"]:
        st.warning("Starting this file replaces the progress on the current "
                   "file. Download its results first if you still need them.")

reason = None
if running:
    reason = "Another file is being checked"
elif up is None:
    reason = "Choose a file first"
elif same:
    reason = "This file is already loaded"
elif limit:
    reason = "Available when the lookup limit resets"

st.button("Find coastal companies", type="primary", on_click=set_action,
          args=("start",), disabled=reason is not None, help=reason)
if limit and up is not None and not same:
    st.caption("Lookups are paused until the limit resets (see the timer above).")

# ---------------------------------------------------------------- email
with st.expander("📧 Email settings"):
    if emails:
        st.write(f"Results go to **{', '.join(notifier.recipients())}**: when a file "
                 f"finishes, if it pauses, and a backup every {en.BACKUP_EVERY} companies.")
        if st.button("Send a test email"):
            try:
                notifier.send_test()
                st.success("Sent. Check the inbox, and the spam folder too.")
            except Exception as e:
                st.error(notifier.explain(e))
    else:
        st.write("Email is not set up. The owner can add EMAIL_FROM, "
                 "EMAIL_APP_PASSWORD and EMAIL_TO to the app's secrets in Streamlit.")
