import hmac
import io
import os
import re
import time
from datetime import datetime, timedelta

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import Workbook

st.set_page_config(page_title="Coastal company finder", page_icon="🌊",
                   layout="wide")
# Use the width of the screen, but stay readable on very large ones
st.html("""<style>
[data-testid="stMainBlockContainer"] {max-width: 1850px; padding: 3.5rem 2.5rem 4rem;}
[data-testid="stMetricValue"] {font-size: 1.6rem;}
@media (max-width: 640px) {
  [data-testid="stMainBlockContainer"] {padding: 3.5rem 1rem 3rem;}
}
</style>""")

# Secrets -> environment (the background run cannot read st.secrets)
for key in ("APIFY_TOKEN", "INFYNER_API_KEY", "LIMIT_RESET",
            "EMAIL_FROM", "EMAIL_APP_PASSWORD", "EMAIL_TO",
            "SHEET_URL", "SHEET_KEY"):
    try:
        if st.secrets.get(key, ""):
            os.environ[key] = str(st.secrets[key])
    except Exception:
        pass

import coastal_companies as cc  # noqa: E402
import engine as en  # noqa: E402
import groups  # noqa: E402
import guide  # noqa: E402
import industry as ind  # noqa: E402
import notifier  # noqa: E402
import store  # noqa: E402

# ---------------------------------------------------------------- look
THEMES = {
    "Sea breeze": dict(
        base="light", primaryColor="#0E6B7A", backgroundColor="#F6FAFA",
        secondaryBackgroundColor="#E3EFF0", textColor="#16323A",
        borderColor="#C9DADD"),
    "Office blue": dict(
        base="light", primaryColor="#1F5FBF", backgroundColor="#FFFFFF",
        secondaryBackgroundColor="#EEF2F8", textColor="#1B2433",
        borderColor="#D5DDE9"),
    "Areca green": dict(
        base="light", primaryColor="#2F7D4F", backgroundColor="#FFFFFF",
        secondaryBackgroundColor="#EAF3EC", textColor="#1D2E24",
        borderColor="#CBDDD0"),
    "Night harbour": dict(
        base="dark", primaryColor="#2A9CA3", backgroundColor="#0E1B24",
        secondaryBackgroundColor="#172A36", textColor="#E4EEF1",
        borderColor="#2B4351"),
}
# Optional parts of the page: all off until switched on in Settings
SECTIONS = {
    "months": ("Files already checked", "Which months and files are done"),
    "chart": ("Companies by district", "A chart that follows the search and filters"),
    "list": ("Company list with search and filters",
             "The companies of every month and all 5 district groups"),
}


def theme_name():
    name = en.settings().get("theme")
    return name if name in THEMES else "Sea breeze"


def apply_theme():
    """Use the chosen colours. They are the same for everyone using the app."""
    try:
        from streamlit import config
        changed = False
        for option, value in THEMES[theme_name()].items():
            if config.get_option(f"theme.{option}") != value:
                config.set_option(f"theme.{option}", value)
                changed = True
    except Exception:
        return  # colours are never worth stopping the app for
    if changed:
        st.rerun()


apply_theme()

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


def narrow():
    """A centred column, for pages with only one thing on them."""
    return st.columns([1, 2, 1])[1]


if not st.session_state.get("authed"):
    with narrow():
        signed_in = password_ok()
    if not signed_in:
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


def renew_day(last_day):
    """Apify gives the last day of the month's credit; it renews the day after."""
    try:
        day = datetime.strptime(last_day, "%Y-%m-%d") + timedelta(days=1)
        return day.strftime("%d %b %Y")
    except ValueError:
        return "the next billing month"


def credit_line():
    """One line with the balance, or None if it is not known."""
    c = credit() if cc.apify_token() else None
    if c is None:
        return None
    left, last_day = c
    return (f"💳 Apify credit left: **\\${left:.2f}**, enough for about "
            f"**{int(left / cc.APIFY_PRICE):,}** companies. "
            f"Renews on **{renew_day(last_day)}**.")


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
        return True, (f"This needs up to **\\${cost:.2f}** of Apify credit. The "
                      "credit left could not be checked.")
    left, renews = c
    msg = (f"This needs up to **\\${cost:.2f}** of Apify credit. You have about "
           f"**\\${left:.2f}** left (renews on {renew_day(renews)}).")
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
    show_reused(s)
    if s.get("sheet_saved"):
        st.caption(f"📒 {s['sheet_saved']:,} new companies saved to the Google Sheet")
    if s.get("sheet_error"):
        st.warning(f"The lookups are fine, but the Google Sheet is not saving yet: "
                   f"{s['sheet_error']} The app will keep trying.")
    if s.get("email_error"):
        st.warning(f"The lookups are fine, but: {s['email_error']}")


def change_settings(**changes):
    try:
        en.save_settings(**changes)
    except store.SheetError as e:
        ss.flash = ("warning", f"Changed, but not saved in the Google Sheet yet: {e}")


def save_options():
    change_settings(hidden=[c for c in en.OPTIONAL_COLS
                            if not ss.get(f"show_{c}", True)])


def shown(section):
    return section in en.settings().get("sections", [])


def excel_options():
    """Tick boxes for the optional columns. They only change the Excel: the
    details are always kept, so ticking one later costs nothing."""
    hidden = en.hidden_cols()
    st.markdown("**Include in the Excel**")
    labels = {"Industry": "Industry", "Company Email": "Email",
              "Company Website": "Website"}
    for box, (col, label) in zip(st.columns(3), labels.items()):
        ss[f"show_{col}"] = col not in hidden
        box.checkbox(label, key=f"show_{col}", on_change=save_options)
    st.caption("No extra cost. Our source rarely has an email or website for new "
               "companies, so those columns are mostly empty.")


def read_sheet(job=None):
    """Get saved companies from the Google Sheet before spending any credit."""
    if not store.is_configured():
        return
    try:
        with st.spinner("Reading saved companies from the Google Sheet..."):
            en.sync_sheet(job)
    except store.SheetError as e:
        # Fine if it was read earlier in this session of the server: the app
        # still remembers those companies
        if en.sheet_info().get("pid") != os.getpid():
            raise ValueError(
                f"{e} The file was not started, so you don't pay twice for "
                "companies saved in the sheet. Fix this or try again. To run "
                "without the sheet, remove SHEET_URL from the secrets.") from None


def show_reused(status):
    if status.get("reused"):
        st.caption(f"♻️ {status['reused']:,} companies were checked before and "
                   "reused at no cost")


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
            read_sheet(job)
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
        elif action == "sync":
            sent = en.sync_sheet(en.load_job())
            ss.flash = ("success", "The Google Sheet is connected. It has "
                        f"{en.sheet_info().get('count', 0):,} companies"
                        + (f", including {sent:,} added now." if sent else "."))
        elif action in ("resume", "retry"):
            job = en.load_job()
            if job is None:
                raise ValueError("There's no file in progress. Upload your last "
                                 "results file to continue.")
            if action == "retry":
                en.retry_failed(job)
            read_sheet()
            if job["pending"]:
                en.clear_limit()  # a paused job can always be tried again
                en.start_background(job)
    except Exception as e:
        ss.flash = ("error", f"Something went wrong: {e}")
    st.rerun()

# ---------------------------------------------------------------- header
job = en.load_job()
running = en.is_running()

# Read the sheet after a restart, and again when the copy here is 5 minutes old,
# so changes made in the sheet show up too
sheet_problem = None
info = en.sheet_info()
if store.is_configured() and not running \
        and (info.get("pid") != os.getpid() or time.time() - info.get("read", 0) > 300) \
        and time.time() - ss.get("sheet_tried", 0) > 300:
    ss.sheet_tried = time.time()
    try:
        with st.spinner("Reading the Google Sheet..."):
            en.pull_sheet()
    except Exception as e:
        sheet_problem = str(e)
    apply_theme()

limit = en.limit_until()
emails = notifier.is_configured()
files_done = {r[0]: r for r in en.sheet_info().get("files") or [] if len(r) >= 9}

st.title("Coastal company finder")
st.caption(f"New companies in {len(groups.DISTRICTS)} districts of Karnataka, in "
           f"{len(groups.GROUPS)} groups, with their addresses")

# Always on the page, even when empty: otherwise the tabs below would move and jump
# back to the first one whenever a message goes away
with st.container():
    if ss.flash:
        kind, msg = ss.flash
        getattr(st, kind)(msg)
        ss.flash = None
    if sheet_problem:
        st.warning(sheet_problem)

page, settings_page = st.tabs(["🔎 Check a file", "⚙️ Settings"])


# ---------------------------------------------------------------- upload
def upload_section():
    st.markdown("Upload the monthly **Companies and LLPs registered** file from the "
                f"[MCA website ↗]({MCA_URL}).")
    up = st.file_uploader("MCA Excel file, or a results file to continue",
                          type=["xlsx", "xls"], key="upload")
    st.caption("ℹ️ **Companies only. LLPs are not checked.** An LLP's number doesn't "
               "show its state, so every LLP in India would have to be looked up.")

    same = up is not None and bool(job) and en.file_id(up.getvalue()) == job["id"]
    if same:
        st.info("This file is already loaded. "
                + ("Use the button above to continue." if job["pending"]
                   else "It's complete."))
    elif up is not None:
        seen = files_done.get(en.base_name(up.name))
        if seen and seen[7] == "Complete":
            st.info(f"This file was already checked ({seen[4]} coastal, "
                    f"{seen[8]}). To get its Excel again with the district "
                    "sheets, press the button below. Companies saved in the "
                    "Google Sheet are reused at no cost.")
        elif seen and "_Coastal_Karnataka" not in up.name:
            st.warning(f"This file was already started: {seen[3]} of {seen[2]} "
                       "checked. To continue, it's safest to upload its latest "
                       "**results Excel** instead of the original MCA file.")
        if job and job["pending"]:
            st.warning("Starting this file replaces the progress on the current "
                       "file. Download its results first if you still need them.")

    line = credit_line()
    if line:
        st.caption(line)
    reason = ("Choose a file first" if up is None
              else "This file is already loaded" if same
              else "Available when the lookup limit resets" if limit else None)
    st.button("Find coastal companies", type="primary", on_click=set_action,
              args=("start",), disabled=reason is not None, help=reason,
              width="stretch")


# ---------------------------------------------------------------- current file
def download(finished):
    st.download_button(
        "⬇ Download Excel" if finished
        else "⬇ Download results so far" if running
        else f"⬇ Download results so far ({job['checked']:,} checked)",
        # During a run, build the file when clicked so it is up to date
        data=(lambda: en.job_excel(en.load_job())) if running else en.job_excel(job),
        file_name=os.path.splitext(job["file_name"])[0] + "_Coastal_Karnataka.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary" if finished else "secondary", width="stretch")


def running_section():
    st.subheader("⏳ Checking addresses")
    st.caption(job["file_name"])
    if emails:
        st.success("Running on the server. You can close this tab or turn off your "
                   "laptop. The Excel will be emailed to "
                   f"**{', '.join(notifier.recipients())}** when it's done. If no "
                   "email arrives by the finish time below, open this page and check.")
    else:
        st.info("Running on the server. You can close this tab or turn off your "
                "laptop. Nobody is on the email list, so **come back to this page "
                "today to download the Excel**.")
    live_progress()
    b1, b2 = st.columns(2)
    b1.button("⏸ Pause", on_click=set_action, args=("pause",), width="stretch")
    with b2:
        download(finished=False)


def email_button():
    """Send the finished Excel again. A file that was already complete when it was
    uploaded starts no run, so no email goes out by itself."""
    if not emails:
        return
    people = notifier.recipients()
    if st.button("✉️ Email this Excel", width="stretch",
                 help="Sends it to: " + ", ".join(people)):
        try:
            with st.spinner("Sending the email..."):
                notifier.send_results("Finished", job, en.job_excel(job),
                                      en.district_groups(job))
            st.success(f"Sent to {', '.join(people)}.")
        except Exception as e:
            st.error(notifier.explain(e))


def summary_section():
    """The same table as at the top of the Excel's Summary sheet."""
    chosen = en.highlighted()
    table = pd.DataFrame(
        [[f"{i}. {name}", len(cins)] + en.industry_counts(cins)
         for i, (name, cins) in enumerate(en.summary_sheets(job), start=1)],
        columns=["Sheet", "Companies"] + chosen)
    column = 2 if THEMES[theme_name()]["base"] == "dark" else 1
    style = table.style.format("{:,}", subset=["Companies"] + chosen)
    for i, name in enumerate(chosen):
        style = style.set_properties(subset=[name], **{
            "background-color": f"#{ind.COLOURS[i][column]}"})
    st.markdown("**Summary**")
    # Short headings, so that all columns fit beside the company list
    widths = {"Sheet": st.column_config.Column(width=190),
              "Companies": st.column_config.Column(width=80)}
    for name in chosen:
        short = name.split(" and ")[0].replace(" (all types)", "")
        widths[name] = st.column_config.Column(short, width=90, help=name)
    st.dataframe(style, hide_index=True, width="stretch", column_config=widths,
                 height=35 * (len(table) + 1) + 3)
    st.caption(en.repeat_note() + ".")
    lost = en.without_address_kept(job)
    if lost:
        st.warning(f"{lost:,} companies in this file were checked by an early version "
                   "of the app, which kept only coastal addresses. They are missing "
                   "from the district sheets. To add them, upload the original MCA "
                   "file. The app shows the cost before it starts if there may not "
                   "be enough credit.")


def last_run_notes():
    last = en.run_status()
    if last.get("file_name") != job["file_name"]:
        return
    show_reused(last)
    if last.get("email"):
        st.caption(f"💾 {last['email']}")
    if last.get("email_error"):
        st.warning(last["email_error"])
    if last.get("sheet_saved"):
        st.caption(f"📒 {last['sheet_saved']:,} new companies saved to the Google Sheet")
    if last.get("sheet_error"):
        st.warning("Not everything is in the Google Sheet yet: "
                   f"{last['sheet_error']} Open Settings and press Sync now.")


def stopped_section():
    left, total = len(job["pending"]), job["to_check"]
    if left == 0:
        st.subheader("✅ Finished")
    else:
        st.subheader("⏸ Paused" if job["checked"] else "Ready to start")
    st.caption(job["file_name"])
    if left:
        st.progress(min(1.0, job["checked"] / total) if total else 1.0)
    c1, c2, c3 = st.columns(3)
    c1.metric("Checked", f"{job['checked']:,} / {total:,}")
    c2.metric("Coastal found", f"{len(job['coastal']):,}")
    if left:
        c3.metric("CINs left", f"{left:,}")
    else:
        c3.metric("No address", f"{len(job['review']):,}")

    if left and limit:
        countdown(limit)
        if job.get("stopped"):
            st.caption(f"Reason: {job['stopped']}")
    elif left and en.was_interrupted():
        st.warning("The app restarted during the run. The progress above was saved. "
                   "Press Resume to continue.")
    elif left and job.get("stopped"):
        st.info(f"Paused: {job['stopped']}. Press Resume to continue.")
    if left:
        check = credit_check(job)
        if check:
            (st.caption if check[0] else st.warning)(check[1])
    last_run_notes()
    if job["checked"]:
        summary_section()

    if left:
        b1, b2 = st.columns(2)
        label = ("▶ Try again now" if limit
                 else "▶ Resume" if job["checked"] else "▶ Start")
        b1.button(label, type="primary", on_click=set_action, args=("resume",),
                  width="stretch")
        with b2:
            download(finished=False)
        st.caption("Tip: keep the downloaded file. If the app ever forgets this "
                   "progress, upload that file to continue.")
    else:
        excel_options()
        download(finished=True)
        email_button()
        if job["review"]:
            st.button(f"🔁 Retry {len(job['review']):,} without an address",
                      on_click=set_action, args=("retry",))


# ---------------------------------------------------------------- optional sections
def month_name(m):
    try:
        return datetime.strptime(m, "%Y-%m").strftime("%b %Y")
    except ValueError:
        return m or "Unknown"


def company_table():
    """The companies of every month: highlighted industries first, then the newest
    month first."""
    rows = sorted(en.listed_rows(), key=lambda r: (r[7], r[1]))
    rows.sort(key=lambda r: r[7], reverse=True)
    rows, _ = en.highlight_first(rows, lambda r: r[11])
    return pd.DataFrame(
        [[r[en.BOOKMARK] == "Yes", r[1], month_name(r[7]),
          groups.GROUP_OF.get(groups.base(r[3]), ""), r[3], r[11], r[5], r[6], r[12], r[13], r[0], r[2]]
         for r in rows],
        columns=["⭐", "Company", "Month", "Group", "District", "Industry", "Address",
                 "PIN Code", "Email", "Website", "CIN", "Registered On"])


def to_excel(df):
    """The list as an Excel with the same district sheets as the results Excel."""
    df = df.rename(columns={"⭐": "Bookmarked", "Company": "Company Name",
                            "Address": "Registered Address", "Email": "Company Email",
                            "Website": "Company Website"})
    df["Bookmarked"] = df["Bookmarked"].map({True: "Yes", False: ""})
    chosen, extra = en.highlighted(), ["Month", "Bookmarked"]
    sheets = groups.group_rows(
        df.to_dict("records"),
        lambda r: (r["CIN"], r["Company Name"], r["Registered On"]),
        lambda cin: ind.rank(ind.industry(cin), chosen), extra)
    book = Workbook()
    book.remove(book.active)
    groups.write_sheets(book, [s for s in sheets if s[1]],
                        en.hidden_cols() + ["Class"],   # not kept in the list
                        [c[1] for c in ind.COLOURS], extra)
    buf = io.BytesIO()
    book.save(buf)
    return buf.getvalue()


def save_bookmark(key, cins, start):
    # A box ticked and then unticked is back at its start and no longer counts as
    # an edit, so compare with how this person's table looked a moment ago. Only
    # their own change is saved, never someone else's bookmarks.
    edits = ss[key]["edited_rows"]
    now = [bool(edits.get(i, {}).get("⭐", on)) for i, on in enumerate(start)]
    changed = {cin: on for cin, on, was in zip(cins, now, ss.table_now) if on != was}
    ss.table_now = now
    if changed:
        en.set_bookmarks(changed)


def coloured(view):
    """The table with a background colour on the rows of highlighted industries."""
    chosen = en.highlighted()
    column = 2 if THEMES[theme_name()]["base"] == "dark" else 1

    def paint(row):
        r = ind.rank(row["Industry"], chosen)
        style = "" if r is None else f"background-color: #{ind.COLOURS[r][column]}"
        return [style] * len(row)
    return view.style.apply(paint, axis=1)


def bookmark_table(view):
    """The list, with a tick box to bookmark each company."""
    cins = view["CIN"].tolist()
    # The table keeps its place while boxes are ticked, and starts afresh when
    # other companies are shown or the sheet was read again
    marker = [en.sheet_info().get("read", 0), cins]
    if ss.get("table_marker") != marker:
        ss.table_marker = marker
        ss.table_number = ss.get("table_number", 0) + 1
        ss.table_start = view["⭐"].tolist()
        ss.table_now = list(ss.table_start)
    key = f"companies_{ss.table_number}"
    st.data_editor(
        coloured(view.assign(**{"⭐": ss.table_start})), key=key, hide_index=True,
        width="stretch", on_change=save_bookmark,
        args=(key, cins, ss.table_start),
        disabled=[c for c in view.columns if c != "⭐"],
        column_config={"⭐": st.column_config.CheckboxColumn(
            "⭐", help="Tick to bookmark this company", width="small", pinned=True)})


# While a file is being checked, this part redraws itself every few seconds, so
# new coastal companies appear on their own
@st.fragment(run_every=4 if running else None)
def companies_section():
    df = company_table()
    st.subheader("Companies, all months")
    if df.empty:
        st.caption("Nothing saved yet. Companies appear here as they are found.")
        return
    if en.sheet_info().get("old_script"):
        st.warning("Only coastal companies can be listed for now. To see the other "
                   "districts, put the new google_sheet_script.js in the Google Sheet "
                   "and deploy a new version.")
    view = df
    if shown("list"):
        find = st.text_input("Search", type="search", live=True, key="find",
                             placeholder="Type a name, place, PIN code, email or CIN")
        first, second = st.columns(2), st.columns(2)
        for box, column, every in zip(
                first + second, ("Month", "Group", "District", "Industry"),
                ("All months", "All groups", "All districts", "All industries")):
            # Only districts of the chosen groups are offered
            source = view if column == "District" else df
            values = [v for v in source[column].unique() if v]
            if column == "Group":
                values.sort(key=[name for name, _ in groups.GROUPS].index)
            elif column == "District":
                values.sort(key=lambda v: (groups.DISTRICTS.index(groups.base(v)), v))
            elif column == "Industry":
                values.sort()
            picked = box.multiselect(column, values, placeholder=every,
                                     key=f"filter_{column}")
            if picked:
                view = view[view[column].isin(picked)]
        if st.toggle("⭐ Bookmarked only", key="only_marked"):
            view = view[view["⭐"]]
        words = (find or "").lower().split()
        if words:
            text = view.drop(columns="⭐").astype(str).agg(" ".join, axis=1).str.lower()
            view = view[[all(w in t for w in words) for t in text]]
    if view.empty:
        if ss.get("only_marked") and not df["⭐"].any():
            st.info("No bookmarks yet. Turn off Bookmarked only, then tick the ⭐ box "
                    "next to a company.")
        else:
            st.info("No companies match. Clear the search or filters to see all of "
                    "them.")
        return
    if shown("chart"):
        counts = view.groupby(view["District"].map(groups.base)).size().reset_index(name="Companies")
        bars = alt.Chart(counts).mark_bar(
            color=THEMES[theme_name()]["primaryColor"]).encode(
            x=alt.X("Companies:Q", title=None, scale=alt.Scale(domainMin=0),
                    axis=alt.Axis(tickMinStep=1, format="d")),
            y=alt.Y("District:N", title=None, sort=groups.DISTRICTS),
            tooltip=["District", "Companies"])
        st.altair_chart(bars.properties(height=40 + (45 if len(counts) < 5 else 26) * len(counts)), width="stretch")
    if shown("list"):
        st.caption(f"Showing {len(view):,} of {len(df):,} companies · "
                   f"⭐ {int(df['⭐'].sum()):,} bookmarked")
        legend = [f"{ind.COLOURS[i][0]} {name}"
                  for i, name in enumerate(en.highlighted())]
        if legend:
            st.caption("At the top: " + " · ".join(legend))
        bookmark_table(view)
        st.download_button("⬇ Download this list", data=lambda: to_excel(view),
                           file_name="Companies_list.xlsx",
                           mime="application/vnd.openxmlformats-officedocument"
                                ".spreadsheetml.sheet")


def months_section():
    st.subheader("Files already checked")
    if not store.is_configured():
        st.caption("This needs the Google Sheet. See Settings.")
        return
    if not files_done:
        st.caption("Nothing saved yet. Files appear here once they are checked.")
        return

    order = sorted(files_done.values(), key=lambda r: (r[1], r[0]), reverse=True)
    st.dataframe(
        [{"Month": month_name(r[1]),
          "Status": "✅ Complete" if r[7] == "Complete" else "⏳ Not finished",
          "Checked": f"{r[3]} of {r[2]}", "Coastal": r[4], "File": r[0],
          "No address": r[5], "Last updated": r[8]} for r in order],
        hide_index=True, width="stretch")


def file_section():
    if running and job:
        with st.container(border=True):
            running_section()
    elif job:
        with st.container(border=True):
            stopped_section()
        with st.expander("＋ Check another file"):
            upload_section()
    else:
        with st.container(border=True):
            upload_section()
        st.caption("Continuing an unfinished file? Upload its latest results Excel, "
                   "from your email or downloads.")


with page:
    companies_on = shown("chart") or shown("list")
    if companies_on or shown("months"):
        # The file on the left, what has been found on the right
        left_side, right_side = st.columns([2, 3], gap="large")
        with left_side:
            file_section()
            if shown("months") and companies_on:
                months_section()
        with right_side:
            if companies_on:
                companies_section()
            else:
                months_section()
    else:
        with narrow():
            file_section()


# ---------------------------------------------------------------- settings
def save_theme():
    change_settings(theme=ss.theme_choice)


def save_sections():
    change_settings(sections=[k for k in SECTIONS if ss.get(f"section_{k}")])


def save_highlight():
    change_settings(highlight=list(ss.highlight_choice))


def add_email():
    address = ss.new_email.strip()
    current = notifier.recipients()
    if not re.fullmatch(r"[^@\s,;<>\"]+@[^@\s,;<>\"]+\.[A-Za-z]{2,}", address):
        ss.email_note = ("error", "That doesn't look like an email address.")
    elif address.lower() in [a.lower() for a in current]:
        ss.email_note = ("info", f"{address} is already on the list.")
    elif len(current) >= 10:
        ss.email_note = ("error", "The list can have up to 10 addresses.")
    else:
        change_settings(emails=current + [address])
        ss.email_note = ("success", f"{address} was added.")
        ss.new_email = ""


def remove_email(address):
    change_settings(emails=[a for a in notifier.recipients() if a != address])
    ss.email_note = ("success", f"{address} was removed.")


def email_settings():
    st.subheader("Email")
    if not notifier.sender_ready():
        st.info("Email is not set up. The owner can add EMAIL_FROM and "
                "EMAIL_APP_PASSWORD to the app's secrets in Streamlit.")
        return
    st.write("These people get the Excel when a file finishes or pauses, and a "
             f"backup every {en.BACKUP_EVERY} companies.")
    people = notifier.recipients()
    for i, address in enumerate(people):
        c1, c2 = st.columns([4, 1], vertical_alignment="center")
        c1.markdown(f"✉️ `{address}`")
        c2.button("Remove", key=f"remove_{i}", on_click=remove_email, args=(address,),
                  width="stretch")
    if not people:
        st.warning("Nobody is on the list, so no emails are sent.")
    c1, c2 = st.columns([4, 1], vertical_alignment="bottom")
    c1.text_input("Add an email address", key="new_email",
                  placeholder="name@example.com")
    c2.button("Add", on_click=add_email, width="stretch")
    note = ss.pop("email_note", None)
    if note:
        getattr(st, note[0])(note[1])
    if people and st.button("Send a test email to everyone on the list"):
        try:
            notifier.send_test()
            st.success("Sent. Check the inbox, and the spam folder too.")
        except Exception as e:
            st.error(notifier.explain(e))


def credit_settings():
    if not cc.apify_token():
        return
    st.subheader("Apify credit")
    line = credit_line()
    if line:
        st.write(line)
        st.caption("If it runs out during a file, the app pauses and emails the results "
                   "so far. After the renewal date, open the app and press Resume, or "
                   "upload the last results Excel if the file is no longer there.")
    else:
        st.warning("The credit could not be read. See Billing at console.apify.com.")
    if st.button("Refresh the balance"):
        credit.clear()
        st.rerun()


def sheet_settings():
    st.subheader("Google Sheet")
    if not store.is_configured():
        st.info("Not set up. Without it, the app forgets checked companies and these "
                "settings when it restarts. The owner can add SHEET_URL and "
                "SHEET_KEY to the app's secrets in Streamlit.")
        return
    info = en.sheet_info()
    st.write("Checked companies and these settings are saved in your Google Sheet, "
             "so they are kept even if the app restarts.")
    if info:
        st.write(f"Companies in the sheet when last read: **{info.get('count', 0):,}**")
    c1, c2 = st.columns(2)
    c1.button("Sync now", on_click=set_action, args=("sync",), disabled=running,
              help="Checks the connection and saves anything still waiting",
              width="stretch")
    if str(info.get("url", "")).startswith("https://docs.google.com/"):
        c2.link_button("Open the Google Sheet ↗", info["url"], width="stretch")


with settings_page:
    left_side, right_side = st.columns(2, gap="large")
    with left_side:
        guide.show()
        st.subheader("Colours")
        ss.theme_choice = theme_name()
        st.radio("Colours", list(THEMES), key="theme_choice", on_change=save_theme,
                 horizontal=True, label_visibility="collapsed")
        st.subheader("Show on the main page")
        st.caption("Uploading, progress and downloading are always shown.")
        for key, (label, about) in SECTIONS.items():
            ss[f"section_{key}"] = shown(key)
            st.toggle(label, key=f"section_{key}", help=about, on_change=save_sections)
        st.subheader("Highlighted industries")
        st.caption("Shown in colour at the top of the company list and the Excel, in "
                   "the order you pick them.")
        ss.highlight_choice = en.highlighted()
        st.multiselect("Highlighted industries", ind.CHOICES, key="highlight_choice",
                       max_selections=len(ind.COLOURS), on_change=save_highlight,
                       placeholder="No industries highlighted",
                       label_visibility="collapsed")
        if running or not job or job["pending"]:
            excel_options()  # shown next to the download button once finished
    with right_side:
        credit_settings()
        email_settings()
        sheet_settings()
        st.caption("Changes on this page save straight away and apply to everyone who "
                   "uses the app.")
