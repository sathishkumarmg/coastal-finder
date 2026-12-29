"""The app guide shown on the Settings page. Plain text only: edit it freely.
Write a dollar sign as \\$ so it is not read as a formula."""
import streamlit as st

HOW_TO = """
1. **Download the monthly file** from the MCA website. The link is on the
   **Check a file** page.
2. **Upload it** on the Check a file page. Don't rename it: the app recognises
   files by their name.
3. Press **Find coastal companies**. If there may not be enough credit, the app
   tells you first and waits for you to press **Start**.
4. **Wait for the email.** A month takes roughly 30 to 60 minutes. Once it says
   "Running on the server", you can close the tab or turn off your laptop.
5. **Get the results** from the email, or press **Download Excel** in the app.

**Which file to upload**

| You want to | Upload |
|---|---|
| Check a new month | The original MCA file |
| Continue an unfinished month | Its latest results Excel, from your email |
"""

EXAMPLE = """
This is the MCA report of 5 December 2026, which lists companies registered in
**November 2026**.

| Step | Companies | Cost |
|---|---|---|
| 1. All rows in the file | 29,596 | Free |
| 2. Keep companies with **KA** (Karnataka) in the CIN | 1,736 | Free |
| 3. Look up each address | 1,736 | Up to \\$5.21 |
| 4. Keep the PIN codes of the three coastal districts | About 50 to 60 (estimate) | Free |

**What happens with the free credit**

- The file needs a little more than the \\$5 that comes free each month, so the app
  asks before starting.
- It checks about 1,600 companies, then pauses and emails the results so far.
- After the credit renews, press **Resume** and it checks the rest, for about
  \\$0.45.

**Why every Karnataka company is looked up:** the MCA file has no addresses, so the
app can't tell which companies are coastal until it has looked them up.
"""

COST = """
- Each company looked up costs about **\\$0.003**, so 1,000 companies cost about \\$3.
- Apify's free plan gives **\\$5 a month**, enough for about 1,600 companies. Unused
  credit does not carry over.
- Your balance and renewal date are under **Apify credit**, on this page.
- A company already saved in the Google Sheet is **never paid for twice**.
- To check several months at once, Apify had a paid plan at \\$19 a month in December
  2026, enough for about 6,300 companies. See apify.com/pricing for today's price.
"""

RESULTS = """
| Sheet in the Excel | What it has |
|---|---|
| **Summary** | How many companies and highlighted industries each sheet has, and the totals |
| **Coastal and Coorg** | Dakshina Kannada, Udupi, Uttara Kannada and Coorg |
| **Belagavi and Dharwad** | These two districts |
| **Mysore Mandya and nearby** | Mysore, Mandya, Ramanagara and Chamarajanagar |
| **Shimoga and Davanagere** | These two districts |
| **Hassan and Tumkur** | These two districts |
| **Coastal Karnataka** | Companies in Dakshina Kannada, Udupi and Uttara Kannada |
| **Needs Manual Check** | No address was found. Press **Retry**, or look them up on the MCA website |
| **Not Coastal** | Karnataka companies outside the three districts |
| **Not Checked Yet** | Only in unfinished files: what is still left |

- After the Summary come the five **district sheets**, for daily use. The app needs the
  other sheets to continue a file, so don't delete them from a file you want to
  upload again.
- **For a month you already checked:** upload its original MCA file or its results
  Excel again. Companies saved in the Google Sheet are not paid for twice.
- A district marked **(check)** means the address is unclear, for example a district
  name with a PIN code from somewhere else. Look at it before using it.
- **Industry** is the broad type the company registered under. It may differ from
  what it really does.
- **Coloured rows** are the highlighted industries. They come first in the list and
  the Excel. Choose them under **Highlighted industries** on this page.
- **Email** and **Website** are empty for most new companies: our source rarely has
  them.
- Addresses come from a copy of the MCA register, not from MCA itself. Check
  important ones on the MCA website.
- **LLPs are not checked**, so coastal LLPs are not in the results.

**Searching and bookmarks:** switch on "Company list" under **Show on the main
page**. It has the same companies as the five district sheets, for every month.
Filter it by month, group, district or industry. **Download this list** gives an
Excel with the same sheets. Tick the ⭐ box to bookmark a company. Bookmarks are
shared by everyone who uses the app.
"""

PROBLEMS = """
| What you see | What to do |
|---|---|
| **"Not started yet"** | There may not be enough credit. Press **Start** to check as many as possible, or wait until it renews |
| **Paused: credit is used up** | Wait for the renewal date, then press **Resume**. It doesn't restart by itself |
| **Paused: Apify did not answer** | Try **Resume** again after a few minutes |
| **The app restarted during the run** | Press **Resume** |
| **Your file is gone** | Upload its latest results Excel. Companies already checked are not paid for again |
| **The app is asleep** | Normal after 12 hours without visitors. Press the wake-up button. Saved companies, bookmarks and settings come back |
| **No email arrived** | Check the spam folder, then send a test email from this page |
| **The Google Sheet is not saving** | Press **Sync now** on this page |

**During a run,** don't reboot the app or change its code on GitHub.
"""


def show():
    st.subheader("App guide")
    for title, text in (("📖 How to use the app", HOW_TO),
                        ("🧮 Example: one real month", EXAMPLE),
                        ("💳 Cost and free credit", COST),
                        ("📊 Understanding the results", RESULTS),
                        ("🛟 If something goes wrong", PROBLEMS)):
        with st.expander(title):
            st.markdown(text)
