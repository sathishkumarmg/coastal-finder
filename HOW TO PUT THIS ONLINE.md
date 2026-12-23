Putting the Coastal Company Finder online (free, ~15 minutes)
You need: a free GitHub account and a free Streamlit account (sign in with GitHub).
Go to github.com -> New repository -> name it e.g. `coastal-finder`,
set it to Private -> Create.
Click "uploading an existing file" and drag in ALL files from this folder,
including the `.streamlit` folder (app.py, engine.py, coastal_companies.py,
notifier.py, requirements.txt, .streamlit/config.toml). Commit.
(Hidden folder tip: if `.streamlit` doesn't drag in, use "Add file > Create new file",
name it `.streamlit/config.toml` and paste its contents.)
Go to share.streamlit.io -> Create app -> pick the repo, branch `main`,
main file `app.py`.
Open "Advanced settings" -> Secrets, and paste (all lines at the top level):
APP_PASSWORD = "choose-a-password"
APIFY_TOKEN = "your Apify API token"
EMAIL_FROM = "sender@gmail.com"
EMAIL_APP_PASSWORD = "16-letter Google app password"
EMAIL_TO = "first@example.com, second@example.com"
APP_PASSWORD is required: without it the app stays locked.
The EMAIL lines are optional. EMAIL_APP_PASSWORD is not the normal Gmail
password; create it in the Google account (2-Step Verification must be on).
Never put these values in GitHub.
Deploy. In a minute you get a link like https://coastal-finder.streamlit.app
Share the link + password with the user.
Test it before sharing
Upload one month's file yourself. If the progress shows lookups working and
companies being found, you're good. If it stops with "site started blocking
requests", Zaubacorp is blocking the cloud server - see options below.
If the cloud version gets blocked
Run the same portal from your own PC (home/office internet is rarely blocked):
pip install -r requirements.txt
streamlit run app.py
Anyone on the same office Wi-Fi can open the "Network URL" it prints.
Or switch the lookup to a paid company-data API (only `lookup()` in
coastal_companies.py needs changing).
Good to know
Lookups run on the server, so the browser tab can be closed. A full month
takes roughly 30 to 60 minutes.
Free apps sleep after 12 hours without visitors, and saved progress can be
lost then. Results are emailed when a file finishes or pauses, with a backup
every 250 companies. Upload the latest results Excel to continue from it.
Do not update the code on GitHub during a run.
Companies only. LLPs are not checked.
