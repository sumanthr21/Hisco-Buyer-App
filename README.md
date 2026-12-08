# Test Equity OS - Hisco Buyer report updater

Upload the latest master report + the buyer's EOD file, click **Update report**, download the updated master.
No more copy-paste by MIS.

## Daily routine
1. Open the app (your Streamlit link).
2. Upload yesterday's master `Test Equity - OS - Hisco Buyer <date>.xlsx` and today's `BUYER EOD (HISCO).xlsx`.
3. Check the preview, click **Update report**, download the file, send it to the Manager.

The app refuses to double-add a day: if the master already has rows for that date it warns you.

## What the app changes in the master
* Appends one row per filled-in EOD line to the bottom of the **Data** sheet
  (Month, Date, Week, Name, Task, Vendor Name, PO Number, Item, Status, Ship date, Comments).
* Sets the report date in **B6** of the month sheet (e.g. `Dec'26`).
* Nothing else is touched - all charts, pivots, dropdowns and formulas stay exactly as they were.
  Excel recalculates every summary (Daily, Weekly, month sheets, charts) when the file is opened.

EOD mapping: Task→Task, Vendor→Vendor Name, PO #→PO Number, PART#→Item, STATUS→Status, Ship date→Ship date,
Comments→Comments. Rows that only contain a pre-filled date are ignored. Name is `DEFAULT_AGENT` in `config.py`;
Location and Description stay blank (as in the existing rows). Week = "Week N" with the same rule the master uses.

## One-time setup
### 1. Put the code on GitHub (private repository)
```bash
cd hisco-buyer-report-automation
git init
git add .
git commit -m "Hisco Buyer report updater"
git branch -M main
git remote add origin https://github.com/<your-account>/hisco-buyer-report.git
git push -u origin main
```
(Create the empty **private** repo on github.com first. `.gitignore` already keeps every `.xlsx` out of Git.)

### 2. Deploy on Streamlit Community Cloud
1. Go to share.streamlit.io and sign in with GitHub.
2. **Create app** -> pick the repo, branch `main`, main file `app.py` -> **Deploy**.
3. App **Settings -> Secrets**: add `APP_PASSWORD = "choose-a-password"` (the app then asks for it).
4. App **Settings -> Sharing**: restrict viewing to your team's e-mail addresses.

### Run locally instead (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Task names are matched to the dashboard
The dashboard counts each task by its label (e.g. **Vendor Replies**). If the agent types something different
such as "Vendor reply", the app rewrites it to the dashboard label before adding it, and tells you what it changed
(you will see a blue note in step 4). Upper/lower case and extra spaces never matter. A task that matches nothing on
the dashboard still gets added, but the app shows a warning because the dashboard will not count it.
The labels are read from the month sheet itself (column A, between "Task" and "Total"), so a new dashboard task is
picked up automatically. To teach the app another wording, add it to `TASK_ALIASES` in `config.py`.

## When something changes
| Situation | What to do |
|---|---|
| New month | In the master, copy last month's sheet, rename it (e.g. `Jan'27`), update the month label on `Weekly` (A1) and the first date on `Daily` (A3). The app will say so if the month sheet is missing. |
| Different buyer | Change `DEFAULT_AGENT` in `config.py` (must match the name in the month sheet header, cell B7). |
| New status in the dropdown | Add it to `STATUSES` in `config.py` (only affects warnings). |

## Good to know
* Keep using the **latest** master each day - the app adds to whatever you upload.
* New rows are stored as inline text (Excel converts them when you next save). Conditional-format colours and the
  autofilter range in the Data sheet only cover the rows that existed before; the summaries do not depend on them.
* Customer data never goes to GitHub; files are processed in memory only.

## Tested against your real files
The 78 rows of the 4-Dec EOD were rebuilt on top of a copy of the master with the 4-Dec rows removed: the result
matched the real master cell for cell (0 differences). Dec'26, Weekly and Monthly Comparison recalculated to the
same numbers, and every chart, pivot and other sheet in the file is byte-for-byte unchanged.
Unit tests: `python -m pytest tests`.
