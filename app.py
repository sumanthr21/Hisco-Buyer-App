"""Hisco Buyer report updater - Streamlit app.

Daily use: upload the latest master report + today's EOD file -> download the updated master.
"""
import datetime as dt
import hashlib

import pandas as pd
import streamlit as st

import buyer_updater as B
import config

st.set_page_config(page_title="Hisco Buyer report", page_icon="📦", layout="wide")


def password_ok() -> bool:
    """Optional password: add APP_PASSWORD to the app's Secrets to switch it on."""
    try:
        secret = st.secrets.get("APP_PASSWORD")
    except Exception:  # noqa: BLE001  (no secrets file locally)
        secret = None
    if not secret or st.session_state.get("authed"):
        return True
    pw = st.text_input("Password", type="password")
    if pw and pw == secret:
        st.session_state["authed"] = True
        st.rerun()
    elif pw:
        st.error("Wrong password.")
    return False


@st.cache_data(show_spinner=False)
def master_rows_on(master: bytes, serial: int) -> int:
    B.check_master(master)
    return B.rows_already_present(master, B.serial_to_date(serial))


@st.cache_data(show_spinner=False)
def dashboard_tasks(master: bytes, serial: int):
    return B.load_dashboard_tasks(master, B.serial_to_date(serial))


@st.cache_data(show_spinner=False)
def parse(data: bytes, name: str):
    return B.parse_eod(data, name)


st.title("📦 Test Equity OS - Hisco Buyer report")
st.caption("Upload the latest master report and the buyer's EOD. The app adds the rows to the master and gives you "
           "the updated workbook - charts, formulas and formatting untouched.")
if not password_ok():
    st.stop()

st.subheader("1. Master report")
master_file = st.file_uploader("Latest 'Test Equity - OS - Hisco Buyer' workbook (.xlsx)", type=["xlsx"], key="master")
st.subheader("2. EOD file")
eod_files = st.file_uploader("Buyer's EOD workbook", type=["xlsx"], accept_multiple_files=True, key="eods")

if not master_file or not eod_files:
    st.info("Upload the master report and the EOD file to continue.")
    st.stop()

results = [parse(f.getvalue(), f.name) for f in eod_files]
summary = pd.DataFrame([{
    "File": r.filename, "Rows to add": len(r.rows), "Blank pre-dated rows ignored": r.skipped_blank,
    "Status": "❌ error" if r.errors else ("⚠️ check" if r.warnings else "✅ ok"),
} for r in results])
st.dataframe(summary, hide_index=True, use_container_width=True)
for r in results:
    for e in r.errors:
        st.error(f"**{r.filename}**: {e}")
    for w in r.warnings:
        st.warning(f"**{r.filename}**: {w}")
good = [r for r in results if not r.errors]
if not good:
    st.stop()
rows = [x for r in good for x in r.rows]

st.subheader("3. Report date")
report_date = st.date_input("Date to report", value=B.modal_date(good) or dt.date.today(), format="MM/DD/YYYY")
st.caption(f"Rows are booked to **{config.DEFAULT_AGENT}**, week label **{B.week_label(report_date)}**.")

try:
    already = master_rows_on(master_file.getvalue(), B.to_serial(report_date))
except ValueError as e:
    st.error(str(e))
    st.stop()
allow = True
if already:
    st.error(f"The master already has **{already} rows** dated {report_date:%d-%b-%Y}. "
             "Adding the EOD again would double-count them.")
    allow = st.checkbox("I understand - add them anyway")

# Make every Task match a dashboard label (e.g. "Vendor reply" -> "Vendor Replies") so the dashboard counts it
canon = dashboard_tasks(master_file.getvalue(), B.to_serial(report_date))
rows, changes, unknown = B.normalize_tasks(rows, canon)
if changes:
    st.info("Task names matched to the dashboard:\n\n" + "\n".join(
        f"- \u201c{a}\u201d \u2192 **{b}** ({n} row{'s' if n != 1 else ''}, {how})" for a, b, how, n in changes))
for t, n in unknown:
    st.warning(f"Task \u201c{t}\u201d ({n} row{'s' if n != 1 else ''}) is not on the dashboard, so it will not be "
               "counted there. Check the spelling in the EOD, or add the task to the dashboard.")

st.subheader("4. Preview of rows to add")
cols = ["Date", "Task", "Vendor Name", "PO Number", "Item", "Status", "Ship date", "Comments"]
df = pd.DataFrame([{c: r.get(c) for c in cols} for r in rows])
for c in ("Date", "Ship date"):
    df[c] = pd.to_datetime(df[c], errors="coerce").dt.date
c1, c2 = st.columns(2)
with c1:
    st.markdown("**Rows by task**")
    st.dataframe(df["Task"].value_counts().rename("Rows").to_frame(), use_container_width=True)
with c2:
    st.markdown("**Rows by status**")
    st.dataframe(df["Status"].value_counts().rename("Rows").to_frame(), use_container_width=True)
with st.expander(f"Show all {len(df)} rows"):
    st.dataframe(df, hide_index=True, use_container_width=True)

st.subheader("5. Update the report")
key = hashlib.md5(master_file.getvalue()[:4096] + b"".join(f.getvalue() for f in eod_files)
                  + str(report_date).encode()).hexdigest()
if st.button("Update report", type="primary", disabled=not allow):
    with st.spinner("Updating the workbook (about 10 seconds)..."):
        try:
            out = B.append_rows(master_file.getvalue(), rows, report_date)
            st.session_state["result"] = (key, out, B.output_filename(master_file.name, report_date))
        except ValueError as e:
            st.session_state.pop("result", None)
            st.error(str(e))

res = st.session_state.get("result")
if res and res[0] == key:
    _, out, fname = res
    st.success(f"Added {out.rows_added} rows (sheet rows {out.first_row}-{out.last_row}) and set the report date "
               f"on '{out.month_sheet}' to {out.report_date:%d-%b-%Y}.")
    st.download_button("⬇️ Download updated report", data=out.data, file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Open it in Excel: formulas recalculate and pivot tables refresh automatically on opening. "
               "Viewers that do not recalculate (some previewers) may show yesterday's totals.")
