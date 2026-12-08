import datetime as dt
import io
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
import buyer_updater as B  # noqa: E402


def test_week_label():
    assert B.week_label(dt.date(2026, 12, 4)) == "Week 1"    # Dec 1 is a Tuesday
    assert B.week_label(dt.date(2026, 12, 7)) == "Week 2"
    assert B.week_label(dt.date(2026, 8, 3)) == "Week 1"     # Aug 1-2 is a weekend


def test_month_sheet_and_filename():
    names = ["Dec'26", "July'26", "Weekly", "Data"]
    assert B.find_month_sheet(names, dt.date(2026, 12, 4)) == "Dec'26"
    assert B.find_month_sheet(names, dt.date(2026, 7, 9)) == "July'26"
    assert B.find_month_sheet(names, dt.date(2027, 1, 4)) is None
    assert B.output_filename("Test_Equity_-_OS_-_Hisco_Buyer_4-Dec-2026.xlsx", dt.date(2026, 12, 7)) == \
        "Test_Equity_-_OS_-_Hisco_Buyer_7-Dec-2026.xlsx"


def _eod(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Date", "Task", "Vendor", "PO #", "PART#", "STATUS", "Ship date", "Comments"])
    for r in rows:
        ws.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def test_parse_ignores_prefilled_dates_and_keeps_item_as_typed():
    d = dt.datetime(2026, 12, 4)
    data = _eod([
        [d, "Confirmation", "VALUTEK", "521176-00", None, "Updated", dt.datetime(2026, 12, 8), None],
        [d, "Discontinued Item", "AMERICAN HAKKO", "521179-00", "A1217 ", "Completed", None, None],
        [d, None, None, None, None, None, None, None],   # date-only row: ignored
    ])
    r = B.parse_eod(data, "BUYER_EOD.xlsx")
    assert not r.errors and len(r.rows) == 2 and r.skipped_blank == 1
    assert r.rows[1]["Item"] == "A1217 "
    assert r.rows[0]["Name"] == "Marycris Senton"
    cells = B.build_cells(r.rows[0], "Dec'26", dt.date(2026, 12, 4))
    assert cells[0] == ("s", "Dec'26") and cells[2] == ("s", "Week 1")
    assert cells[10] == ("n", B.to_serial(dt.datetime(2026, 12, 8)))


def test_missing_columns_is_an_error():
    wb = openpyxl.Workbook()
    wb.active.append(["Date", "Task"])
    b = io.BytesIO()
    wb.save(b)
    assert B.parse_eod(b.getvalue(), "x.xlsx").errors


CANON = ["Buying", "Past Due", "Vendor Replies", "Vendor Email", "Lead time review"]


def test_tasks_are_matched_to_dashboard_labels():
    rows = [{"Task": t} for t in
            ["Vendor reply", "Vendor Reply ", "vendor  REPLIES", "PAST DUE", "Vendor Repyl", "Brand New Task", "Buying"]]
    out, changes, unknown = B.normalize_tasks(rows, CANON)
    assert [r["Task"] for r in out] == [
        "Vendor Replies", "Vendor Replies", "Vendor Replies", "Past Due", "Vendor Replies", "Brand New Task", "Buying"]
    assert ("Vendor reply", "Vendor Replies", "alias", 1) in changes
    assert unknown == [("Brand New Task", 1)]
    # upper/lower-case-only fixes are silent
    assert all(a.lower() != "past due" for a, *_ in changes)
