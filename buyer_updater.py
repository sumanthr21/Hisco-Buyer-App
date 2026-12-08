"""
Core engine for the Test Equity OS - Hisco Buyer report automation.

How the master report works
---------------------------
Every summary (month sheets such as Dec'26, Daily, Weekly, charts) is a COUNTIFS formula over ONE
raw-data sheet called "Data". So "updating the report" means:
  1. append the buyer's EOD rows to the bottom of the "Data" sheet, and
  2. move the report date (cell B6) on the current month sheet to the EOD date.
Excel recalculates everything else when the file is opened.

Why the workbook XML is edited directly
---------------------------------------
The master holds 70+ chart parts, pivot tables and data-validation lists. A normal library
(openpyxl / pandas) silently drops those on save. Appending rows straight into the sheet XML
keeps every chart, format and formula exactly as it was.
"""
from __future__ import annotations

import datetime as dt
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, unescape
import difflib

import openpyxl

import config

EPOCH = dt.datetime(1899, 12, 30)
MONTHS = {m: i + 1 for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"])}
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"


# --------------------------------------------------------------------------- helpers
def to_serial(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m-%d-%Y", "%d-%b-%Y", "%m/%d/%y"):
        try:
            return (dt.datetime.strptime(s, fmt) - EPOCH).days
        except ValueError:
            pass
    return None


def serial_to_date(n) -> dt.date:
    return (EPOCH + dt.timedelta(days=int(n))).date()


def week_label(d: dt.date) -> str:
    """'Week N' as the master labels it: Monday-Sunday weeks; Week 1 is the week containing the first
    weekday (Mon-Fri) of the month. (Same rule that reproduces every existing date/week pair in the
    Hisco Quote master; Dec 4 2026 -> Week 1 matches this master too.)"""
    fw = d.replace(day=1)
    while fw.weekday() >= 5:
        fw += dt.timedelta(days=1)
    week1_monday = fw - dt.timedelta(days=fw.weekday())
    return f"Week {(d - week1_monday).days // 7 + 1}"


def col_letter(i: int) -> str:
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _clean(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def _keep(v):
    """Like _clean but keeps text exactly as typed (only an all-blank string becomes None)."""
    if isinstance(v, str):
        return v if v.strip() else None
    return _clean(v)


# --------------------------------------------------------------------------- EOD parsing
@dataclass
class EodResult:
    filename: str
    rows: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    skipped_blank: int = 0

    @property
    def counts(self) -> dict:
        return dict(Counter(r["Task"] for r in self.rows))


EOD_HEADERS = {  # EOD header (lower-case) -> master column
    "task": "Task", "vendor": "Vendor Name", "vendor name": "Vendor Name",
    "po #": "PO Number", "po number": "PO Number", "po": "PO Number",
    "part#": "Item", "part #": "Item", "item": "Item",
    "status": "Status", "ship date": "Ship date", "comments": "Comments", "comment": "Comments",
}


def parse_eod(data: bytes, filename: str) -> EodResult:
    """Read the buyer's EOD (first sheet with a 'Date' header). Rows that only carry a pre-filled date are ignored."""
    res = EodResult(filename=filename)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = None
        for cand in wb.worksheets:
            first = next(cand.iter_rows(min_row=1, max_row=1, values_only=True), None)
            if first and str(first[0]).strip().lower() == "date":
                ws, header = cand, [str(c).strip().lower() if c is not None else "" for c in first]
                break
        if ws is None:
            res.errors.append("No sheet with a 'Date' header in row 1 was found.")
            return res
        raw = [list(r) for r in ws.iter_rows(min_row=2, values_only=True)]
    except Exception as e:  # noqa: BLE001
        res.errors.append(f"Could not open file: {e}")
        return res

    col_of = {EOD_HEADERS[h]: i for i, h in enumerate(header) if h in EOD_HEADERS}
    for need in ("Task", "Vendor Name", "PO Number", "Status"):
        if need not in col_of:
            res.errors.append(f"Column for '{need}' not found in the header row ({', '.join(h for h in header if h)}).")
    if res.errors:
        return res

    for r in raw:
        r = r + [None] * (len(header) - len(r))
        # Item and Comments are kept exactly as typed (the master keeps e.g. a trailing space);
        # the fields the report counts on (task, vendor, PO, status) are trimmed.
        content = {m: (_keep(r[i]) if m in ("Item", "Comments") else _clean(r[i])) for m, i in col_of.items()}
        if not any(content.values()):
            if r[0] is not None:
                res.skipped_blank += 1
            continue
        res.rows.append({"Date": r[0], "Name": config.DEFAULT_AGENT, **content})

    if not res.rows:
        res.errors.append("No filled-in rows found.")
        return res

    nodate = sum(1 for r in res.rows if to_serial(r["Date"]) is None)
    if nodate:
        res.warnings.append(f"{nodate} row(s) have no Date - they will use the report date chosen below.")
    dates = {to_serial(r["Date"]) for r in res.rows if to_serial(r["Date"])}
    if len(dates) > 1:
        res.warnings.append("The file contains more than one date: " +
                            ", ".join(f"{serial_to_date(d):%d-%b}" for d in sorted(dates)))
    for col in ("Task", "Vendor Name", "PO Number", "Status"):
        n = sum(1 for r in res.rows if not r.get(col))
        if n:
            res.warnings.append(f"{n} row(s) have no {col}.")
    odd = {str(r["Status"]) for r in res.rows
           if r.get("Status") and str(r["Status"]).strip().lower() not in config.STATUSES}
    if odd:
        res.warnings.append(f"Status value(s) outside the master's dropdown: {', '.join(sorted(odd))}")
    return res


def modal_date(results: list[EodResult]) -> dt.date | None:
    ds = [to_serial(r["Date"]) for res in results for r in res.rows if to_serial(r["Date"])]
    return serial_to_date(Counter(ds).most_common(1)[0][0]) if ds else None



# --------------------------------------------------------------------------- task names -> dashboard labels
def _norm_key(t) -> str:
    return re.sub(r"\s+", " ", str(t).strip().lower())


def load_dashboard_tasks(master: bytes, report_date: dt.date) -> list[str]:
    """Task labels the month sheet counts (column A, from the 'Task' header down to 'Total')."""
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    sheet = find_month_sheet(parts, report_date)
    if sheet is None:
        return []
    return _dashboard_tasks(zin, parts[sheet])


def _dashboard_tasks(zin: zipfile.ZipFile, month_part: str) -> list[str]:
    mxml = zin.read(month_part)
    sis = re.findall(rb"<si>(.*?)</si>", zin.read("xl/sharedStrings.xml"), flags=re.S)
    labels, started = [], False
    for m in re.finditer(rb'<c r="A(\d+)"[^>]*t="s"[^>]*><v>(\d+)</v></c>', mxml):
        i = int(m.group(2))
        raw = b"".join(re.findall(rb"<t[^>]*>(.*?)</t>", sis[i], flags=re.S)).decode("utf8")
        t = unescape(raw).strip()
        if not started:
            started = t.lower() == "task"
            continue
        if t.lower() == "total":
            break
        labels.append(t)
    return labels


def normalize_tasks(rows: list[dict], canon: list[str]):
    """Rewrite each row's Task to the dashboard label so the dashboard counts it.

    Returns (new_rows, changes, unknown):
      changes  - [(typed, dashboard_label, how, n_rows)] where the wording really changed
                 (how = 'alias' or 'similar spelling'); upper/lower-case-only fixes are silent
      unknown  - [(typed, n_rows)] tasks that match nothing on the dashboard (rows are still added)
    """
    lookup = {_norm_key(c): c for c in canon}
    for alias, target in config.TASK_ALIASES.items():
        if _norm_key(target) in lookup:
            lookup.setdefault(_norm_key(alias), lookup[_norm_key(target)])
    changes: Counter = Counter()
    unknown: Counter = Counter()
    out = []
    for r in rows:
        raw = r.get("Task")
        new = dict(r)
        if raw and canon:
            key = _norm_key(raw)
            if key in lookup:
                label = lookup[key]
                if key not in {_norm_key(c) for c in canon}:
                    changes[(str(raw).strip(), label, "alias")] += 1
            else:
                close = difflib.get_close_matches(key, list({_norm_key(c) for c in canon}), n=1, cutoff=0.8)
                if close:
                    label = lookup[close[0]]
                    changes[(str(raw).strip(), label, "similar spelling")] += 1
                else:
                    label = str(raw).strip()
                    unknown[label] += 1
            new["Task"] = label
        out.append(new)
    return (out, [(a, b, h, n) for (a, b, h), n in changes.items()], list(unknown.items()))

# --------------------------------------------------------------------------- workbook plumbing
def _sheet_parts(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = {r.attrib["Id"]: r.attrib["Target"] for r in rels.iter(f"{NS_PKG}Relationship")}
    out = {}
    for s in wb.iter(f"{NS_MAIN}sheet"):
        t = target[s.attrib[f"{NS_REL}id"]]
        out[s.attrib["name"]] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def find_month_sheet(names, d: dt.date) -> str | None:
    """Month sheets are named like Dec'26, July'26, Sep'26 (also accepts a 4-digit year)."""
    for n in names:
        m = re.match(r"^([A-Za-z]+)'(\d{2}|\d{4})$", n)
        if not m or MONTHS.get(m.group(1)[:3].lower()) != d.month:
            continue
        y = int(m.group(2))
        if (y if y > 99 else 2000 + y) == d.year:
            return n
    return None


def check_master(master: bytes) -> None:
    try:
        parts = _sheet_parts(zipfile.ZipFile(io.BytesIO(master)))
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"This does not look like an .xlsx workbook ({e}).") from e
    if config.DATA_SHEET not in parts:
        if "Quote" in parts and "Weekly" in parts:
            raise ValueError("This looks like the Hisco Quote report, not the Hisco Buyer report. "
                             "Use the Hisco Quotes app for it.")
        raise ValueError(f"No '{config.DATA_SHEET}' sheet found - this is not the Hisco Buyer master report.")


def rows_already_present(master: bytes, d: dt.date) -> int:
    """How many rows of the data sheet already carry this date (guards against uploading an EOD twice)."""
    zf = zipfile.ZipFile(io.BytesIO(master))
    xml = zf.read(_sheet_parts(zf)[config.DATA_SHEET])
    return len(re.findall(rb'<c r="B\d+"(?: s="\d+")?><v>%d</v></c>' % to_serial(d), xml))


def _inline(ref, style, text):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _num(ref, style, n):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s}><v>{n}</v></c>'


def _blank(ref, style):
    return f'<c r="{ref}" s="{style}"/>' if style else ""


def build_cells(row: dict, month: str, report_date: dt.date) -> list:
    """One (kind, value) per master column (A..M); kind in {'s','n',None}."""
    ds = to_serial(row.get("Date")) or to_serial(report_date)
    d = serial_to_date(ds)

    def val(v):
        if v is None:
            return (None, None)
        if isinstance(v, (dt.datetime, dt.date)):
            return ("n", to_serial(v))
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return ("n", int(v)) if float(v).is_integer() else ("n", v)
        return ("s", str(v))

    ship = row.get("Ship date")
    if isinstance(ship, str) and to_serial(ship) is not None:
        ship = to_serial(ship)
    return [
        ("s", month), ("n", ds), ("s", week_label(d)), (None, None),      # Month, Date, Week, Location
        ("s", row.get("Name")), val(row.get("Task")), val(row.get("Vendor Name")),
        val(row.get("PO Number")), val(row.get("Item")), val(row.get("Status")),
        val(ship), (None, None), val(row.get("Comments")),                # Ship date, Description, Comments
    ]


@dataclass
class UpdateResult:
    data: bytes
    rows_added: int
    first_row: int
    last_row: int
    month_sheet: str
    report_date: dt.date


def _learn_styles(tail_rows) -> tuple[dict, dict]:
    """Most common style per column for cells that hold a value, and for empty cells."""
    val: dict[str, Counter] = {}
    empty: dict[str, Counter] = {}
    for m in tail_rows:
        for col, st, body in re.findall(rb'<c r="([A-Z]+)\d+"(?: s="(\d+)")?[^>]*?(/>|>)', m.group(3)):
            target = empty if body == b"/>" else val
            target.setdefault(col.decode(), Counter())[st.decode() if st else None] += 1
    top = lambda d: {c: n.most_common(1)[0][0] for c, n in d.items()}  # noqa: E731
    return top(val), top(empty)


def append_rows(master: bytes, rows: list[dict], report_date: dt.date) -> UpdateResult:
    """Append rows to the Data sheet, move B6 on the month sheet, return the new workbook bytes."""
    if not rows:
        raise ValueError("Nothing to append.")
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    if config.DATA_SHEET not in parts:
        raise ValueError(f"No '{config.DATA_SHEET}' sheet found - wrong master file?")
    data_part = parts[config.DATA_SHEET]
    xml = zin.read(data_part)

    month_sheet = find_month_sheet(parts, report_date)
    if month_sheet is None:
        raise ValueError(f"The master has no month sheet for {report_date:%B %Y}. Create it first (copy last "
                         f"month's sheet and rename it, e.g. {report_date.strftime('%b')}'{report_date:%y}), "
                         "then run again.")

    rows, _, _ = normalize_tasks(rows, _dashboard_tasks(zin, parts[month_sheet]))

    end = xml.rfind(b"</sheetData>")
    tail = xml[max(0, end - 150000):end]
    matches = list(re.finditer(rb'<row r="(\d+)"([^>]*)>(.*?)</row>', tail, flags=re.S))
    if len(matches) < 3:
        raise ValueError("Could not read the last rows of the data sheet.")
    last = matches[-1]
    last_row = int(last.group(1))
    ncols = len(config.MASTER_COLUMNS)
    row_attrs = re.sub(r'spans="[^"]*"', f'spans="1:{ncols}"', last.group(2).decode())
    val_style, empty_style = _learn_styles(matches[1:])

    add = []
    for n, row in enumerate(rows, start=1):
        r = last_row + n
        cells = []
        for ci, (kind, v) in enumerate(build_cells(row, month_sheet, report_date)):
            col = col_letter(ci)
            ref = f"{col}{r}"
            if kind == "s" and v not in (None, ""):
                cells.append(_inline(ref, val_style.get(col), v))
            elif kind == "n" and v is not None:
                cells.append(_num(ref, val_style.get(col), v))
            else:
                cells.append(_blank(ref, empty_style.get(col, val_style.get(col))))
        add.append(f'<row r="{r}"{row_attrs}>{"".join(cells)}</row>')
    new_last = last_row + len(rows)
    new_xml = xml[:end] + "".join(add).encode("utf8") + xml[end:]
    new_xml = re.sub(rb'<dimension ref="A1:([A-Z]+)\d+"/>',
                     lambda m: b'<dimension ref="A1:' + m.group(1) + str(new_last).encode() + b'"/>', new_xml, count=1)

    mpart = parts[month_sheet]
    mxml = zin.read(mpart)
    cell = config.MONTH_SHEET_DATE_CELL.encode()
    pat = re.compile(rb'(<c r="%s"[^>]*>)<v>[\d.]+</v>(</c>)' % cell)
    if not pat.search(mxml):
        raise ValueError(f"Cell {config.MONTH_SHEET_DATE_CELL} on '{month_sheet}' is not a plain date value as expected.")
    new_m = pat.sub(lambda m: m.group(1) + b"<v>%d</v>" % to_serial(report_date) + m.group(2), mxml, count=1)

    replace = {data_part: new_xml, mpart: new_m}
    wxml = zin.read("xl/workbook.xml")
    if b"fullCalcOnLoad" not in wxml:
        if re.search(rb"<calcPr", wxml):
            wxml = re.sub(rb"<calcPr([^>]*?)/>", rb'<calcPr\1 fullCalcOnLoad="1"/>', wxml, count=1)
        else:
            wxml = wxml.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>')
    replace["xl/workbook.xml"] = wxml
    for info in zin.infolist():
        if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", info.filename):
            pc = zin.read(info.filename)
            if b"refreshOnLoad" not in pc:
                replace[info.filename] = pc.replace(b"<pivotCacheDefinition ", b'<pivotCacheDefinition refreshOnLoad="1" ', 1)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in zin.infolist():
            content = replace.get(info.filename)
            if content is None:
                content = zin.read(info.filename)
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, content)
    return UpdateResult(buf.getvalue(), len(rows), last_row + 1, new_last, month_sheet, report_date)


def output_filename(original: str, report_date: dt.date) -> str:
    """Test_Equity_-_OS_-_Hisco_Buyer_4-Dec-2026.xlsx -> same name with the new date."""
    stamp = f"{report_date.day}-{report_date.strftime('%b')}-{report_date.year}"
    if re.search(r"\d{1,2}-[A-Za-z]{3}-\d{4}", original):
        return re.sub(r"\d{1,2}-[A-Za-z]{3}-\d{4}", stamp, original)
    return f"{original.rsplit('.', 1)[0]}_{stamp}.xlsx"
