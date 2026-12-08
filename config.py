"""Settings you may need to edit. Everything else lives in buyer_updater.py."""

# The EOD file has no name column, so every row is booked to this person (the name the master uses).
# If the buyer changes, change it here - and make sure the same name is in the month sheet header (cell B7).
DEFAULT_AGENT = "Marycris Senton"

# Name of the raw-data sheet inside the master workbook
DATA_SHEET = "Data"

# Column layout of the raw-data sheet (A..M)
MASTER_COLUMNS = [
    "Month", "Date", "Week", "Location", "Name", "Task", "Vendor Name", "PO Number",
    "Item", "Status", "Ship date", "Description", "Comments",
]

# Cell on each month sheet (e.g. Dec'26) that holds the report date the daily table counts for
MONTH_SHEET_DATE_CELL = "B6"

# Status values the master's dropdown allows (used only to show warnings, never to block)
STATUSES = {"follow up sent", "updated", "completed", "in progress", "cancelled", "ordered"}

# Task names agents type that differ from the dashboard label (lower-case alias -> dashboard label).
# The app also matches ignoring upper/lower case and extra spaces, and offers a close-spelling match;
# the dashboard labels themselves are read from the month sheet (column A, between "Task" and "Total").
TASK_ALIASES = {
    "vendor reply": "Vendor Replies",
    "vendor replies": "Vendor Replies",
    "vendor replys": "Vendor Replies",
    "vendor replied": "Vendor Replies",
    "vendor response": "Vendor Replies",
    "vendor responses": "Vendor Replies",
    "vendors reply": "Vendor Replies",
    "vendors replies": "Vendor Replies",
}
