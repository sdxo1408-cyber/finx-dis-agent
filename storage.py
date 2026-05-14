import os
from datetime import datetime, timedelta
from openpyxl import load_workbook
from config import SHEETS_DIR


def get_yesterday_filename():
    yesterday = datetime.now() - timedelta(days=1)
    return os.path.join(SHEETS_DIR, yesterday.strftime("%d-%b-%Y-DIS.xlsx"))


def get_yesterday_closing():
    filepath = get_yesterday_filename()

    if not os.path.exists(filepath):
        print("No sheet found for yesterday. Starting fresh.")
        return None

    wb = load_workbook(filepath, data_only=True)
    ws = wb.active

    def safe(val):
        if val is None or val == 'NULL' or val == '—':
            return 0
        try:
            return float(val)
        except:
            return 0

    # ── Find Section F by scanning for its heading ──────────────────
    # Position-independent — works regardless of how many rows appear
    # above the snapshot section.
    snapshot_header_row = None
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "CLOSING STOCK SNAPSHOT" in cell.value:
                snapshot_header_row = cell.row
                break
        if snapshot_header_row:
            break

    if snapshot_header_row is None:
        print("⚠️  Could not find 'CLOSING STOCK SNAPSHOT' section. Starting fresh.")
        return None

    # ── Read all data rows after the header until the TOTAL row ─────
    # Label-based: builds a dict keyed by col A label.
    # Handles any number of items including dynamic extra cuts.
    closing = {}
    r = snapshot_header_row + 1

    while True:
        label = ws.cell(r, 1).value
        if label is None:
            break
        if isinstance(label, str) and label.upper().startswith("TOTAL"):
            break

        pcs_val = safe(ws.cell(r, 2).value)   # col B = pcs (Whole Birds only)
        kg_val  = safe(ws.cell(r, 3).value)    # col C = kg

        closing[label] = {
            "pcs": pcs_val,
            "kg":  kg_val,
        }
        r += 1

    print(f"✅ Yesterday's closing stock loaded from {filepath}")
    print(f"   (Section F at row {snapshot_header_row}, {len(closing)} item(s) found)")
    for label, vals in closing.items():
        print(f"   {label}: {vals['pcs']} pcs | {vals['kg']} kg")

    return closing
