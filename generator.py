from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
from config import SHEETS_DIR

# ── Colours ───────────────────────────────────────────────────────
NAVY      = "1A2744"
BLUE_HDR  = "2E4D8A"
BLUE_TOT  = "D6E4F7"
GREEN_TOT = "C6EFCE"
WHITE     = "FFFFFF"
STRIPE    = "F5F5F5"

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def sc(ws, row, col, value, bold=False, italic=False,
       fg="000000", bg=None, halign="left", num_fmt=None, size=11):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, italic=italic, size=size, color=fg, name="Arial")
    c.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=True)
    if bg:
        c.fill = PatternFill("solid", start_color=bg)
    if num_fmt:
        c.number_format = num_fmt
    c.border = thin_border()
    return c

def mrow(ws, row, cs, ce, text, bold=True, size=11, fg="FFFFFF", bg=BLUE_HDR):
    for c in range(cs, ce + 1):
        ws.cell(row, c).fill = PatternFill("solid", start_color=bg)
        ws.cell(row, c).border = thin_border()
    cell = ws.cell(row, cs, value=text)
    cell.font = Font(bold=bold, size=size, color=fg, name="Arial")
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(start_row=row, start_column=cs, end_row=row, end_column=ce)


def generate_dis(data, yesterday_closing=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Daily Income Sheet"

    for col, w in {1:38, 2:15, 3:15, 4:15, 5:18, 6:14}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 28

    ck       = data["chicken"]
    fi       = data["fish"]
    mu       = data["mutton"]
    rv       = data["revenue"]
    ex       = data["expenses"]
    date_str = data["date"]

    # Extra cuts from today's parsed input (new cuts with closing kg)
    extra_cuts_today = ck.get("extra_cuts", [])  # [{label, closing_kg, rate}]

    # Extra cuts carried forward from yesterday (any label not in the fixed 7)
    FIXED_LABELS = {
        "Whole Live Birds", "Boneless Chicken", "Bones & Paws",
        "Wings", "Full Broiler — Butchered Skinless",
        "Fish (Skinless Boneless)", "Mutton (Mix Cut)"
    }
    carried_extra = {}  # label -> {kg, rate}
    if yesterday_closing:
        for label, vals in yesterday_closing.items():
            if label not in FIXED_LABELS and vals["kg"] > 0:
                carried_extra[label] = vals

    # Merge: today's extra cuts take precedence; add any carried that aren't
    # already in today's closing (they'd be fully sold → show as 0)
    all_extra_labels = set(e["label"] for e in extra_cuts_today) | set(carried_extra.keys())

    # Build unified extra cuts list for closing snapshot
    # {label, closing_kg, opening_kg (from yesterday), rate}
    extra_cuts_full = []
    for label in sorted(all_extra_labels):
        today_entry  = next((e for e in extra_cuts_today if e["label"] == label), None)
        closing_kg   = today_entry["closing_kg"] if today_entry else 0.0
        opening_kg   = carried_extra[label]["kg"] if label in carried_extra else 0.0
        rate         = (today_entry.get("rate") or
                        (carried_extra[label].get("rate") if label in carried_extra else 0) or 0)
        extra_cuts_full.append({
            "label":      label,
            "opening_kg": opening_kg,
            "closing_kg": closing_kg,
            "rate":        rate,
        })

    # ── TITLE ─────────────────────────────────────────────────────
    mrow(ws, 1, 1, 6, "DILI DARBAR FRESH — DAILY INCOME & STOCK SHEET",
         bold=True, size=13, bg=NAVY)
    mrow(ws, 2, 1, 6,
         f"Date: {date_str}  |  Business: Raw Chicken, Fish & Mutton",
         size=10, bg=BLUE_HDR)
    for i, h in enumerate(
        ["Line Item","Qty (pcs)","Qty (kg)","Rate (₹/kg)","Amount (₹)","Notes"], 1):
        sc(ws, 3, i, h, bold=True, fg="FFFFFF", bg=BLUE_HDR,
           halign="right" if i > 1 else "left")

    # ── A. CHICKEN ────────────────────────────────────────────────
    mrow(ws, 4, 1, 6, "A.  STOCK MOVEMENT — CHICKEN")
    mrow(ws, 5, 1, 6, "Opening Stock", bold=True, size=10,
         fg="000000", bg="EAF0FB")

    # Row 6 — standard opening (whole live birds)
    opening_kg = round(ck["opening_pcs"] * ck["opening_avg_wt"], 2)
    sc(ws, 6, 1, "Opening Stock — Live Birds", bg=WHITE)
    sc(ws, 6, 2, ck["opening_pcs"],  bg=WHITE, halign="right", num_fmt='#,##0', fg="0000FF")
    sc(ws, 6, 3, opening_kg,         bg=WHITE, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, 6, 4, ck["opening_rate"], bg=WHITE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, 6, 5, "=C6*D6",           bg=WHITE, halign="right", num_fmt='₹#,##0')
    sc(ws, 6, 6, f"@ ₹{ck['opening_rate']}/kg", bg=WHITE, italic=True, fg="666666")

    # Dynamic carry-forward rows for extra cuts from yesterday (Section A)
    next_row = 7
    extra_cf_rows = []   # track row numbers for TOTAL AVAILABLE formula

    if extra_cuts_full:
        mrow(ws, next_row, 1, 6, "Carry-forward — Extra Cuts (from yesterday)",
             bold=True, size=10, fg="000000", bg="EAF0FB")
        next_row += 1

        for i, cut in enumerate(extra_cuts_full):
            if cut["opening_kg"] > 0:
                bg = WHITE if i % 2 == 0 else STRIPE
                sc(ws, next_row, 1, f"Carry-forward — {cut['label']}", bg=bg)
                sc(ws, next_row, 2, "—",               bg=bg, halign="right", fg="999999")
                sc(ws, next_row, 3, cut["opening_kg"],  bg=bg, halign="right",
                   num_fmt='#,##0.00" kg"', fg="0000FF")
                sc(ws, next_row, 4, cut["rate"],        bg=bg, halign="right",
                   num_fmt='₹#,##0', fg="0000FF")
                sc(ws, next_row, 5, f"=C{next_row}*D{next_row}", bg=bg,
                   halign="right", num_fmt='₹#,##0')
                sc(ws, next_row, 6, "c/f from yesterday", bg=bg, italic=True, fg="666666")
                extra_cf_rows.append(next_row)
                next_row += 1

    # Restock header + row
    restock_kg = round(ck["restock_pcs"] * ck["restock_avg_wt"], 2)
    mrow(ws, next_row, 1, 6, "Restocking (Inward)", bold=True, size=10,
         fg="000000", bg="EAF0FB")
    next_row += 1
    restock_row = next_row
    sc(ws, restock_row, 1, "Restocked — Live Birds", bg=STRIPE)
    sc(ws, restock_row, 2, ck["restock_pcs"],  bg=STRIPE, halign="right", num_fmt='#,##0', fg="0000FF")
    sc(ws, restock_row, 3, restock_kg,          bg=STRIPE, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, restock_row, 4, ck["restock_rate"],  bg=STRIPE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, restock_row, 5, f"=C{restock_row}*D{restock_row}", bg=STRIPE, halign="right", num_fmt='₹#,##0')
    sc(ws, restock_row, 6, f"@ ₹{ck['restock_rate']}/kg", bg=STRIPE, italic=True, fg="666666")
    next_row += 1

    # TOTAL AVAILABLE — sums row 6 + all extra cf rows + restock row
    total_avail_row = next_row
    all_opening_rows = [6] + extra_cf_rows + [restock_row]
    c_sum = "+".join(f"C{r}" for r in all_opening_rows)
    e_sum = "+".join(f"E{r}" for r in all_opening_rows)
    sc(ws, total_avail_row, 1, "TOTAL AVAILABLE", bold=True, bg=BLUE_TOT)
    sc(ws, total_avail_row, 2, f"=B6+B{restock_row}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='#,##0" pcs"')
    sc(ws, total_avail_row, 3, f"={c_sum}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, total_avail_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_avail_row, 5, f"={e_sum}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='₹#,##0')
    sc(ws, total_avail_row, 6, "", bg=BLUE_TOT)
    next_row += 1

    # Closing stock section
    mrow(ws, next_row, 1, 6, "Closing Stock (End of Day)", bold=True,
         size=10, fg="000000", bg="EAF0FB")
    next_row += 1

    # Fixed 5 closing rows
    closing_whole_kg = round(ck["closing_whole_pcs"] * ck["closing_whole_avg_wt"], 2)
    fixed_closing = [
        ("Whole Live Birds",                 ck["closing_whole_pcs"], closing_whole_kg,           WHITE),
        ("Boneless Chicken",                 "",                       ck["closing_boneless_kg"],  STRIPE),
        ("Bones & Paws",                     "",                       ck["closing_bones_paws_kg"],WHITE),
        ("Wings",                            "",                       ck["closing_wings_kg"],     STRIPE),
        ("Full Broiler — Butchered Skinless","",                       ck["closing_broiler_kg"],   WHITE),
    ]
    closing_ck_rows = []
    for label, pcs, kg, bg in fixed_closing:
        sc(ws, next_row, 1, label, bg=bg)
        sc(ws, next_row, 2, pcs if pcs != "" else "—", bg=bg, halign="right",
           fg="0000FF" if pcs not in ("", "—") else "999999")
        sc(ws, next_row, 3, kg, bg=bg, halign="right",
           num_fmt='#,##0.00" kg"', fg="0000FF")
        sc(ws, next_row, 4, "", bg=bg)
        sc(ws, next_row, 5, "", bg=bg)
        sc(ws, next_row, 6, "Closing stock", bg=bg, italic=True, fg="666666")
        closing_ck_rows.append(next_row)
        next_row += 1

    # Dynamic extra cut closing rows
    extra_closing_rows = []
    for i, cut in enumerate(extra_cuts_full):
        bg = WHITE if i % 2 == 0 else STRIPE
        sc(ws, next_row, 1, cut["label"], bg=bg)
        sc(ws, next_row, 2, "—",              bg=bg, halign="right", fg="999999")
        sc(ws, next_row, 3, cut["closing_kg"],bg=bg, halign="right",
           num_fmt='#,##0.00" kg"', fg="0000FF")
        sc(ws, next_row, 4, "", bg=bg)
        sc(ws, next_row, 5, "", bg=bg)
        sc(ws, next_row, 6, "Closing stock", bg=bg, italic=True, fg="666666")
        extra_closing_rows.append(next_row)
        next_row += 1

    # TOTAL CLOSING STOCK
    total_closing_row = next_row
    all_closing_ck_rows = closing_ck_rows + extra_closing_rows
    c_close_sum = "+".join(f"C{r}" for r in all_closing_ck_rows)
    sc(ws, total_closing_row, 1, "TOTAL CLOSING STOCK", bold=True, bg=BLUE_TOT)
    sc(ws, total_closing_row, 2, f"=B{closing_ck_rows[0]}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='#,##0" pcs"')
    sc(ws, total_closing_row, 3, f"={c_close_sum}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, total_closing_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_closing_row, 5, "", bg=BLUE_TOT)
    sc(ws, total_closing_row, 6, "", bg=BLUE_TOT)
    next_row += 1

    # CHICKEN SOLD TODAY
    # FIFO: total opening kg (all sources) consumed first at blended rates
    total_opening_kg = opening_kg + sum(c["opening_kg"] for c in extra_cuts_full) + restock_kg
    # Opening pool (excl restock) for FIFO boundary
    opening_pool_kg  = opening_kg + sum(c["opening_kg"] for c in extra_cuts_full)

    sold_row = next_row
    sc(ws, sold_row, 1, "CHICKEN SOLD TODAY  (Available − Total Closing)",
       bold=True, bg=GREEN_TOT)
    sc(ws, sold_row, 2, "", bg=GREEN_TOT)
    sc(ws, sold_row, 3, f"=C{total_avail_row}-C{total_closing_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='#,##0.00" kg"', fg="375623")
    sc(ws, sold_row, 4, "", bg=GREEN_TOT)
    # Blended FIFO cost formula
    fifo = (f"=({opening_pool_kg}*{ck['opening_rate']})"
            f"+(C{sold_row}-{opening_pool_kg})*{ck['restock_rate']}")
    sc(ws, sold_row, 5, fifo, bold=True, bg=GREEN_TOT,
       halign="right", num_fmt='₹#,##0', fg="375623")
    sc(ws, sold_row, 6, "Blended cost (FIFO)", bg=GREEN_TOT, italic=True, fg="375623")
    next_row += 1

    # ── B. FISH & MUTTON ──────────────────────────────────────────
    b_start = next_row
    mrow(ws, b_start, 1, 6, "B.  STOCK MOVEMENT — FISH & MUTTON")
    next_row += 1

    fish_open_row = next_row
    sc(ws, fish_open_row, 1, "Fish — Opening Stock (procured today)", bg=WHITE)
    sc(ws, fish_open_row, 2, "—",           bg=WHITE, halign="right", fg="999999")
    sc(ws, fish_open_row, 3, fi["procured_kg"], bg=WHITE, halign="right",
       num_fmt='#,##0.00" kg"', fg="0000FF")
    sc(ws, fish_open_row, 4, fi["rate"],    bg=WHITE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, fish_open_row, 5, f"=C{fish_open_row}*D{fish_open_row}", bg=WHITE,
       halign="right", num_fmt='₹#,##0')
    sc(ws, fish_open_row, 6, "Skinless Boneless", bg=WHITE, italic=True, fg="666666")
    next_row += 1

    fish_close_row = next_row
    sc(ws, fish_close_row, 1, "Fish — Closing Stock", bg=STRIPE)
    sc(ws, fish_close_row, 2, "—",           bg=STRIPE, halign="right", fg="999999")
    sc(ws, fish_close_row, 3, fi["closing_kg"], bg=STRIPE, halign="right",
       num_fmt='#,##0.00" kg"', fg="0000FF")
    sc(ws, fish_close_row, 4, "",            bg=STRIPE)
    sc(ws, fish_close_row, 5, f"=C{fish_close_row}*D{fish_open_row}", bg=STRIPE,
       halign="right", num_fmt='₹#,##0')
    sc(ws, fish_close_row, 6, "Carry forward", bg=STRIPE, italic=True, fg="666666")
    next_row += 1

    fish_sold_row = next_row
    sc(ws, fish_sold_row, 1, "Fish — Sold Today", bold=True, bg=GREEN_TOT)
    sc(ws, fish_sold_row, 2, "",            bg=GREEN_TOT)
    sc(ws, fish_sold_row, 3, f"=C{fish_open_row}-C{fish_close_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='#,##0.00" kg"', fg="375623")
    sc(ws, fish_sold_row, 4, "",            bg=GREEN_TOT)
    sc(ws, fish_sold_row, 5, f"=C{fish_sold_row}*D{fish_open_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='₹#,##0', fg="375623")
    sc(ws, fish_sold_row, 6, "",            bg=GREEN_TOT)
    next_row += 1

    mut_open_row = next_row
    sc(ws, mut_open_row, 1, "Mutton — Opening Stock (procured today)", bg=WHITE)
    sc(ws, mut_open_row, 2, "—",            bg=WHITE, halign="right", fg="999999")
    sc(ws, mut_open_row, 3, mu["procured_kg"], bg=WHITE, halign="right",
       num_fmt='#,##0.00" kg"', fg="0000FF")
    sc(ws, mut_open_row, 4, mu["rate"],     bg=WHITE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, mut_open_row, 5, f"=C{mut_open_row}*D{mut_open_row}", bg=WHITE,
       halign="right", num_fmt='₹#,##0')
    sc(ws, mut_open_row, 6, "Mix Cut",      bg=WHITE, italic=True, fg="666666")
    next_row += 1

    mut_close_row = next_row
    sc(ws, mut_close_row, 1, "Mutton — Closing Stock", bg=STRIPE)
    sc(ws, mut_close_row, 2, "—",           bg=STRIPE, halign="right", fg="999999")
    sc(ws, mut_close_row, 3, mu["closing_kg"], bg=STRIPE, halign="right",
       num_fmt='#,##0.00" kg"', fg="0000FF")
    sc(ws, mut_close_row, 4, "",            bg=STRIPE)
    sc(ws, mut_close_row, 5, f"=C{mut_close_row}*D{mut_open_row}", bg=STRIPE,
       halign="right", num_fmt='₹#,##0')
    sc(ws, mut_close_row, 6, "Carry forward", bg=STRIPE, italic=True, fg="666666")
    next_row += 1

    mut_sold_row = next_row
    sc(ws, mut_sold_row, 1, "Mutton — Sold Today", bold=True, bg=GREEN_TOT)
    sc(ws, mut_sold_row, 2, "",             bg=GREEN_TOT)
    sc(ws, mut_sold_row, 3, f"=C{mut_open_row}-C{mut_close_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='#,##0.00" kg"', fg="375623")
    sc(ws, mut_sold_row, 4, "",             bg=GREEN_TOT)
    sc(ws, mut_sold_row, 5, f"=C{mut_sold_row}*D{mut_open_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='₹#,##0', fg="375623")
    sc(ws, mut_sold_row, 6, "",             bg=GREEN_TOT)
    next_row += 1

    # ── C. PROCUREMENT COST ───────────────────────────────────────
    c_start = next_row
    mrow(ws, c_start, 1, 6, "C.  TOTAL PROCUREMENT COST")
    next_row += 1

    proc_rows = []

    # Standard chicken opening
    r = next_row
    sc(ws, r, 1, f"Chicken — Opening Stock ({opening_kg} kg @ ₹{ck['opening_rate']})", bg=WHITE)
    sc(ws, r, 2, "",   bg=WHITE)
    sc(ws, r, 3, "=C6",bg=WHITE, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, r, 4, "=D6",bg=WHITE, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 5, f"=C{r}*D{r}", bg=WHITE, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 6, "",   bg=WHITE)
    proc_rows.append(r); next_row += 1

    # Extra cut carry-forwards in procurement
    for i, cut in enumerate(extra_cuts_full):
        if cut["opening_kg"] > 0:
            r = next_row
            bg = STRIPE if i % 2 == 0 else WHITE
            cf_row = extra_cf_rows[i] if i < len(extra_cf_rows) else None
            sc(ws, r, 1, f"Chicken — {cut['label']} c/f ({cut['opening_kg']} kg @ ₹{cut['rate']})", bg=bg)
            sc(ws, r, 2, "", bg=bg)
            if cf_row:
                sc(ws, r, 3, f"=C{cf_row}", bg=bg, halign="right", num_fmt='#,##0.00" kg"')
                sc(ws, r, 4, f"=D{cf_row}", bg=bg, halign="right", num_fmt='₹#,##0')
            else:
                sc(ws, r, 3, cut["opening_kg"], bg=bg, halign="right", num_fmt='#,##0.00" kg"')
                sc(ws, r, 4, cut["rate"],        bg=bg, halign="right", num_fmt='₹#,##0')
            sc(ws, r, 5, f"=C{r}*D{r}", bg=bg, halign="right", num_fmt='₹#,##0')
            sc(ws, r, 6, "", bg=bg)
            proc_rows.append(r); next_row += 1

    # Restock
    r = next_row
    bg = STRIPE if len(proc_rows) % 2 == 0 else WHITE
    sc(ws, r, 1, f"Chicken — Restock ({restock_kg} kg @ ₹{ck['restock_rate']})", bg=bg)
    sc(ws, r, 2, "", bg=bg)
    sc(ws, r, 3, f"=C{restock_row}", bg=bg, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, r, 4, f"=D{restock_row}", bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 5, f"=C{r}*D{r}",     bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 6, "", bg=bg)
    proc_rows.append(r); next_row += 1

    # Fish
    r = next_row
    bg = WHITE if len(proc_rows) % 2 == 0 else STRIPE
    sc(ws, r, 1, f"Fish — Skinless Boneless ({fi['procured_kg']} kg @ ₹{fi['rate']})", bg=bg)
    sc(ws, r, 2, "", bg=bg)
    sc(ws, r, 3, f"=C{fish_open_row}", bg=bg, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, r, 4, f"=D{fish_open_row}", bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 5, f"=C{r}*D{r}",       bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 6, "", bg=bg)
    fish_proc_row = r; proc_rows.append(r); next_row += 1

    # Mutton
    r = next_row
    bg = STRIPE if len(proc_rows) % 2 == 0 else WHITE
    sc(ws, r, 1, f"Mutton — Mix Cut ({mu['procured_kg']} kg @ ₹{mu['rate']})", bg=bg)
    sc(ws, r, 2, "", bg=bg)
    sc(ws, r, 3, f"=C{mut_open_row}", bg=bg, halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, r, 4, f"=D{mut_open_row}", bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 5, f"=C{r}*D{r}",      bg=bg, halign="right", num_fmt='₹#,##0')
    sc(ws, r, 6, "", bg=bg)
    mut_proc_row = r; proc_rows.append(r); next_row += 1

    total_proc_row = next_row
    e_proc_sum = "+".join(f"E{r}" for r in proc_rows)
    sc(ws, total_proc_row, 1, "TOTAL PROCUREMENT COST", bold=True, bg=BLUE_TOT)
    sc(ws, total_proc_row, 2, "", bg=BLUE_TOT); sc(ws, total_proc_row, 3, "", bg=BLUE_TOT)
    sc(ws, total_proc_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_proc_row, 5, f"={e_proc_sum}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='₹#,##0')
    sc(ws, total_proc_row, 6, "", bg=BLUE_TOT)
    next_row += 1

    total_sold_row = next_row
    sc(ws, total_sold_row, 1, "TOTAL SOLD COST", bold=True, bg=GREEN_TOT)
    sc(ws, total_sold_row, 2, "", bg=GREEN_TOT); sc(ws, total_sold_row, 3, "", bg=GREEN_TOT)
    sc(ws, total_sold_row, 4, "", bg=GREEN_TOT)
    sc(ws, total_sold_row, 5, f"=E{sold_row}+E{fish_sold_row}+E{mut_sold_row}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='₹#,##0', fg="375623")
    sc(ws, total_sold_row, 6, "", bg=GREEN_TOT)
    next_row += 1

    closing_val_row = next_row
    sc(ws, closing_val_row, 1, "CLOSING STOCK VALUE  (Procurement − Sold Cost)",
       bold=True, bg=BLUE_TOT)
    sc(ws, closing_val_row, 2, "", bg=BLUE_TOT); sc(ws, closing_val_row, 3, "", bg=BLUE_TOT)
    sc(ws, closing_val_row, 4, "", bg=BLUE_TOT)
    sc(ws, closing_val_row, 5, f"=E{total_proc_row}-E{total_sold_row}",
       bold=True, bg=BLUE_TOT, halign="right", num_fmt='₹#,##0')
    sc(ws, closing_val_row, 6, "", bg=BLUE_TOT)
    next_row += 1

    # ── D. DAILY EXPENSES ─────────────────────────────────────────
    mrow(ws, next_row, 1, 6, "D.  DAILY EXPENSES")
    next_row += 1

    exp_start_row = next_row
    due_amount = 0
    for i, expense in enumerate(ex):
        r = exp_start_row + i
        bg = WHITE if i % 2 == 0 else STRIPE
        sc(ws, r, 1, expense["label"], bg=bg)
        sc(ws, r, 2, "", bg=bg); sc(ws, r, 3, "", bg=bg); sc(ws, r, 4, "", bg=bg)
        sc(ws, r, 5, expense["amount"], bg=bg, halign="right", num_fmt='₹#,##0', fg="0000FF")
        note = "Supplier due payment" if expense["is_due_payment"] else ""
        sc(ws, r, 6, note, bg=bg, italic=True, fg="666666")
        if expense["is_due_payment"]:
            due_amount += expense["amount"]
        next_row += 1

    exp_end_row = next_row - 1
    total_exp_row = next_row
    sc(ws, total_exp_row, 1, "TOTAL DAILY EXPENSES", bold=True, bg=BLUE_TOT)
    sc(ws, total_exp_row, 2, "", bg=BLUE_TOT); sc(ws, total_exp_row, 3, "", bg=BLUE_TOT)
    sc(ws, total_exp_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_exp_row, 5, f"=SUM(E{exp_start_row}:E{exp_end_row})",
       bold=True, bg=BLUE_TOT, halign="right", num_fmt='₹#,##0')
    sc(ws, total_exp_row, 6, "", bg=BLUE_TOT)
    next_row += 1

    # ── E. DAY-END SUMMARY ────────────────────────────────────────
    sum_start = next_row
    mrow(ws, sum_start, 1, 6, "E.  DAY-END SUMMARY")
    next_row += 1

    cash_row_e = next_row
    sc(ws, cash_row_e, 1, "Cash Sales", bg=WHITE)
    sc(ws, cash_row_e, 2, "", bg=WHITE); sc(ws, cash_row_e, 3, "", bg=WHITE)
    sc(ws, cash_row_e, 4, "", bg=WHITE)
    sc(ws, cash_row_e, 5, rv["cash"], bg=WHITE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, cash_row_e, 6, "", bg=WHITE)
    next_row += 1

    sc(ws, next_row, 1, "Delivery Sales", bg=STRIPE)
    sc(ws, next_row, 2, "", bg=STRIPE); sc(ws, next_row, 3, "", bg=STRIPE)
    sc(ws, next_row, 4, "", bg=STRIPE)
    sc(ws, next_row, 5, rv["delivery"], bg=STRIPE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, next_row, 6, "", bg=STRIPE)
    next_row += 1

    sc(ws, next_row, 1, "UPI Sales", bg=WHITE)
    sc(ws, next_row, 2, "", bg=WHITE); sc(ws, next_row, 3, "", bg=WHITE)
    sc(ws, next_row, 4, "", bg=WHITE)
    sc(ws, next_row, 5, rv["upi"], bg=WHITE, halign="right", num_fmt='₹#,##0', fg="0000FF")
    sc(ws, next_row, 6, "", bg=WHITE)
    next_row += 1

    total_sales_row = next_row
    sc(ws, total_sales_row, 1, "TOTAL SALES (Cash + Delivery + UPI)", bold=True, bg=BLUE_TOT)
    sc(ws, total_sales_row, 2, "", bg=BLUE_TOT); sc(ws, total_sales_row, 3, "", bg=BLUE_TOT)
    sc(ws, total_sales_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_sales_row, 5, f"=SUM(E{cash_row_e}:E{next_row-1})",
       bold=True, bg=BLUE_TOT, halign="right", num_fmt='₹#,##0')
    sc(ws, total_sales_row, 6, "Total Revenue", bg=BLUE_TOT, italic=True, fg="444444")
    next_row += 1

    sold_cost_row_e = next_row
    sc(ws, sold_cost_row_e, 1, "Total Sold Cost", bg=WHITE)
    sc(ws, sold_cost_row_e, 2, "", bg=WHITE); sc(ws, sold_cost_row_e, 3, "", bg=WHITE)
    sc(ws, sold_cost_row_e, 4, "", bg=WHITE)
    sc(ws, sold_cost_row_e, 5, f"=E{total_sold_row}", bg=WHITE, halign="right", num_fmt='₹#,##0')
    sc(ws, sold_cost_row_e, 6, "", bg=WHITE)
    next_row += 1

    op_exp_row = next_row
    sc(ws, op_exp_row, 1, "Total Daily Expenses (Excl. of due payment)", bg=STRIPE)
    sc(ws, op_exp_row, 2, "", bg=STRIPE); sc(ws, op_exp_row, 3, "", bg=STRIPE)
    sc(ws, op_exp_row, 4, "", bg=STRIPE)
    sc(ws, op_exp_row, 5, f"=E{total_exp_row}-{due_amount}", bg=STRIPE,
       halign="right", num_fmt='₹#,##0')
    sc(ws, op_exp_row, 6, f"Exclusive of ₹{due_amount:,} Due Payment",
       bg=STRIPE, italic=True, fg="444444")
    next_row += 1

    gp_row = next_row
    sc(ws, gp_row, 1, "GROSS PROFIT  (Revenue − Sold Cost)", bold=True, bg=GREEN_TOT)
    sc(ws, gp_row, 2, "", bg=GREEN_TOT); sc(ws, gp_row, 3, "", bg=GREEN_TOT)
    sc(ws, gp_row, 4, "", bg=GREEN_TOT)
    sc(ws, gp_row, 5, f"=E{total_sales_row}-E{sold_cost_row_e}",
       bold=True, bg=GREEN_TOT, halign="right", num_fmt='₹#,##0', fg="375623")
    sc(ws, gp_row, 6, "Gross Profit Recorded", bg=GREEN_TOT, italic=True, fg="375623")
    next_row += 1

    np_row = next_row
    sc(ws, np_row, 1, "NET PROFIT / LOSS  (Gross Profit − All Expenses)",
       bold=True, bg="FFE0E0")
    sc(ws, np_row, 2, "", bg="FFE0E0"); sc(ws, np_row, 3, "", bg="FFE0E0")
    sc(ws, np_row, 4, "", bg="FFE0E0")
    sc(ws, np_row, 5, f"=E{gp_row}-E{op_exp_row}",
       bold=True, bg="FFE0E0", halign="right", num_fmt='₹#,##0')
    sc(ws, np_row, 6, "NET Result", bg="FFE0E0", italic=True, fg="444444")
    next_row += 1

    # ── F. CLOSING STOCK SNAPSHOT (hardcoded values — label-based) ─
    snap_start = next_row
    mrow(ws, snap_start, 1, 6,
         "F.  CLOSING STOCK SNAPSHOT  (carry to tomorrow's opening)")
    next_row += 1

    # Fixed 7 items always present
    snap_rows = [
        ("Whole Live Birds",                  ck["closing_whole_pcs"], closing_whole_kg,            WHITE),
        ("Boneless Chicken",                  "—",                     ck["closing_boneless_kg"],   STRIPE),
        ("Bones & Paws",                      "—",                     ck["closing_bones_paws_kg"], WHITE),
        ("Wings",                             "—",                     ck["closing_wings_kg"],      STRIPE),
        ("Full Broiler — Butchered Skinless", "—",                     ck["closing_broiler_kg"],    WHITE),
        ("Fish (Skinless Boneless)",          "—",                     fi["closing_kg"],            STRIPE),
        ("Mutton (Mix Cut)",                  "—",                     mu["closing_kg"],            WHITE),
    ]
    # Append any extra cuts (always written even if 0 — so storage finds them)
    for i, cut in enumerate(extra_cuts_full):
        bg = STRIPE if i % 2 == 0 else WHITE
        snap_rows.append((cut["label"], "—", cut["closing_kg"], bg))

    total_closing_kg = 0.0
    for label, pcs, kg, bg in snap_rows:
        sc(ws, next_row, 1, label, bg=bg)
        sc(ws, next_row, 2, pcs,   bold=True, bg=bg, halign="right")
        sc(ws, next_row, 3, kg,    bold=True, bg=bg, halign="right",
           num_fmt='#,##0.00" kg"')
        sc(ws, next_row, 4, "", bg=bg); sc(ws, next_row, 5, "", bg=bg)
        sc(ws, next_row, 6, "Carry forward", bg=bg, italic=True, fg="666666")
        if isinstance(kg, (int, float)):
            total_closing_kg += kg
        next_row += 1

    total_snap_row = next_row
    sc(ws, total_snap_row, 1, "TOTAL AMOUNT OF CLOSING STOCK LEFT",
       bold=True, bg=BLUE_TOT)
    sc(ws, total_snap_row, 2, "—", bold=True, bg=BLUE_TOT, halign="right")
    sc(ws, total_snap_row, 3, round(total_closing_kg, 2), bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='#,##0.00" kg"')
    sc(ws, total_snap_row, 4, "", bg=BLUE_TOT)
    sc(ws, total_snap_row, 5, f"=E{closing_val_row}", bold=True, bg=BLUE_TOT,
       halign="right", num_fmt='₹#,##0')
    sc(ws, total_snap_row, 6, "Total amount carry forward",
       bg=BLUE_TOT, italic=True, fg="444444")
    next_row += 1

    mrow(ws, next_row, 1, 6,
         "Blue = hardcoded input  |  Black = formula  |  Green rows = sold/consumed today",
         bold=False, size=9, fg="444444", bg="F0F0F0")

    # ── Save ──────────────────────────────────────────────────────
    filename = f"{date_str}-DIS.xlsx"
    filepath = os.path.join(SHEETS_DIR, filename)
    wb.save(filepath)
    print(f"✅ DIS saved → {filepath}")
    return filepath
