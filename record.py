#!/usr/bin/env python3
"""
record.py — file the data Claude extracted from receipt photos.

Each receipt becomes its own tab in the per-vendor workbook  Receipts/<Vendor>.xlsx,
named by the invoice date and laid out like a copy of the paper receipt. The
line-item table carries a "Price Change" column that is auto-filled by comparing
each item number against the most recent earlier dated tab in the same workbook
(so price moves over time show up right on the receipt). The photo is renamed to
MM-DD and moved into  putHere/processed/<Vendor>/.

Claude reads the photos and writes the JSON; this script never opens images.
Usage:  venv/bin/python record.py data.json
JSON schema is documented in SKILL.md.
"""

import json
import os
import re
import shutil
import string
import sys
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# --- Paths (fixed to the SSFM2 layout) -------------------------------------
HERE = os.path.dirname(os.path.abspath(__file__))      # .../SSFM2/Receipts
SSFM2 = os.path.dirname(HERE)                           # .../SSFM2
PUT_HERE = os.path.join(SSFM2, "putHere")
PROCESSED = os.path.join(PUT_HERE, "processed")

# Flag a net-unit-price move of at least this fraction in the console summary.
PRICE_ALERT_THRESHOLD = 0.05

# --- receipt-sheet layout (columns A..G) -----------------------------------
WIDTHS = {"A": 11, "B": 34, "C": 12, "D": 6, "E": 11, "F": 12, "G": 13, "H": 22}
COLS = list(WIDTHS)
ITEM_HEADERS = ["Item #", "Description", "Pack", "Qty", "Unit", "Amount",
                "Last Ordered", "Price Change"]
MONEY = '"$"#,##0.00'

GREY = PatternFill("solid", fgColor="F2F2F2")
HEADFILL = PatternFill("solid", fgColor="222222")
_thin = Side(style="thin", color="999999")
BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
BOTTOM = Border(bottom=Side(style="thin", color="BBBBBB"))
CTR = Alignment(horizontal="center")
LEFT = Alignment(horizontal="left")
RIGHT = Alignment(horizontal="right")


# --- small helpers ---------------------------------------------------------
def g(d, *keys):
    """First present, non-empty value among keys; else ''."""
    for k in keys:
        v = d.get(k)
        if v not in (None, ""):
            return v
    return ""


def num(d, *keys):
    """First present value among keys coerced to float; else None."""
    v = g(d, *keys)
    if v in ("", None):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        s = re.sub(r"[^0-9.\-]", "", str(v))
        try:
            return float(s)
        except ValueError:
            return None


def safe_name(name):
    name = (name or "Unknown Vendor").strip()
    name = re.sub(r'[\\/:*?"<>|]+', "-", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    return name or "Unknown Vendor"


def mmdd_from(date_str):
    if date_str:
        m = re.match(r"\s*(\d{4})-(\d{2})-(\d{2})", str(date_str))
        if m:
            return f"{m.group(2)}-{m.group(3)}"
        m = re.match(r"\s*(\d{1,2})[-/](\d{1,2})", str(date_str))
        if m:
            return f"{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    return "no-date"


def safe_title(wb, base):
    """A unique, <=31-char sheet title based on the date string."""
    base = re.sub(r'[\\/*?:\[\]]', "-", str(base or "Receipt"))[:31] or "Receipt"
    if base not in wb.sheetnames:
        return base
    for n in range(2, 100):
        cand = f"{base[:27]} ({n})"
        if cand not in wb.sheetnames:
            return cand
    return base[:24] + datetime.now().strftime("%H%M%S")


# --- reading prior receipts for price history ------------------------------
def sheet_date(ws):
    """The invoice date recorded in a receipt sheet's DATE meta cell."""
    for row in ws.iter_rows(max_row=12, max_col=2, values_only=False):
        if row[0].value == "DATE":
            return str(ws.cell(row=row[0].row, column=2).value or "")
    return ws.title  # fall back to the tab name (usually the date)


TOTAL_LABELS = {"Subtotal", "Credit / Adjustment", "TOTAL"}


def read_history(wb):
    """List of (item_no, date_str, net_unit_price) from every existing tab.

    An item row is one with a Description (col B) whose col A is not a totals
    label. We do NOT stop at a blank Item # — some receipts have priced lines
    with no SKU printed, and stopping there would hide every line below them.
    """
    out = []
    for ws in wb.worksheets:
        date_str = sheet_date(ws)
        hdr = None
        for row in ws.iter_rows(max_col=1):
            if row[0].value == "Item #":
                hdr = row[0].row
                break
        if hdr is None:
            continue
        seen, r = False, hdr + 1
        while r <= ws.max_row:
            a = ws.cell(row=r, column=1).value
            b = ws.cell(row=r, column=2).value
            if b not in (None, "") and a not in TOTAL_LABELS:
                net = ws.cell(row=r, column=5).value      # "Unit" column
                try:
                    net = float(net)
                except (TypeError, ValueError):
                    net = None
                out.append((str(a) if a not in (None, "") else "", date_str, net))
                seen = True
            elif seen:
                break                                     # past the item table
            r += 1
    return out


def prior_price(history, item_no, current_date):
    """Most recent (date, net) for item_no strictly before current_date.
    Blank item numbers can't be tracked (no stable key), so they never match."""
    if not str(item_no or "").strip():
        return None
    best = None
    for ino, d, net in history:
        if ino != str(item_no) or net is None:
            continue
        if current_date and d and d >= current_date:
            continue
        if best is None or d > best[0]:
            best = (d, net)
    return best


def price_change_text(prev, net_up):
    """Human cell for the Price Change column + a console alert string (or None).
    Shows the dollar move first, then the percent, e.g. '▲ +$1.00 (+9.1%)'."""
    if net_up is None:
        return "—", None, "000000"
    if not prev or prev[1] in (None, ""):
        return "No change (baseline)", None, "777777"
    old = prev[1]
    if old == 0:
        return f"new price ${net_up:.2f}", None, "C00000"
    diff = net_up - old
    pct = diff / old * 100
    if abs(pct) < 0.5:                       # within rounding -> flat
        return "No change", None, "777777"
    arrow = "▲" if diff > 0 else "▼"
    color = "C00000" if diff > 0 else "008000"
    sign = "+" if diff > 0 else "-"
    cell = f"{arrow} {sign}${abs(diff):.2f} ({pct:+.1f}%)"
    alert = None
    if abs(diff) / old >= PRICE_ALERT_THRESHOLD:
        word = "increase" if diff > 0 else "DROP"
        alert = (f"${old:.2f} (on {prev[0]}) -> ${net_up:.2f} "
                 f"({pct:+.1f}%) {word}")
    return cell, alert, color


# --- photo naming / moving -------------------------------------------------
def files_for_date(vendor_dir, mmdd):
    if not os.path.isdir(vendor_dir):
        return []
    out = []
    for f in os.listdir(vendor_dir):
        base = os.path.splitext(f)[0]
        if base == mmdd or re.fullmatch(re.escape(mmdd) + r"[a-z]", base):
            out.append(f)
    return out


def update_photo_ref(wb, old, new):
    """Promote a photo filename wherever it appears in any sheet's footer."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and old in c.value:
                    c.value = c.value.replace(old, new)


def assign_photo_name(wb, vendor_dir, mmdd, ext):
    existing = files_for_date(vendor_dir, mmdd)
    if not existing:
        return mmdd + ext
    used, bare = set(), None
    for f in existing:
        stem, _ = os.path.splitext(f)
        if stem == mmdd:
            bare = f
        else:
            used.add(stem[len(mmdd):])
    if bare is not None:
        promoted = mmdd + "a" + os.path.splitext(bare)[1]
        os.rename(os.path.join(vendor_dir, bare),
                  os.path.join(vendor_dir, promoted))
        update_photo_ref(wb, bare, promoted)
        used.add("a")
    for letter in string.ascii_lowercase:
        if letter not in used:
            return mmdd + letter + ext
    return f"{mmdd}-{datetime.now().strftime('%H%M%S')}{ext}"


# --- rendering one receipt tab ---------------------------------------------
def render_receipt(wb, rec, items, history, final_name):
    """Create and populate a dated receipt sheet. Returns list of alert lines."""
    date_str = g(rec, "date")
    ws = wb.create_sheet(safe_title(wb, date_str or "Receipt"))
    for c, w in WIDTHS.items():
        ws.column_dimensions[c].width = w
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:H60"

    def merge(r, text, font=None, align=CTR, fill=None):
        ws.merge_cells(f"A{r}:H{r}")
        cell = ws[f"A{r}"]
        cell.value = text
        cell.font = font or Font(size=10)
        cell.alignment = align
        if fill:
            for col in COLS:
                ws[f"{col}{r}"].fill = fill

    r = 1
    merge(r, g(rec, "vendor", "vendor_name"), Font(size=15, bold=True)); r += 1
    if g(rec, "vendor_address", "address"):
        merge(r, g(rec, "vendor_address", "address"),
              Font(size=9, color="555555")); r += 1
    if g(rec, "vendor_contact", "phone"):
        merge(r, g(rec, "vendor_contact", "phone"),
              Font(size=9, color="555555")); r += 1
    r += 1

    for label, val in (("INVOICE", g(rec, "invoice_no", "invoice", "receipt_no")),
                       ("DATE", date_str),
                       ("PAYMENT", g(rec, "payment_method", "payment"))):
        if val in (None, ""):
            continue
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = Font(size=9, bold=True, color="777777")
        ws.merge_cells(f"B{r}:H{r}")
        ws[f"B{r}"] = val
        ws[f"B{r}"].font = Font(size=10)
        ws[f"B{r}"].alignment = LEFT
        for col in COLS:
            ws[f"{col}{r}"].border = BOTTOM
        r += 1
    r += 1

    aligns = [LEFT, LEFT, LEFT, CTR, RIGHT, RIGHT, CTR, CTR]
    for col, (h, al) in zip(COLS, zip(ITEM_HEADERS, aligns)):
        cell = ws[f"{col}{r}"]
        cell.value = h
        cell.font = Font(size=9, bold=True, color="FFFFFF")
        cell.alignment = al
        cell.fill = HEADFILL
    table_top = r
    r += 1

    alerts, subtotal = [], 0.0
    for i, it in enumerate(items):
        item_no = g(it, "item_no", "item_number", "sku", "code")
        desc = g(it, "item", "description", "name")
        net_up = num(it, "net_unit_price", "unit_amount", "unit_price", "price")
        line_total = num(it, "line_total", "total", "amount")
        prev = prior_price(history, item_no, date_str)
        last_ordered = prev[0] if prev else "—"
        pc_text, alert, pc_color = price_change_text(prev, net_up)
        if alert:
            alerts.append(f"  {g(rec,'vendor','vendor_name')}: {desc} "
                          f"[{item_no}] {alert}")

        vals = [item_no, desc, g(it, "pack_size", "pack", "size"),
                num(it, "qty", "quantity"), net_up, line_total,
                last_ordered, pc_text]
        for col, (v, al) in zip(COLS, zip(vals, aligns)):
            cell = ws[f"{col}{r}"]
            cell.value = v
            cell.alignment = al
            if col == "H":
                cell.font = Font(size=9, italic=True, color=pc_color)
            elif col == "G":
                cell.font = Font(size=9, color="555555")
            else:
                cell.font = Font(size=10)
            if col in ("E", "F") and isinstance(v, (int, float)):
                cell.number_format = MONEY
            if i % 2:
                cell.fill = GREY
            cell.border = BOX
        if isinstance(line_total, (int, float)):
            subtotal += line_total
        r += 1

    # totals: subtotal, adjustment (credit/out-of-stock), grand total
    def total_line(label, value, bold=False, invert=False):
        nonlocal r
        ws.merge_cells(f"A{r}:D{r}")
        lc = ws[f"A{r}"]
        lc.value = label
        lc.alignment = RIGHT
        lc.font = Font(size=10, bold=bold, color="FFFFFF" if invert else "000000")
        ws.merge_cells(f"E{r}:F{r}")
        vc = ws[f"E{r}"]
        vc.value = value
        vc.number_format = MONEY
        vc.alignment = RIGHT
        vc.font = Font(size=11 if bold else 10, bold=bold,
                       color="FFFFFF" if invert else "000000")
        if invert:
            for col in COLS:
                ws[f"{col}{r}"].fill = HEADFILL
        r += 1

    total = num(rec, "total")
    total_line("Subtotal", round(subtotal, 2))
    if total is not None and abs(round(total - subtotal, 2)) >= 0.01:
        total_line("Credit / Adjustment", round(total - subtotal, 2))
    if total is not None:
        total_line("TOTAL", total, bold=True, invert=True)

    r += 1
    merge(r, f"— recorded from {final_name} via SSFM2 receipt pipeline —",
          Font(size=8, italic=True, color="999999"))
    return alerts


# --- main ------------------------------------------------------------------
def main():
    if len(sys.argv) != 2:
        print("Usage: python record.py data.json")
        sys.exit(1)

    with open(sys.argv[1]) as f:
        receipts = json.load(f).get("receipts", [])
    if not receipts:
        print("No receipts in JSON. Nothing to do.")
        return

    summary, missing, all_alerts = [], [], []

    for rec in receipts:
        vendor = safe_name(g(rec, "vendor", "vendor_name"))
        xlsx = os.path.join(HERE, f"{vendor}.xlsx")
        if os.path.exists(xlsx):
            wb = load_workbook(xlsx)
        else:
            wb = Workbook()
            wb.remove(wb.active)            # drop the empty default sheet
        history = read_history(wb)          # prior receipts only

        src_name = g(rec, "source_file", "source", "file")
        ext = (os.path.splitext(src_name)[1] or ".jpg").lower()
        vendor_dir = os.path.join(PROCESSED, vendor)
        mmdd = mmdd_from(g(rec, "date"))
        final_name = assign_photo_name(wb, vendor_dir, mmdd, ext)

        items = rec.get("line_items", [])
        alerts = render_receipt(wb, rec, items, history, final_name)
        all_alerts += alerts

        if src_name:
            src_path = os.path.join(PUT_HERE, src_name)
            if os.path.exists(src_path):
                os.makedirs(vendor_dir, exist_ok=True)
                shutil.move(src_path, os.path.join(vendor_dir, final_name))
            else:
                missing.append(src_name)

        wb.active = len(wb.worksheets) - 1   # open to the newest receipt
        wb.save(xlsx)
        summary.append(f"  {vendor:<24} {final_name}  ({len(items)} items)")

    print(f"Recorded {len(receipts)} receipt(s):")
    print("\n".join(summary))
    if all_alerts:
        print(f"\nPRICE CHANGES (net unit price moved "
              f">={int(PRICE_ALERT_THRESHOLD * 100)}% vs last invoice):")
        for a in all_alerts:
            print(a)
    if missing:
        print("\nWARNING: photo(s) not found in putHere (data still saved):")
        for m in missing:
            print(f"  - {m}")


if __name__ == "__main__":
    main()
