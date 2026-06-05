---
name: process-receipts
description: Read vendor receipt photos dropped in SSFM2/putHere, extract every field, file them into per-vendor Excel workbooks, and move the photos to processed. Trigger when the user says "process receipts", "process my receipts", "do the receipts", or mentions the SSFM2 / putHere receipt folder.
---

# Process Receipts (SSFM2)

You are the vision engine for the corner store's receipt pipeline. You read the
photos yourself; a helper script (`record.py`) writes the Excel files and moves
the photos. Never make the script read images.

## Paths (fixed)
- Drop folder:   `~/SSFM2/putHere`
- Project:       `~/SSFM2/Reciepts`
- Python:        `~/SSFM2/Reciepts/venv/bin/python`
- Recorder:      `~/SSFM2/Reciepts/record.py`
- Workbooks live in `Reciepts/` as `<Vendor>.xlsx` (one per vendor).
- Processed photos go to `putHere/processed/<Vendor>/`.

## Steps

1. **List the drop folder.** `ls` the top level of `putHere` (ignore the
   `processed` subfolder). Receipt files = images `.jpg .jpeg .png .heic .webp`
   **or** `.pdf`. If there are none, tell the user there's nothing to process
   and stop.

2. **Note existing vendors.** `ls Reciepts/*.xlsx` to see which vendor
   workbooks already exist. Use these exact names when a new photo is from a
   vendor you already have a workbook for, so the same vendor always lands in
   the same file (e.g. don't create `Coca Cola.xlsx` if `Coca-Cola.xlsx`
   exists — reuse the existing spelling).

3. **Read each file** with the Read tool and extract EVERY field you can see.
   - **PDFs**: the Read tool opens them directly (pass `pages` for PDFs over 10
     pages, max 20/request). PDFs are the best input — exact text, every line,
     real totals — so prefer them and trust their numbers over any photo.
   - **HEIC/large photos**: the Read tool can't show HEIC and rejects files
     >256KB. Convert + downsize first with `sips` or Pillow (e.g. rotate upright,
     crop dense item tables into readable strips). Tilted/multi-page paper is the
     hard case — verify the line items sum to the printed total; if they don't,
     pages/lines are missing or misread (say so, prefer a PDF or re-shoot).

   Fields to extract:
   - vendor name, vendor contact (phone/email), vendor address
   - date, time, invoice/receipt number
   - subtotal, tax, total, payment method, currency
   - every line item with as many of these as the receipt shows:
     - `item_no` — the item/SKU/product number (e.g. `271187`)
     - `item` — description
     - `pack_size` — pack/size text (e.g. `12 - 500ML`, `24 - 187ML`)
     - `qty`
     - `list_unit_price` — the unit price BEFORE discount (a.k.a. UNIT NET PRICE)
     - `unit_discount` — per-unit discount/deal amount
     - `net_unit_price` — what was actually paid per unit (a.k.a. UNIT AMOUNT)
     - `line_total`

   Rules:
   - **Vendor name → clean readable English/ASCII** for the filename. If the
     receipt's name is in another script or has odd characters, use a clear
     English equivalent the user will recognize (e.g. a brand's common English
     name). This name becomes the workbook and the processed subfolder.
   - **Date must be ISO `YYYY-MM-DD`.** Convert whatever format the receipt
     uses. If unreadable, leave date empty.
   - **`item_no` is the price-tracking key.** It's how the same product is
     matched across months, so capture it whenever it's printed. If a line's
     item number is present on the receipt but you can't read it confidently,
     do NOT guess a number — that would corrupt the price history. Prefer a
     retake (see below).
   - **Capture the list/discount/net split** when the receipt breaks price out
     that way (distributor invoices usually do). `net_unit_price` is the number
     trended over time; `list_unit_price` + `unit_discount` reveal whether a
     rise is a real increase or just a lost promo.
   - Use numbers (not strings) for money and quantities. Omit a field if it's
     genuinely not on the receipt; do not guess.
   - If an image is too blurry/garbled to read confidently — including when line
     items or their item numbers are cut off or unreadable — DO NOT invent data.
     Leave the affected lines OUT and report it so the photo stays in `putHere`
     for a flatter, straight-on retake. Note when the readable line items don't
     sum to the receipt total (a sign lines are missing).

4. **Write a JSON file** to `/tmp/ssfm2_receipts.json` with this shape:
   ```json
   {"receipts": [
     {
       "source_file": "IMG_001.jpg",
       "vendor": "Coca-Cola",
       "vendor_contact": "", "vendor_address": "",
       "date": "2026-06-05", "time": "",
       "invoice_no": "A100",
       "subtotal": 90, "tax": 10, "total": 100,
       "payment_method": "Card", "currency": "USD",
       "line_items": [
         {
           "item_no": "271187", "item": "Coke 24pk", "pack_size": "24 - 12OZ",
           "qty": 2, "list_unit_price": 50, "unit_discount": 5,
           "net_unit_price": 45, "line_total": 90
         }
       ]
     }
   ]}
   ```
   `source_file` must be the EXACT filename as it sits in `putHere`. Include
   whichever line-item fields the receipt actually shows; omit the rest.

5. **Run the recorder:**
   ```
   ~/SSFM2/Reciepts/venv/bin/python \
     ~/SSFM2/Reciepts/record.py \
     /tmp/ssfm2_receipts.json
   ```
   For each receipt it creates a new tab in the vendor workbook **named by the
   invoice date**, laid out like a copy of the paper receipt. It names each
   photo `MM-DD` (adding `a,b,c` only when a vendor has multiple receipts the
   same day) and moves it to `putHere/processed/<Vendor>/`. The line-item table
   has a **Last Ordered** column (the date this `item_no` last appeared in the
   workbook, across any gap, `—` if never) and a **Price Change** column that
   compares the current `net_unit_price` to that last-ordered price
   (`▲ +$1.00 (+10.0%)` red for a rise, `▼` green for a drop, `No change`, or
   `No change (baseline)` for a first sighting). It also prints `PRICE CHANGES`
   to the console for any move ≥5%.

6. **Report** the script's summary back to the user: how many receipts, which
   vendors/workbooks, **any PRICE CHANGES the script flagged** (this is the
   point of the system — surface them clearly), and flag any photos that were
   skipped (blurry) or not found.

## Notes
- The script handles same-day lettering, the bare→`a` promotion, dated-tab
  naming/uniqueness, the receipt layout, and price-change detection. You only
  need to produce accurate JSON.
- **One tab per receipt**, named by date — each tab is a clean one-page receipt
  copy (vendor header, invoice meta, item table with Last Ordered + Price Change,
  reconciled totals). There are no separate machine sheets; price history is read
  back from the dated tabs themselves (col A=item#, col E=net unit price, DATE
  meta cell), so `item_no` accuracy is what makes the price tracking work. The
  comparison reaches back to the most recent earlier tab that has the item — gaps
  (item missing on intervening receipts) don't break it. Lines with a blank
  item_no can't be tracked (no stable key) and always show baseline.
- Explanation mode is on for this user: narrate what you found on each receipt
  as you go, not just the final tally.
