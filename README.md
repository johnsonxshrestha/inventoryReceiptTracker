# inventoryRecieptTracker

A receipt-to-Excel pipeline for a corner store. Vendor receipts (phone photos,
HEIC, or PDFs) get read, filed into per-vendor Excel workbooks as a clean
one-page tab per invoice, and **tracked for price changes over time** — so you
can see when a distributor raises a price, and whether it's a real increase or
just a shrinking promo.

Built to run inside [Claude Code](https://claude.com/claude-code): Claude does
the vision/parsing (reading the receipt), and a small Python script
(`record.py`) writes the Excel and moves files. The script never opens images —
that separation keeps the data-writing deterministic and testable.

## What it produces

Each invoice becomes its own **dated tab** laid out like a copy of the receipt:

```
                     Sample Distributors
              100 Example Ave, Dallas, TX 75001
                       (555) 010-2030

  INVOICE   INV-1042
  DATE      2026-06-01
  PAYMENT   Card

  Item #   Description          Pack       Qty   Unit    Amount   Last Ordered  Price Change
  100001   Cola 24pk            24 - 12OZ   2    $25.00  $50.00   2026-05-01    ▲ +$2.00 (+8.7%)
  100002   Spring Water 24pk    24 - 16OZ   1    $18.00  $18.00   2026-05-01    No change
  100003   Energy Drink 12pk    12 - 16OZ   2    $24.00  $48.00   2026-05-01    ▲ +$1.00 (+4.3%)
                                            Subtotal              $116.00
                                            TOTAL                 $116.00
```

- **Last Ordered** — the date this item last appeared in the workbook (across any
  gap), so you know how fresh the comparison is.
- **Price Change** — the move in net unit price vs. the last time it was ordered.

Price history is read back from the dated tabs themselves and keyed on each
item's **number/SKU** — the one field that stays stable when descriptions get
abbreviated or retyped.

## How it works

1. Drop receipt files in `putHere/` (`.jpg .jpeg .png .heic .webp .pdf`).
2. In Claude Code, say **"process receipts"** — this triggers the
   `process-receipts` skill (see [`skill/SKILL.md`](skill/SKILL.md)), which reads
   each receipt, extracts every line item, and writes a JSON file.
3. The skill runs the recorder:
   ```
   python record.py receipts.json
   ```
   which appends a dated tab to `<Vendor>.xlsx`, fills in Last Ordered +
   Price Change, prints a console alert for any price move ≥5%, and moves the
   processed file into `putHere/processed/<Vendor>/`.

## Try it

```
python3 -m venv venv
venv/bin/pip install -r requirements.txt
venv/bin/python record.py examples/example_receipts.json
```

This files two sample invoices (May + June) for "Sample Distributors" and the
June tab shows the price increases vs. May. A pre-generated result is in
[`examples/Sample Distributors.xlsx`](examples/).

## Design notes

- **Item number is the price-tracking key** — never guessed; a misread there is
  the one thing that quietly corrupts the history.
- **Stores the list / discount / net split** where the receipt shows it, so a
  price rise can be told apart from a lost promo.
- **Reconciliation check**: readable line items should sum to the printed total;
  if they don't, a page or line is missing/misread.
- **PDFs preferred** for large/multi-page invoices (exact text, real totals).
- Vendor receipt data is intentionally **not** included in this repo.

## Files

| File | Purpose |
|---|---|
| `record.py` | Files receipts into per-vendor workbooks; renders each tab; price tracking. |
| `skill/SKILL.md` | The Claude Code skill that reads receipts and drives `record.py`. |
| `examples/` | A sanitized sample input + generated output workbook. |
| `requirements.txt` | `openpyxl`, `Pillow`. |
