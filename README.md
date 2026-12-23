# sheets-inventory-reorder

An inventory and reorder planner that lives inside **Google Sheets**. Paste your product list and your sales export, click **Inventory > Recalculate**, and get one row per SKU with sales velocity, days of stock, reorder point, a suggested purchase quantity, its cost and the date the item runs out, colour-coded `URGENT / REORDER / OK / OVERSTOCK / NO SALES`.

No add-on to install, no external service: it is a Google Apps Script bound to the spreadsheet, so the data never leaves the owner's Google account. Optional: a daily automatic recalculation and an email alert when a SKU becomes URGENT.

## What the Reorder sheet shows

| SKU | Stock | Units/day | Days of stock | Reorder point | Status | Suggested order | Order cost | Runs out on |
|---|---|---|---|---|---|---|---|---|
| CAN-8-VAN | 140 | 7.84 | 18 | 220 | **URGENT** | 792 | 5,702.40 | 2027-01-09 |
| CAN-8-CED | 410 | 4.49 | 91 | 126 | OK | 0 | 0 | 2027-03-23 |
| ... | | | | | | | | |
| ACC-WARM | 530 | 0.51 | 1037 | 36 | OVERSTOCK | 0 | 0 | 2029-10-26 |

(Sample store, 13 SKUs, with a 2x seasonal factor because the peak season is starting. Load it with **Inventory > Load sample data**.)

## How the numbers are computed

- **Units/day** = units sold in the lookback window (default 90 days) / lookback days × seasonal factor.
- **Days of stock** = stock on hand / units per day.
- **Reorder point** = units/day × (lead time days + safety days). When stock is at or below it, it is time to order.
- **Status**: `URGENT` if stock ≤ reorder point and the item runs out before a new order could arrive (days of stock < lead time); `REORDER` if stock ≤ reorder point; `OVERSTOCK` if more than a year of stock; `NO SALES` if nothing sold in the window; otherwise `OK`.
- **Suggested order** = enough to cover lead time + safety days + one more lookback window, minus stock on hand, rounded up to the case size.

All parameters are editable in the **Settings** sheet: `lookback_days`, `seasonal_factor`, `alert_email`, `min_order_qty`. Per-SKU inputs (lead time, safety days, case size, unit cost) live in **Products**.

## Setup (5 minutes)

1. Open a new Google Sheet → **Extensions > Apps Script**.
2. Delete the default code, paste the contents of `src/Code.gs`, save, and reload the spreadsheet.
3. A new **Inventory** menu appears. Click **Create template** (or **Load sample data** to see it working).
4. Fill **Products** (SKU, product, category, unit cost, stock on hand, lead time days, safety days, case size) and paste your order lines into **Sales** (date, SKU, units). Shopify, WooCommerce and Amazon exports all have these three columns.
5. **Inventory > Recalculate reorder list**.

Optional: **Inventory > Schedule daily recalc** runs it every morning at 8:00; set `alert_email` in Settings to receive a mail listing the URGENT SKUs. Google will ask you to authorise the script the first time (it only touches this spreadsheet and, if you enable it, sends email from your account).

## Files

- `src/Code.gs`: the whole script (menu, calculation, template, sample data, scheduling, alert).
- `examples/sample_reorder.csv`: the Reorder sheet produced from the sample data.

## Adapting it

- Different column names in your export: rename the headers in **Sales** to `Date, SKU, Units`, or add a mapping in `readTable()`.
- Several warehouses or suppliers: add a column to Products and group in `recalculate()`.
- Want it in Excel instead of Google Sheets? The same logic ports to Power Query or a Python script; ask.

## License

MIT
