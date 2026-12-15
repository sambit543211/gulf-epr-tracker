# Gulf RRBO & EPR Tracker

A web dashboard for senior management to follow progress on RRBO procurement, EPR credits, savings, plant storage and used-oil collection. It reads the **Gulf RRBO & EPR Tracking System** Excel workbook (v17 layout) directly, so the team keeps working in Excel and the dashboard always shows the latest file.

## What it shows

| Tab | For management |
|---|---|
| **Summary** | Clickable tiles for the selected month (RRBO ordered, arrived, still to arrive, savings committed and realised, EPR transferred) with change vs the previous month, a **Needs attention** list, plant storage, a 6-month sourcing trend, collection snapshot, savings by re-refiner and EPR credits secured vs liability |
| **Sourcing (POs)** | POs raised this month, earlier, or all; received / dispatched / not dispatched split; every PO with received, balance, arrival or expected date (past-due flagged), EPR and savings realisation (Realised / Partly realised / Not yet realised), progress trail and click-through timeline; CSV; re-refiner scorecard (fill rate, average days PO → arrival, price, saving) |
| **Plant Capacity** | Per plant: stock now, free space, open POs, usage run-rate, an 8-week stock projection against tank capacity, expected arrivals with running stock and "fits in tank?", arrived vs used by month |
| **Consumption** | RRBO used by month and plant against a plan (if the workbook has one) or the run-rate, plan vs actual by plant and product, blend log |
| **Collection** | Used oil collected, barrels, EPR / RRBO expected, all-in cost per litre, where it came from (by source), pickups table, lead pipeline and open leads |
| **OEM Liability** | EPR liability by OEM, used oil collected and EPR credits matched to each OEM by name, coverage, and collections not linked to an OEM |
| **Data Checks** | The workbook's own model checks, PO rows with data issues (with the workbook row to fix), collection rows with gaps and how far behind the blend log is |

One **Month** and **Plant** selector drives every view. **Monthly pack (PDF)** prints all six views for the selected month in one go (open the app in its own tab to use it).

### Optional workbook tables

The tracker reads these if they exist (any sheet, headings must match):

- **Expected Delivery Date** column in RRBO Procurement. Without it, the expected date of an open PO is estimated as PO date + that re-refiner's average delivery days so far (all-PO average if it has no deliveries, else 30 days) and marked "estimate".
- **Consumption plan**: `Month | Plant | Product | Planned RRBO (MT)` (Product optional). Without it, Consumption shows the run-rate (average of the last 3 logged months).
- **OEM liability**: `OEM | Liability (MT) | Period` (Period optional). Without it, the OEM Liability tab explains how to add one.

Commercial figures (prices, PO numbers, liability) are confidential: keep this repository private and do not commit OEM liability data.

Filters (plant, re-refiner, entry month) apply to the Overview and PO Tracker. **Print / PDF** prints the current view in A4 landscape.

## Updating the data

1. Open the tracker and click **Update data (Excel)**.
2. Choose the latest tracking workbook. Save it in Excel first so formula results are up to date.

The file is read **inside the browser only** and is not uploaded anywhere. The browser remembers the last file on that device. **Use bundled data** switches back to the built-in snapshot.

To change the snapshot that everyone sees by default, run:

```bash
node tools/bundle-workbook.js path/to/Gulf_RRBO_EPR_Tracking_System_v18.xlsx
```

Then commit and redeploy. The parser finds tables by their **column headings**, not by cell positions, so adding rows or moving sections is fine. Renaming a heading the tracker uses, such as `Entry ID`, `PO Qty (MT)` or `Delivered? Yes / No`, needs a matching change in `js/parser.js`.

## How figures are derived

- **Savings** come from the procurement journal columns *Total Net Committed / Realised Saving* and *Savings Pending Realisation*. They match the workbook's Dashboard "since start" view.
- **PO status**:
  - *Cancelled*: the remark mentions cancellation.
  - *Completed*: Delivered = Yes and all EPR credits transferred.
  - *Delivered – EPR pending*: delivered, but credits still due.
  - *Arrived – confirm delivery*: an arrival date is entered, but Delivered is not Yes.
  - *In transit*: a dispatched quantity is entered.
  - *Awaiting dispatch*: none of the above.
- **Received / stock / pipeline** follow the workbook rule: only `Delivered? = Yes` counts as received. Pipeline is the PO quantity of active, undelivered POs.
- **Needs attention** flags:
  - plants whose stock or stock + pipeline exceeds tank capacity
  - POs not dispatched more than 30 days after release
  - POs with EPR credits but no EPR rate, with the estimated understatement
  - delivered POs still awaiting EPR transfer
  - arrival dates not confirmed as delivered
  - workbook checks marked REVIEW

## Running it

It is a static site with no build step. Any of these work:

- Open `index.html` directly in a browser.
- `python3 -m http.server`, then open http://localhost:8000.
- Deploy the folder to any static host, such as GitHub Pages, Vercel, Netlify or an internal web server.

## Structure

```
index.html              page shell
css/styles.css          Gulf-branded styles (navy #192C76, orange #FF7403, light blue #93DAFE)
js/parser.js            workbook → data model (finds tables by header labels)
js/app.js               views, charts, filters, export
data/default-workbook.js bundled workbook snapshot (base64)
vendor/                 SheetJS (xlsx 0.18.5) and Chart.js 4 (bundled, works offline)
tools/bundle-workbook.js refresh the bundled snapshot
```

Note: SheetJS 0.18.5 is the last version published to npm. Newer versions with security fixes ship only from cdn.sheetjs.com. Swap `vendor/xlsx.full.min.js` for 0.20.x when that host is reachable, especially if the tracker will ever open files from outside the team.

**Confidentiality:** the bundled snapshot contains commercial data (supplier prices, PO numbers). Host the tracker where only intended viewers can open it.
