# Procurement Tracker

Turns your weekly export into a single, self-contained **`Procurement_Tracker.html`**
you can email. Recipients just double-click it — no install, no internet, no Excel needed.
It has **all PR lines embedded** (currently ~49,000) with smart search, filters, a lifecycle
detail view, and CSV export.

Current build: **49,372 rows · 38 columns · ~2.5 MB**.

---

## Weekly refresh (30 seconds)

1. Drop your fresh export (**any `.xlsx`**) into this folder — `Tracker_App`.
   The build automatically uses the **newest** `.xlsx` here, so the name doesn't matter.
2. **Double-click `Build Tracker.command`** — a window opens, builds, and shows the result.
   *(Or, in a terminal inside this folder: `npm run build`.)*
3. Email the regenerated **`Procurement_Tracker.html`**.

That's it. Everything below is only if you want to change something.

---

## What the recipient gets

- **Search box** — type an Indent No., PO Number, Item No., part of a Description, vendor,
  factory code, etc. Multiple words are AND-matched. A synonym map understands common terms
  (`pr` = indent, `wh` = warehouse, `pending`, `awb`/`bl`, `vendor`/`supplier`…).
- **Filter dropdowns** — auto-created for the useful categorical columns (Indent Status, Factory,
  Buyers, Pending With, Uom, OL location/status, Import/India, …). Filters and search combine.
- **Results table** — sortable columns, paginated (50/100/200/500 per page).
- **Click any row** → a side panel shows every kept field for that PR line, grouped by
  **PR → Purchase Order → Warehouse → Shipment → Overall**.
- **Export CSV** — downloads the current filtered view (all kept columns) to open in Excel.
- Press `/` to jump to search; `Esc` closes the detail panel.

---

## Choosing which columns appear

Open **`build.js`** and edit **`CONFIG.include`** near the top — it's your "required columns"
list (exact header text, in the order you want). Only these are kept; everything else is dropped.

- **Empty or single-value columns are dropped automatically**, even if you list them. (That's why
  `ETD`, `Form M Requisition Date`, and `Form M Received Date` don't appear — they have no data in
  the current file. They're kept in the list so they'll reappear automatically if a future export
  fills them in.)
- **`CONFIG.tableColumns`** — which columns show in the results grid (all kept columns always show
  in the detail panel).
- **`CONFIG.labels`** — friendly display names, e.g. `Buy-from Vendor Name` → `Vendor`.
- Column **type** (text / number / date), which columns become **filter dropdowns**, and the
  **lifecycle stage** grouping are all detected automatically. You can force any of them with
  `CONFIG.typeOverride` / `CONFIG.stageOverride` if needed.

If a name in `include` doesn't exactly match a sheet header, the build prints a warning listing it.

---

## Password-protecting the file

By default the tracker is **not** password protected (same as before). To turn it on, set a
password when building — the recipient must enter it before the tracker unlocks:

```
TRACKER_PASSWORD='your-password-here' npm run build
```

(Or set `CONFIG.password` directly in `build.js` instead of using the environment variable —
but then avoid committing that file anywhere the password shouldn't be visible.)

This is **real encryption**, not just a UI prompt: the entire embedded dataset is encrypted with
AES-256-GCM, using a key derived from your password via PBKDF2 (250,000 iterations). Without the
correct password, the data inside the HTML file is unreadable ciphertext — even to someone who
opens the file's source directly. Build output will say `Password ENABLED` when it's on.

Trade-offs to know:
- There's **one shared password** for everyone you send the file to (no per-person accounts —
  that would need a real server, which conflicts with "no database, fully offline").
- Anyone who has *both* the file and the password can still view and re-export the full dataset —
  this protects against **casual/accidental exposure** (e.g. an email forwarded to the wrong
  person), not against a determined recipient redistributing data they were trusted with.
- Share the password separately from the file itself (e.g. a different channel/message), not in
  the same email as the attachment.
- To go back to an unprotected build, just run `npm run build` without `TRACKER_PASSWORD` set and
  with `CONFIG.password` left empty.

---

## How it stays small & offline

The build keeps only your chosen columns, formats dates to match Excel, then **gzip-compresses**
the data and embeds it as text. The HTML unzips it in the browser using a built-in API
(`DecompressionStream`) — no libraries are downloaded. ~22 MB of raw data → a **~2.5 MB** file.

**Browser requirement:** any 2023-or-newer Chrome, Edge, Safari, or Firefox. Very old browsers
show a friendly "please use a modern browser" message instead of data.

---

## Notes

- Only the **build step** uses `node_modules` (the `xlsx` reader). The shipped HTML has **zero**
  dependencies. Don't email `node_modules`, `build.js`, or `template.html` — just the HTML.
- Dates are shown exactly as Excel displays them (e.g. `28-Nov-2023`).
- Data-hygiene FYI: one source row (a single line out of ~49k) has its cells shifted into the wrong
  columns in the Excel, so a few fields show mismatched text. Fix that row in the source if you like;
  it doesn't affect anything else.

---

## Files

| File | Purpose |
|------|---------|
| `build.js` | The builder — edit `CONFIG.include` to choose columns, or set a password. |
| `template.html` | The app shell/UI that data is injected into. |
| `assets/aig_logo.svg` | The AIG logo shown in the header/favicon — swap this file to change it. |
| `Build Tracker.command` | Double-click to rebuild (macOS). |
| `package.json` | Declares the one build dependency + `npm run build`. |
| your `*.xlsx` | Your export (newest one in the folder is used). |
| **`Procurement_Tracker.html`** | **The output you email.** |
