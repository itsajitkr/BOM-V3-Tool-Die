# BOM V3 — Tool & Die BOM (Google Apps Script)

A toolroom / bill-of-materials web app built on Google Apps Script with a
Google Sheet as the database. Used daily on the shop floor to track die
parts, stock, vendors, and shortages.

## What it does

- **BOM lookup** — search a die/part and see its full bill of materials
- **Stock tracking** — die-part stock levels with short/overdue highlighting
- **Vendor-wise view** — pending parts grouped by vendor
- **Daily alert email (8 AM)** — short die parts, overdue count, vendor
  summary, and the top 15 short parts, sent automatically
- Dark-theme responsive UI, works on phone and desktop

## Files

| File              | Purpose                                             |
|-------------------|-----------------------------------------------------|
| `Code.gs`         | Main server code, BOM logic, daily alert            |
| `Toolroom.gs`     | Toolroom ledger logic                               |
| `Database.gs`     | Data layer (Sheet / external DB via Script Props)   |
| `ToolRoomTest.gs` | Tests                                               |
| `index.html`      | Main web UI                                         |
| `toolroom.html`   | Toolroom UI                                         |
| `appsscript.json` | Apps Script manifest (Sheets advanced service)      |

## Setup

1. Create a Google Sheet for the data and copy its ID.
2. Open Extensions → Apps Script, add the `.gs` and `.html` files above.
3. In `Code.gs`, set `SHEET_ID` to your spreadsheet ID.
4. Set `ALERT_EMAILS` in `Code.gs` to the people who should get the
   daily 8 AM alert, then run `installDailyAlertTrigger()` once.
5. Deploy → New deployment → Web app.

Secrets (database password etc.) are read from Script Properties, never
hardcoded.
