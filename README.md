# Onyx AuthNet Deposit Builder

A static web dashboard (HTML + CSS + JavaScript, no server) that builds the QBO
deposit-import sheet for the **Onyx** account from the new Authorize.Net portal export.

The output workbook has the same layout as the existing First Citizen (FC) output:
one sheet, `Sales_Authnet`, with these 14 columns:

| Col | Header | Source |
|---|---|---|
| A | Deposit No | `AN` + settlement MMDD |
| B | Deposit To Account | `Onyx Clearing Account` |
| C | Date | settlement date (MM/DD/YYYY) |
| D | Received From | QBO Customer |
| E | Linked Transaction Type | `SalesReceipt` / `RefundReceipt` |
| F | Line Amount | QBO Amount |
| G | Currency Code | `USD` |
| H | Linked Transaction Number | QBO No. (e.g. `Woo Order#88715`) |
| I | dattt | settlement date |
| J | File Amount | Authorize.Net Settlement Amount (negative for refunds) |
| K | Discount | formula `=F-J` |
| L | Order Total Tax Amount | Woo Order Total Tax Amount |
| M | QBSalesTax | QBO Sales tax |
| N | TaxDiff | formula `=L-M` (0 for refunds) |

## Use it

1. Open `index.html` in a browser (or the GitHub Pages URL).
2. Upload:
   1. **WooCommerce** order export (`orders-….csv`)
   2. **QBO** transaction list (`sales.xls`)
   3. **Authorize.Net** transaction download from the new portal (`Transaction_….xlsx`)
3. Click **Build & download workbook**. The file `AuthorizeNet_DD_Mon_output.xlsx` downloads,
   and a preview with the differences highlighted appears on the page.

Everything runs in the browser. No file is uploaded to any server.

## Rules

- New portal status `Charge` = settled sale; `Decline` is skipped.
  (Old-portal statuses `Settled Successfully` / `Credited` are also accepted.)
- Refund rows (`Refund` / `Credit` status or type) become negative `RefundReceipt` lines.
- Portal **Invoice Number** is matched to the order number after `#` in QBO **No.**
  (leading zeros ignored). Duplicate retries of the same order are counted once.
- A settled portal row with no QBO receipt is left out and listed on screen.

## Publish on GitHub Pages

Push this folder to a repo → **Settings → Pages** → Source: `main` branch, `/ (root)`.

## Files

- `index.html` — page
- `style.css` — styles
- `app.js` — UI (file pickers, download, preview)
- `authnet-core.js` — reconciliation and workbook logic
- SheetJS (`xlsx.full.min.js` 0.20.3) is loaded from cdn.sheetjs.com.
