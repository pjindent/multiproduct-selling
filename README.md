# Inventory Hub - Listings Exporter

A Chrome extension that reads **your own** listings on Mercari, OfferUp, Depop, Vinted and eBay and exports them to one CSV.
It is read-only: it only scrolls, clicks page/tab controls and reads text. It never edits, lists, boosts or deletes.

`listings-inventory.xlsx` is the master workbook (Summary tab + one tab per platform).

## Install (load unpacked)
1. Download and unzip `inventory-hub-extension.zip` (or clone this repo).
2. In Chrome go to `chrome://extensions` and turn on **Developer mode** (top right).
3. Click **Load unpacked** and pick the unzipped folder (the one containing `manifest.json`).
4. Pin the extension from the puzzle-piece menu.

After changing files, click the reload icon on the extension card, then refresh the marketplace tab.

## Use
| Platform | Open this page | Then |
|---|---|---|
| Mercari | Your listings (`mercari.com/mypage/listings/active/`) | **Scan everything**: Active, Inactive, Sold, In progress, all pages |
| OfferUp | My items (`offerup.com/accounts/selling` / My items) | **Scan everything**: Active, Sold, Archived tabs |
| Depop | Your shop (`depop.com/<your-username>/`) | **Scan everything**: scrolls Selling, and Sold if the tab exists |
| Vinted | Your profile (`vinted.com/member/<your-id>`) | **Scan everything**: Active, Drafts and Sold filters |
| eBay | Seller Hub listings (`ebay.com/sh/lst/active`) | **Scan everything**: Active, Unsold and Sold, all pages. Set Items per page to 200 to make it faster. |

Then **Download CSV**. Items from all platforms collect in one list until you press **Clear saved**.

If a scan finds nothing or misses fields, press **Debug sample** and send the text it shows.

## Files
- `manifest.json` – extension config
- `content.js` – Mercari reader
- `content-offerup.js` – OfferUp reader
- `content-depop.js` – Depop reader
- `content-vinted.js` – Vinted reader
- `content-ebay.js` – eBay Seller Hub reader
- `popup.html`, `popup.js` – the popup buttons and CSV export

## Daily sync macro (Excel)
`vba/ListingSync.bas` is a VBA module for the master workbook. Import it (Alt+F11, File > Import File), save as .xlsm,
and run `SyncListings`. It reads `<workbook folder>\<platform>\listing.csv` for mercari, offerup, vinted, ebay, poshmark
and depop, adds new listings, updates status, and for every newly sold item builds a `Sold yyyy-mm-dd` sheet with links
to the same item on the other platforms (matched by title, stock code, style number and size; green = strong, yellow = check).
