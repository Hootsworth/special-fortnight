# Dollar journal

USD-to-INR exchange rate ledger by date using the [Frankfurter v2 API](https://api.frankfurter.dev/v2/rates) (FBIL reference rate or blended central bank rate), with manual overrides for SBI TT buying rates in accounting.

- **Web app:** https://usdollar.singulr.tech/ (`index.html`) — Google Sheets-style USD→INR ledger with keyboard navigation, formula bar, TSV/CSV copy-paste, column resizing & sorting, undo/redo, static rate locking, and live totals
- **Excel add-in:** `excel/` (hosted from `https://usdollar.singulr.tech/excel/`)
- **Google Sheets extension:** `google-sheets/` (Apps Script)

## Rate options

- **Rule (`rule`):** `"same"` (date received, default) or `"prev"` (last day of the previous month). Weekends and holidays automatically fall back to the latest published rate within the preceding 14 days.
- **Source (`source`):** `"fbil"` (FBIL reference rate, India — default) or `"blended"` (blended central bank rate).
- **Manual override (`ownRate`):** Enter your bank's SBI TT buying rate in column H (`Your own rate`). It always takes precedence over the fetched rate.

## Google Sheets setup

1. Open your Google Sheet and go to **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with [`google-sheets/Code.gs`](google-sheets/Code.gs).
3. Click **+** next to Files → **HTML**, name it `Sidebar`, and paste [`google-sheets/Sidebar.html`](google-sheets/Sidebar.html).
4. Optional (for least-privilege OAuth scopes): in **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then replace it with [`google-sheets/appsscript.json`](google-sheets/appsscript.json).
5. Save, reload the spreadsheet, and open **Dollar Journal → Open sidebar** (or **Insert ledger template**).

### Google Sheets custom functions

```excel
=USDINR_RATE(A5, D5, E5)
=USDINR_RATE_DATE(A5, D5, E5)
=USDINR_CONVERT(C5, A5, D5, E5, H5)
```

All three accept single cells or ranges (for spill/array formulas). Rates are cached for 6 hours via `CacheService`. For auditable month-end/tax close, save entries as **Static values** (or run **Dollar Journal → Fill missing rates (static)**).

## Microsoft Excel setup

The add-in uses a shared runtime (task pane + custom functions) hosted directly on this repository's GitHub Pages site (`https://usdollar.singulr.tech/excel/`). Download [`excel/manifest.xml`](excel/manifest.xml) (or raw from `https://usdollar.singulr.tech/excel/manifest.xml`) and sideload it:

- **Excel on the web:** Open a workbook → **Home → Add-ins → More Add-ins → Manage My Add-ins → Upload My Add-in** → select `manifest.xml`.
- **Excel on Mac:** Copy `manifest.xml` into `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`, then restart Excel and open **Home → Add-ins**.
- **Excel on Windows:** Put `manifest.xml` in a trusted network share folder and add it under **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**, then insert it from **Home → Add-ins → Shared Folder**.

Once loaded, click **Dollar Journal** on the **Home** tab to insert the ledger template, add single/bulk entries, or lock/refresh static rates.

### Excel custom functions

```excel
=DOLLARJOURNAL.RATE(A5, D5, E5)
=DOLLARJOURNAL.RATE_DATE(A5, D5, E5)
=DOLLARJOURNAL.CONVERT(C5, A5, D5, E5, H5)
```

Both Excel date cells and `"YYYY-MM-DD"` text values are accepted.

## Tax note

For Indian tax filing, rules use the SBI TT buying rate, which differs slightly from FBIL and blended central bank rates. Enter the applicable SBI TT buying rate under **Your own rate** (column H) and confirm with your CA which date rule applies to you.
