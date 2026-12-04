# Ledger Charts — Excel add-in

A task pane for the FT / KPI / Ticker workbooks that shows TradingView charts driven by the workbook:

| Mode | What it charts |
|---|---|
| **Selection** | The symbol in the row you select. Inside a table it reads that row's `Symbol` column, falling back to `Trade Identifier` or `OCC Contract` (so `Open Option Risk` rows work too). Outside a table it charts an upper-case ticker typed in the cell. 📌 pins the chart. |
| **Positions** | Every distinct symbol in `vwOpenTradeChains` and `tblHoldings` (configurable in ⚙), as a tabbed overview. |
| **Watchlist** | A free-text list kept in ⚙ settings. |

The pane only **reads** the workbook. The one exception is the optional "open this pane automatically" checkbox, which stores Office's own auto-open flag in that workbook.

## Files

| File | Purpose |
|---|---|
| `manifest.xml` | Tells Excel where the add-in lives and adds the **Home › Charts › Ledger Charts** button. |
| `taskpane.html / .css / .js` | The pane. |
| `symbols.js` | Turns ledger values into TradingView symbols (pure logic, unit-tested). |
| `assets/` | Ribbon icons. |
| `README.html` | Support page that the manifest links to. |
| `test/` | `node --test test/symbols.test.js` and `python3 test/run_harness.py`. Not needed at runtime. |

## How ledger values become chart symbols

| Ledger value | Charted as |
|---|---|
| `AAPL`, `BRK.B` | `AAPL`, `BRK.B` (TradingView picks the primary listing) |
| `NASDAQ:AAPL` | passed through unchanged |
| `/MESZ5`, `/MES` | `CME_MINI:MES1!`. The month/year code is stripped the same way `vwLedger` does it, and the continuous front month is charted. |
| `SPX`, `NDX`, `RUT`, `VIX`, `XSP`, `MRUT` | `SP:SPX`, `NASDAQ:NDX`, `TVC:RUT`, `TVC:VIX`, `CBOE:XSP`, `TVC:RUT` |
| `AAPL260918C00200000` | `AAPL` (the underlying) |
| `CSX ICS 2026.08.12` | `CSX` (the first token of the Trade Identifier) |
| Old symbol listed in `tableSymbolAliases` | its New Symbol |

**Overrides.** Add an Excel table named `tableTVSymbolMap` with columns `Symbol` and `TV Symbol` to any workbook, then press ⟳ in the pane. Overrides win over everything else, including futures roots (key the row as `/MES`). Use them in these cases:
- a futures root that isn't built in (the status line warns "unmapped future root");
- a symbol whose exchange feed isn't licensed for embedded widgets. In that case the widget says the symbol is only available on TradingView; map it to an alternate feed or an ETF proxy.

## Deploy (one-time)

### 1. Host the files on HTTPS (GitHub Pages)
1. Create a GitHub repo named `ledger-charts`. It must be public unless your GitHub plan includes Pages for private repos. The repo holds code only, never workbook data.
2. Upload everything in this folder **except** `test/`.
3. Go to Settings › Pages › Deploy from branch › `main` / root. The site will be at `https://<github-user>.github.io/ledger-charts/`.
4. Check that `https://<github-user>.github.io/ledger-charts/taskpane.html` loads in a browser. You should see a watchlist overview.

### 2. Point the manifest at it
Already done: `manifest.xml` points at `https://binctechnology.github.io/ledger-charts`. If you ever move hosts, Find & Replace that base URL and bump `<Version>`; never change the `<Id>`.

### 3. Install the manifest in Excel (choose one)

**A. Microsoft 365 admin center.** Best when you use several machines. It installs on every machine you sign in to.
admin.microsoft.com › Settings › Integrated apps › Upload custom apps › *Office Add-in* › upload `manifest.xml` › assign it to yourself. This needs a Global admin (or Exchange admin) role on the tenant. It can take up to 24 hours to appear; after that it shows under **Home › Charts**.

**B. Shared-folder catalog.** Takes about 5 minutes and covers one machine.
1. Create `C:\AddinCatalog`. Open Properties › Sharing › Share and note the network path, e.g. `\\DESKTOP-7C19KL0\AddinCatalog`.
2. In Excel, go to File › Options › Trust Center › Trust Center Settings › Trusted Add-in Catalogs. Enter the network path as the Catalog Url › Add catalog › tick **Show in Menu** › OK. Restart Excel.
3. Copy `manifest.xml` into the folder.
4. Go to Home › Add-ins › More Add-ins › **SHARED FOLDER** › Ledger Charts › Add.

## Updating
- **HTML/JS/CSS changes.** Push them to GitHub. They apply the next time the pane opens, after GitHub Pages' cache expires (about 10 minutes). If Excel keeps an old copy, close Excel and clear `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`.
- **Manifest changes.** Bump `<Version>` and re-upload the manifest (A) or replace the file (B).

## Requirements
Excel for Microsoft 365 with ExcelApi 1.9 or later (table-aware selection). Your build, 2604, qualifies.
