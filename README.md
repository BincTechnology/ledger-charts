# Ledger Charts 2 — Excel add-in

An Excel task pane that hosts **every TradingView widget**: charts, watchlists, tickers, heatmaps, screener, symbol details, news, the economic calendar and the economic map. The FT / KPI workbooks drive it.

## How it works

| Concept | What it does |
|---|---|
| **Layout** | A named stack of widgets. Pick one from the drop-down and edit it with ✎. Built-in layouts are **Chart**, **Trade desk**, **Research**, **Positions**, **Markets**, **Trade lifecycle** and **Snapshots**. |
| **Focus symbol** | The one symbol that single-symbol widgets show. It is set three ways: by the row you select in Excel (unless 📌 pinned), by **clicking any symbol inside a widget** (e.g. a ticker-tape item re-points the chart), or by typing in the symbol box. |
| **List** | What the ticker, overview and watchlist widgets show: your **open positions** (`vwOpenTradeChains` and `tblHoldings`, shown as separate sections) or your **watchlist**. Choose under ⚙. |

| **Pop-out ⧉** | Opens any layout in its own window, which you can move to another monitor. It follows the same focus symbol and list; clicks inside it re-focus everything. Pick its layout from its own drop-down. One pop-out at a time; it closes when the pane closes. |

The pane only **reads** the workbook. The one write is the optional "open with this workbook" flag.

**Stays in step with the workbook.** The pane watches the position tables and `tableTVSymbolMap`. When a Power Query refresh or an edit changes them, the lists and exchanges update by themselves about a second after the refresh settles. As a safety net it also re-checks at most every 30 seconds while you work. ⟳ still forces an immediate reload.

## Trade lifecycle (2.2, KPI only)

One trade from open to close, with two weeks of context either side, drawn from KPI's own tables:

| Panel | Source |
|---|---|
| Underlying's daily range and close | `factWiseDailyHistory` (STK/IDX rows from Ticker) |
| Strike of every option leg (dashed; short orange, long teal), stock or futures entry price | `vwPositionPairs` |
| Markers for every ledger action, grouped by day: OPEN, ADD, ROLL, REDUCE, CLOSE, EXPIRED, ASSIGNED, with the day's net cash | `vwLedger` |
| Cumulative net P&L (cash) | `vwTradeChainSnapshots` |
| Daily risk status band (Risk Free … At Risk) | `vwOptionRiskSnapshots` |

- **Choosing the trade.** Select any row with a Trade Identifier (vwTradeChains, the ledger, a pivot cell holding the identifier), or type/pick it in the box at the top of the chart. Untick *Follow selected trade* in ✎ to keep the chart on one trade. Picking a trade also moves the focus symbol, so other widgets and *Open in TradingView* follow.
- **Settings (✎ › ⚙):** context before/after (7–90 days) and the ledger action list on/off.
- **Notes under the header** say when price history is missing or partial (Ticker hasn't harvested that symbol yet), and that futures have no price history (not in the market-data subscription); strikes, actions, P&L and risk still draw.
- **KPI only, by design.** FT never reads KPI, and the snapshot tables live only in KPI. In FT the slot says so and reads nothing.
- **Stays current.** It loads once (in chunks), then reloads about two seconds after a KPI refresh changes any of its tables.
- **Pop-out.** A pop-out set to *Trade lifecycle* shows the pane's trade; select a trade in Excel or in the pane to change it.
- Drawn with TradingView **Lightweight Charts** 5.3 (Apache-2.0, bundled in `vendor/`), not a TradingView widget, because widgets can't show ledger data or be saved as images.

### Save snapshot (2.3)

**Save snapshot** (camera, top right of the chart) saves the trade as a PNG in your OneDrive, in `Fraxional Trading/Trading Ledgers/Chart Images` (change it under ⚙ › *Snapshot folder*).

- **Name:** `<Trade Identifier>-<n>.png`, numbered after the trade's existing images, including your own `… TV-1.JPG` ones. Each `/` becomes `_` (see the gallery section).
- **The image** is always 1400 px wide whatever the pane's width, with a header (trade, strategy, window, dates, P&L) and a footer (legend, your note, when saved), so it explains itself when opened from a Journal link.
- **Caption file** `<Trade Identifier>-<n>.json` beside it: the trade, the window, every ledger action, your note, the data date and the image's link. FT and KPI can show this without reading each other.
- **Never overwrites, never deletes.** If two saves race for a number, the second takes the next one.
- **Sign-in:** Excel signs the pane in (Microsoft nested app authentication; app registration "Ledger Charts", single tenant, permission `Files.ReadWrite`). The first save may ask once; after that it's silent. No password or secret is stored in the add-in. Needs Excel for Windows 2409+ or Excel on the web with the workbook in OneDrive.
- After the first save, the header shows how many snapshots the trade has, with a link to the latest.
- Snapshots are taken in KPI only. FT and KPI both view them with the **Snapshots** gallery.

### Snapshots gallery (2.4, FT and KPI)

The **Snapshots** layout shows every image of the selected trade, newest first: Ledger Charts snapshots and your own screenshots in the Chart Images folder (e.g. `… TV-1.JPG`).

- **Choosing the trade.** Select any row with a Trade Identifier (Trade Journal, Evaluation Log, vwTradeChains, …) or a cell holding one, or type/pick it in the box.
- **Tiles** show the picture, its number (and tag), the date saved and your note. Click one to enlarge it; **‹ Older / Newer ›** step through, **Open ↗** opens it in OneDrive, **← All** goes back.
- **Pictures** come from OneDrive through Excel's sign-in (silent once you've saved a snapshot). **Notes and dates** come from the workbook's own `qChartImages` table.
- **`qChartImages`** (`kpi-bridge/qChartImages.pq`): add the same query to FT and to KPI, loaded to a table named `qChartImages`. It lists the Chart Images folder (Local or SharePoint, following `pSourceMode`), maps file names back to Trade Identifiers (`_` → `/`), and reads each snapshot's caption file. FT reads the OneDrive folder, never KPI.
- **Journal link:** in `tableJournal[Images]`:
  `=LET(id,[@[Trade Identifier]],n,IF(id="",0,COUNTIFS(qChartImages[Trade Identifier],id)),IF(n=0,"",HYPERLINK(XLOOKUP(id,qChartImages[Trade Identifier],qChartImages[Image Link],"",0,-1),n&IF(n=1," image"," images"))))`
- ✎ › ⚙ sets thumbnails per row (1–4). Refreshes itself when `qChartImages` refreshes; ⟳ reloads the pictures.
- **File names:** every `/` in a Trade Identifier is saved as `_` (OneDrive doesn't allow `/`): `/MCLJ6 NPUT 2026.01.30` → `_MCLJ6 NPUT 2026.01.30-1.png`, `VIX VCDS/VPCS 2025.05.16` → `VIX VCDS_VPCS 2025.05.16-1.png`.

## Widgets (22, all verified rendering on 2026-12-04)

| Category | Widgets | Fed by |
|---|---|---|
| Charts | Advanced Chart, Mini Chart, Seasonal Chart | focus |
| Charts | Symbol Overview (iframe) | focus symbol first, then the list |
| Watchlists | Market Summary, Market Overview, Market Data | list, one section per source table |
| Watchlists | World Market Summary | market-wide |
| Tickers | Ticker Tape, Tickers | list |
| Tickers | Single Ticker, Ticker Tag | focus |
| Heatmaps | Heatmap (S&P 500 / crypto / ETF presets), Forex Table | market-wide |
| Screeners | Screener | market-wide |
| Symbol details | Technical Analysis, Company Profile | focus |
| Symbol details | Symbol Info (iframe), Fundamental Data (iframe) | focus |
| News | News Feed | focus, or untick *Follow* for a market feed |
| Calendars / economics | Economic Calendar, Economic Map | market-wide |
| Ledger | Trade lifecycle (drawn by the pane, KPI only) | selected trade |

**Per-widget settings.** In ✎, ⚙ on a widget lists every setting TradingView's element accepts, with suggested values. Leave a setting blank to use TradingView's default. Each widget's **Follow …** box names what it follows (focus symbol, list, or focus symbol + list). Untick it to fix the widget to its own symbol(s) set in ⚙, or TradingView's default (usually AAPL) if you set none.

**Import embed code.** Design a widget in TradingView's constructor (widget-docs) and paste the embed code into ✎ › *Import embed code*. Every setting carries over exactly.

**Keep layouts to about 6–8 widgets.** TradingView throttles a page that opens many widgets at once. In testing, 32 simultaneous Technical Analysis widgets produced false "Permission denied" boxes for valid symbols, while batches of seven all loaded.

**Moving layouts between machines.** Use ⚙ › *Move layouts to another computer* to copy them to or from JSON.

## Symbols — what TradingView allows in widgets (verified live)

- **Exchange index and futures data is not licensed to widgets.** `SP:SPX`, `TVC:VIX`, `CME_MINI:MES1!` and the like show *"This symbol is only available on TradingView"*, including in the full Advanced Chart. Futures roots and index roots therefore map to two proxies:
  - **Charts and lists** use a CFD that tracks the same price level, e.g. /MES and SPX → `FOREXCOM:SPXUSD`.
  - **Technical Analysis and News Feed** reject CFDs, so they use an exchange-listed ETF, e.g. `AMEX:SPY`.

  **Open in TradingView ↗** always opens the real contract (`CME_MINI:MES1!`), where the data is available.

  | Root | Chart proxy | TA / News proxy |
  |---|---|---|
  | ES, MES, SPX, XSP | FOREXCOM:SPXUSD | AMEX:SPY |
  | NQ, MNQ, NDX | FOREXCOM:NSXUSD | NASDAQ:QQQ |
  | RTY, M2K, RUT, MRUT | FOREXCOM:US2000 | AMEX:IWM |
  | YM, MYM | FOREXCOM:DJI | AMEX:DIA |
  | CL, MCL / NG | FOREXCOM:USOIL / CAPITALCOM:NATURALGAS | AMEX:USO / AMEX:UNG |
  | GC, MGC / SI / HG | OANDA:XAUUSD / OANDA:XAGUSD / CAPITALCOM:COPPER | AMEX:GLD / AMEX:SLV / AMEX:CPER |
  | ZC / ZS / ZW | CAPITALCOM:CORN / SOYBEAN / WHEAT | AMEX:CORN / SOYB / WEAT |
  | ZN / ZB | NASDAQ:IEF / NASDAQ:TLT | same |
  | 6E / 6B | FX:EURUSD / FX:GBPUSD | AMEX:FXE / AMEX:FXB |
  | BTC, MBT | BITSTAMP:BTCUSD | NASDAQ:IBIT |
  | VIX | CAPITALCOM:VIX | CBOE:VIXY |

- **Technical Analysis and News Feed need `EXCHANGE:TICKER`.** `CSX` fails but `NASDAQ:CSX` works. Every other widget accepts bare tickers. Your ledger stores bare tickers, so add an **`Exchange`** column to `tableTVSymbolMap`.
  - Broker and data-tool spellings work: Nasdaq GS, NMS, NYSE, ARCA, NYSE Arca, BATS and so on. TradingView files NYSE Arca and NYSE American under `AMEX`, and Cboe BZX under `CBOE`; the pane converts automatically.
  - A Wisesheets or IBKR lookup can fill the column.
  - ⚙ › *Find stocks missing an exchange* produces paste-ready rows.
  - Don't guess exchanges: `NYSE:WMT` is invalid now that Walmart lists on Nasdaq.
- **Other ledger values** still resolve as before: Trade Identifier → underlying, OCC contract → underlying, `tableSymbolAliases` old → new.

### `tableTVSymbolMap` (optional, any workbook)

| Symbol | TV Symbol | Exchange |
|---|---|---|
| CSX | | Nasdaq GS |
| SPY | | ARCA |
| /MES | AMEX:SPY | |

The **TV Symbol** column overrides everything for that row. **Exchange** only qualifies a stock ticker. Changes are picked up automatically.

**KPI** reads the same table through Power Query (`kpi-bridge/vwTVSymbolMap.pq`, plus the optional `vwSymbolAliases.pq`), following the same pattern as `vwTradeStrategy`. The pane looks for `tableTVSymbolMap` first and `vwTVSymbolMap` second. Edits made in FT reach KPI after FT is saved and KPI is refreshed.

## Files

| File | Purpose |
|---|---|
| `manifest.xml` | Points Excel at the hosted pane and adds **Home › Charts › Ledger Charts**. |
| `taskpane.html / .css / .js` | The pane. |
| `widgets.js` | The widget catalog: tags, attributes and defaults taken from TradingView's own modules, plus how each widget is fed, layouts and the embed-code parser. |
| `symbols.js` | Turns ledger values into TradingView symbols: proxies, exchanges, overrides. |
| `lifecycle.js` | Trade lifecycle: reads KPI's tables into a per-trade model and draws it. |
| `snapshots.js` | Save snapshot: image, numbering, caption file, Excel sign-in, OneDrive (Microsoft Graph). |
| `vendor/` | TradingView Lightweight Charts 5.3.0 (Apache-2.0) and Microsoft Authentication Library for the browser 5.31.0 (MIT), each with its licence. |
| `assets/`, `README.html` | Icons and the support page. |
| `kpi-bridge/` | Power Query bridges for KPI (not uploaded to GitHub). |
| `test/` | `node --test test/symbols.test.js test/widgets.test.js test/lifecycle.test.js test/snapshots.test.js`, `python3 test/run_harness.py` and `python3 test/run_lifecycle.py` (real KPI data; needs `test/_data/kpi_extract.json`, which holds account data and is never uploaded). Not needed at runtime. |

## Deploy / update

The site is hosted at `https://binctechnology.github.io/ledger-charts`; the manifest already points there.

1. In the GitHub repo `ledger-charts`, upload every file in this folder except `test/` and `kpi-bridge/`, overwriting the old ones (2.2–2.3 add `lifecycle.js`, `snapshots.js` and the `vendor/` folder — drag the folder in as a whole). Then **Commit changes**.
2. Wait about 1–10 minutes for GitHub Pages to update. Then check that `https://binctechnology.github.io/ledger-charts/taskpane.html` shows the pane with a chart.
3. **First install:** load `manifest.xml` through the Microsoft 365 admin center (Settings › Integrated apps › Upload custom apps). Alternatively, use a shared-folder catalog: File › Options › Trust Center › Trusted Add-in Catalogs, then Home › Add-ins › More Add-ins › SHARED FOLDER.
   **Updating from v1:** the manifest version changed to 2.0.0.0, so re-upload it in the admin center (or replace the file in the shared folder). If Excel keeps showing the old pane, close Excel and clear `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`.

Your v1 settings (watchlist, tables, theme) carry over automatically.

## Requirements

Excel for Microsoft 365 with ExcelApi 1.9+; build 2604 qualifies. Stock data in widgets is delayed (TradingView's exchange licensing); forex and crypto are real-time.
