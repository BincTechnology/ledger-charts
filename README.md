# Ledger Charts 2 — Excel add-in

An Excel task pane that hosts **every TradingView widget**: charts, watchlists, tickers, heatmaps, screener, symbol details, news, the economic calendar and the economic map. The FT / KPI workbooks drive it.

## How it works

| Concept | What it does |
|---|---|
| **Layout** | A named stack of widgets. Pick one from the drop-down and edit it with ✎. Built-in layouts are **Chart**, **Trade desk**, **Research**, **Positions** and **Markets**. |
| **Focus symbol** | The one symbol that single-symbol widgets show. It is set three ways: by the row you select in Excel (unless 📌 pinned), by **clicking any symbol inside a widget** (e.g. a ticker-tape item re-points the chart), or by typing in the symbol box. |
| **List** | What the ticker, overview and watchlist widgets show: your **open positions** (`vwOpenTradeChains` and `tblHoldings`, shown as separate sections) or your **watchlist**. Choose under ⚙. |

| **Pop-out ⧉** | Opens any layout in its own window, which you can move to another monitor. It follows the same focus symbol and list; clicks inside it re-focus everything. Pick its layout from its own drop-down. One pop-out at a time; it closes when the pane closes. |

The pane only **reads** the workbook. The one write is the optional "open with this workbook" flag.

**Stays in step with the workbook.** The pane watches the position tables and `tableTVSymbolMap`. When a Power Query refresh or an edit changes them, the lists and exchanges update by themselves about a second after the refresh settles. As a safety net it also re-checks at most every 30 seconds while you work. ⟳ still forces an immediate reload.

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
| `assets/`, `README.html` | Icons and the support page. |
| `kpi-bridge/` | Power Query bridges for KPI (not uploaded to GitHub). |
| `test/` | `node --test test/symbols.test.js test/widgets.test.js` and `python3 test/run_harness.py`. Not needed at runtime. |

## Deploy / update

The site is hosted at `https://binctechnology.github.io/ledger-charts`; the manifest already points there.

1. In the GitHub repo `ledger-charts`, upload every file in this folder except `test/` and `kpi-bridge/`, overwriting the old ones. Then **Commit changes**.
2. Wait about 1–10 minutes for GitHub Pages to update. Then check that `https://binctechnology.github.io/ledger-charts/taskpane.html` shows the pane with a chart.
3. **First install:** load `manifest.xml` through the Microsoft 365 admin center (Settings › Integrated apps › Upload custom apps). Alternatively, use a shared-folder catalog: File › Options › Trust Center › Trusted Add-in Catalogs, then Home › Add-ins › More Add-ins › SHARED FOLDER.
   **Updating from v1:** the manifest version changed to 2.0.0.0, so re-upload it in the admin center (or replace the file in the shared folder). If Excel keeps showing the old pane, close Excel and clear `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`.

Your v1 settings (watchlist, tables, theme) carry over automatically.

## Requirements

Excel for Microsoft 365 with ExcelApi 1.9+; build 2604 qualifies. Stock data in widgets is delayed (TradingView's exchange licensing); forex and crypto are real-time.
