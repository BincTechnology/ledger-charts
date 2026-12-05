/*
 * Ledger Charts — Trade lifecycle view.
 *
 * Draws one trade from open to close (plus a few weeks of context) from the ledger's own data:
 *   - the underlying's daily range and close           factWiseDailyHistory (Ticker, bridged into KPI)
 *   - every leg's strike (or stock/futures entry price)  vwPositionPairs
 *   - every ledger action, grouped by day                vwLedger
 *   - cumulative net P&L (cash)                          vwTradeChainSnapshots   (KPI only)
 *   - daily risk status                                  vwOptionRiskSnapshots   (KPI only)
 *
 * It is drawn with TradingView Lightweight Charts (open source, our own data), not a TradingView
 * widget: widgets can't show ledger data and can't be captured as an image.
 *
 * The model builder is pure (no Office/DOM) so it is unit-tested against real KPI extracts.
 * KPI-only by design: FT never reads KPI, so in FT the pane says where to look instead.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.LedgerLifecycle = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // ------------------------------------------------------------------ tables read from the workbook
  // `names` are tried in order (a materialised "...Local" copy first where KPI has one).
  // `need` columns must exist; the others are read when present.
  var TABLES = {
    chains: { names: ["vwTradeChains"],
              need: ["Trade Identifier", "Symbol", "Open Date"],
              opt: ["Account", "Net PnL", "Close Date", "Initial Trade Strategy", "Trade Status", "Days In Trade",
                    "ManagedTradeCount", "WinLoss"] },
    ledger: { names: ["vwLedgerLocal", "vwLedger"],
              need: ["Trade Identifier", "Trade Date", "Action"],
              opt: ["Symbol", "Exp Date", "Strike Price", "Option Type", "Quantity", "Trade Price", "Trade Amount", "Investment Type",
                    "Active Trade", "Initial Trade Strategy", "Account"] },
    legs:   { names: ["vwPositionPairs"],
              need: ["Trade Identifier", "Open Trade Date"],
              opt: ["ContractKey", "Close Trade Date", "PositionType", "Exp Date", "Strike Price", "Option Type",
                    "Classified Product", "Open Quantity", "Open Trade Price"] },
    pnl:    { names: ["vwTradeChainSnapshotsLocal", "vwTradeChainSnapshots"],
              need: ["Trade Identifier", "AsOfDate", "Cum Net PnL"], opt: [] },
    risk:   { names: ["vwOptionRiskSnapshots", "vwOptionRiskSnapshots_1"],
              need: ["Trade Identifier", "AsOfDate", "Risk Status"], opt: [] },
    prices: { names: ["factWiseDailyHistoryLocal", "factWiseDailyHistory"],
              need: ["Symbol", "As of Date (yyyy-mm-dd)", "Last (Close)", "Investment Type"],
              opt: ["Bid (Low)", "Ask (High)"] }
  };
  // vwTradeChainSnapshots exists only in KPI; its absence means "this is FT" (or another workbook).
  var KPI_MARKER = "pnl";

  var RISK_COLORS = {          // colour + plain-language meaning of vwOptionRiskSnapshots[Risk Status]
    "Risk Free":  "#2e9e6b",
    "Both Sides": "#58b38a",
    "Call Side":  "#d9a441",
    "Put Side":   "#d9a441",
    "At Risk":    "#e0703a"
  };
  var EVENT_STYLE = {
    OPEN:     { color: "#2e9e6b", shape: "arrowUp",   pos: "belowBar" },
    ADD:      { color: "#2e9e6b", shape: "arrowUp",   pos: "belowBar" },
    ROLL:     { color: "#d98a2b", shape: "circle",    pos: "belowBar" },
    REDUCE:   { color: "#4c8dff", shape: "arrowDown", pos: "aboveBar" },
    CLOSE:    { color: "#e05252", shape: "arrowDown", pos: "aboveBar" },
    EXPIRED:  { color: "#8a94a6", shape: "square",    pos: "aboveBar" },
    ASSIGNED: { color: "#9b6bd6", shape: "square",    pos: "aboveBar" },
    EXERCISED:{ color: "#9b6bd6", shape: "square",    pos: "aboveBar" },
    STOCK:    { color: "#4c8dff", shape: "circle",    pos: "belowBar" },
    DIV:      { color: "#2bb3a3", shape: "circle",    pos: "aboveBar" }
  };

  // ------------------------------------------------------------------ dates
  var DAY = 86400000;
  var EXCEL_EPOCH = Date.UTC(1899, 11, 30);
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function fromUtc(ms) { var d = new Date(ms); return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate()); }
  /** Any workbook date (Excel serial number, ISO text, m/d/yyyy text, Date) → "yyyy-mm-dd", or null. */
  function iso(v) {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number" && isFinite(v) && v > 1) return fromUtc(EXCEL_EPOCH + Math.floor(v) * DAY);
    if (v instanceof Date && !isNaN(v)) return fromUtc(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
    var s = String(v).trim(), m;
    if ((m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s))) return m[1] + "-" + m[2] + "-" + m[3];
    if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s))) return m[3] + "-" + pad(+m[1]) + "-" + pad(+m[2]);
    return null;
  }
  function ms(d) { return Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)); }
  function addDays(d, n) { return fromUtc(ms(d) + n * DAY); }
  function isWeekday(d) { var w = new Date(ms(d)).getUTCDay(); return w !== 0 && w !== 6; }
  function weekdays(from, to) {
    var out = [];
    for (var t = ms(from), end = ms(to); t <= end; t += DAY) { var d = fromUtc(t); if (isWeekday(d)) out.push(d); }
    return out;
  }
  function minD(a, b) { return !a ? b : !b ? a : (a < b ? a : b); }
  function maxD(a, b) { return !a ? b : !b ? a : (a > b ? a : b); }
  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  function shortDate(d) { return d ? +d.slice(8, 10) + " " + MONTHS[+d.slice(5, 7) - 1] : ""; }
  function longDate(d) { return d ? shortDate(d) + " " + d.slice(0, 4) : ""; }

  // ------------------------------------------------------------------ numbers / text
  function num(v) { if (v === null || v === undefined || v === "") return null; var n = +v; return isFinite(n) ? n : null; }
  function str(v) { return v === null || v === undefined ? "" : String(v).trim(); }
  function strike(v) { var n = num(v); return n === null ? "" : String(Math.round(n * 1000) / 1000); }
  function money(n, sign) {
    if (n === null || n === undefined) return "";
    var s = Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return (n < 0 ? "−" : sign ? "+" : "") + s;
  }
  /** Compact amount for chart markers: +33, −0.02, +1.2k. Empty for zero/blank. */
  function moneyShort(n) {
    if (n === null || n === undefined || Math.abs(n) < 0.005) return "";
    var a = Math.abs(n);
    var s = a >= 1000 ? (a / 1000).toFixed(a >= 10000 ? 0 : 1) + "k" : a >= 10 ? a.toFixed(0) : a.toFixed(2);
    return (n < 0 ? "−" : "+") + s;
  }

  // ------------------------------------------------------------------ table → rows
  /** {cols:[names], rows:[[...]]} → array of objects keyed by column name. */
  function objects(t) {
    if (!t || !t.cols) return [];
    return t.rows.map(function (r) { var o = {}; t.cols.forEach(function (c, i) { o[c] = r[i]; }); return o; });
  }
  function groupBy(rows, key) {
    var m = new Map();
    rows.forEach(function (r) { var k = str(r[key]); if (!k) return; if (!m.has(k)) m.set(k, []); m.get(k).push(r); });
    return m;
  }

  /**
   * Index the raw tables once; models are then built per trade in milliseconds.
   * raw: { chains, ledger, legs, pnl, risk, prices } each { cols, rows } or null.
   */
  function buildIndex(raw) {
    var chains = new Map();
    objects(raw.chains).forEach(function (r) { var id = str(r["Trade Identifier"]); if (id) chains.set(id, r); });
    var prices = new Map();
    objects(raw.prices).forEach(function (r) {
      var type = str(r["Investment Type"]).toUpperCase();
      if (type !== "STK" && type !== "IDX") return;              // the underlying's own price, not option marks
      var sym = str(r.Symbol).toUpperCase(), d = iso(r["As of Date (yyyy-mm-dd)"]), c = num(r["Last (Close)"]);
      if (!sym || !d || c === null || c <= 0) return;
      if (!prices.has(sym)) prices.set(sym, new Map());
      var lo = num(r["Bid (Low)"]), hi = num(r["Ask (High)"]);
      prices.get(sym).set(d, { lo: lo > 0 ? lo : c, hi: hi > 0 ? hi : c, c: c });   // later duplicates of a date win
    });
    return {
      kpi: !!raw[KPI_MARKER],
      chains: chains,
      ledger: groupBy(objects(raw.ledger), "Trade Identifier"),
      legs: groupBy(objects(raw.legs), "Trade Identifier"),
      pnl: groupBy(objects(raw.pnl), "Trade Identifier"),
      risk: groupBy(objects(raw.risk), "Trade Identifier"),
      prices: prices,
      hasRisk: !!raw.risk,
      hasPrices: !!raw.prices
    };
  }

  var TRADE_CLASSES = { open: 1, close: 1, expired: 1, assigned: 1, exercised: 1, stock: 1 };

  /**
   * The trade's vwTradeChains row, or — when the chain table hasn't caught up with the ledger yet
   * (seen in KPI: a trade present in vwLedger but not yet in vwTradeChains) — one assembled from its
   * ledger rows, so the trade can still be drawn.
   */
  function chainFor(ix, id) {
    var c = ix.chains.get(id);
    if (c) return c;
    var rows = (ix.ledger.get(id) || []).filter(function (r) { return TRADE_CLASSES[classify(r)]; });
    if (!rows.length) return null;
    var dates = rows.map(function (r) { return iso(r["Trade Date"]); }).filter(Boolean).sort();
    var open = rows.some(function (r) { return str(r["Active Trade"]).toLowerCase() === "open"; });
    var net = 0; rows.forEach(function (r) { net += num(r["Trade Amount"]) || 0; });
    return { "Trade Identifier": id, Symbol: str(rows[0].Symbol), "Open Date": dates[0],
             "Close Date": open ? null : dates[dates.length - 1], "Trade Status": open ? "Open" : "Closed",
             "Initial Trade Strategy": str(rows[0]["Initial Trade Strategy"]), Account: str(rows[0].Account),
             "Net PnL": open ? null : Math.round(net * 100) / 100, _fromLedger: true };
  }

  /** Trades for the picker: most recently opened first. */
  function tradeList(ix) {
    var out = [], seen = {};
    ix.chains.forEach(function (r, id) { seen[id] = true; out.push({ id: id, open: iso(r["Open Date"]) || "" }); });
    ix.ledger.forEach(function (rows, id) {
      if (seen[id]) return;
      var c = chainFor(ix, id);
      if (c) out.push({ id: id, open: iso(c["Open Date"]) || "" });
    });
    out.sort(function (a, b) { return a.open < b.open ? 1 : a.open > b.open ? -1 : a.id.localeCompare(b.id); });
    return out.map(function (x) { return x.id; });
  }

  // ------------------------------------------------------------------ ledger actions → events
  function classify(row) {
    var a = str(row.Action).toLowerCase(), inv = str(row["Investment Type"]).toUpperCase();
    if (/to open/.test(a)) return "open";
    if (/to close/.test(a)) return "close";
    if (a === "expired") return "expired";
    if (a === "assigned") return "assigned";
    if (a === "exercised") return "exercised";
    if (/dividend/.test(a)) return "div";
    if ((inv === "STK" || inv === "FUT") && (a === "buy" || a === "sell")) return "stock";
    return "other";
  }
  function actionCode(row, cls) {
    var a = str(row.Action).toLowerCase();
    if (cls === "open") return a.indexOf("sell") === 0 ? "STO" : "BTO";
    if (cls === "close") return a.indexOf("buy") === 0 ? "BTC" : "STC";
    if (cls === "expired") return "EXP";
    if (cls === "assigned") return "ASSIGNED";
    if (cls === "exercised") return "EXERCISED";
    if (cls === "div") return "DIV";
    if (cls === "stock") return a.toUpperCase();
    return str(row.Action);
  }
  function rowText(row, cls) {
    var parts = [actionCode(row, cls)];
    var qty = num(row.Quantity), price = num(row["Trade Price"]);
    if (str(row["Option Type"]) === "C" || str(row["Option Type"]) === "P") {
      if (qty !== null && Math.abs(qty) !== 1) parts.push(String(Math.abs(qty)));
      parts.push(strike(row["Strike Price"]) + str(row["Option Type"]));
      var exp = iso(row["Exp Date"]);
      if (exp) parts.push(shortDate(exp));
    } else if (cls === "stock" && qty !== null) {
      parts.push(Math.abs(qty) + " " + str(row.Symbol));
    }
    if (price !== null && cls !== "expired" && cls !== "div") parts.push("@ " + price.toFixed(2));
    return parts.join(" ");
  }

  function buildEvents(rows, closeDate) {
    var byDay = new Map();
    rows.forEach(function (r) {
      var d = iso(r["Trade Date"]); if (!d) return;
      var cls = classify(r);
      if (!byDay.has(d)) byDay.set(d, []);
      byDay.get(d).push({ cls: cls, row: r });
    });
    var days = Array.from(byDay.keys()).sort();
    var first = null;
    days.forEach(function (d) { if (!first && byDay.get(d).some(function (x) { return x.cls !== "other" && x.cls !== "div"; })) first = d; });
    var out = [];
    days.forEach(function (d) {
      var items = byDay.get(d).filter(function (x) { return x.cls !== "other"; });
      if (!items.length) return;
      var has = function (c) { return items.some(function (x) { return x.cls === c; }); };
      var opens = has("open"), closes = has("close") || has("expired") || has("assigned") || has("exercised");
      var kind;
      if (opens && closes) kind = "ROLL";
      else if (opens) kind = d === first ? "OPEN" : "ADD";
      else if (closes) {
        if (has("assigned")) kind = "ASSIGNED";
        else if (has("exercised")) kind = "EXERCISED";
        else if (items.every(function (x) { return x.cls === "expired" || x.cls === "div"; })) kind = "EXPIRED";
        else kind = closeDate && d >= closeDate ? "CLOSE" : "REDUCE";
      } else if (has("stock")) kind = d === first ? "OPEN" : (closeDate && d >= closeDate ? "CLOSE" : "STOCK");
      else kind = "DIV";
      var net = 0, any = false;
      items.forEach(function (x) { var a = num(x.row["Trade Amount"]); if (a !== null) { net += a; any = true; } });
      out.push({ t: d, kind: kind, net: any ? Math.round(net * 100) / 100 : null,
                 rows: items.map(function (x) { return rowText(x.row, x.cls); }) });
    });
    return out;
  }

  // ------------------------------------------------------------------ legs
  function buildLegs(rows, today) {
    var seen = {}, out = [];
    rows.forEach(function (r) {
      var cp = str(r["Classified Product"]).toUpperCase();
      var from = iso(r["Open Trade Date"]); if (!from) return;
      var exp = iso(r["Exp Date"]);
      var to = iso(r["Close Trade Date"]) || (exp && exp < today ? exp : today);
      var side = str(r.PositionType).toLowerCase() === "short" || (num(r["Open Quantity"]) || 0) < 0 ? "short" : "long";
      var leg;
      if (cp === "OPT" || cp === "FOP" || str(r["Option Type"]) === "C" || str(r["Option Type"]) === "P") {
        var k = num(r["Strike Price"]); if (k === null) return;
        leg = { kind: "option", side: side, value: k, from: from, to: to,
                label: (side === "short" ? "Short " : "Long ") + strike(k) + str(r["Option Type"]) + (exp ? " " + shortDate(exp) : "") };
      } else {
        var p = num(r["Open Trade Price"]); if (p === null || p <= 0) return;
        var q = Math.abs(num(r["Open Quantity"]) || 0);
        leg = { kind: cp === "FUT" ? "future" : "stock", side: side, value: p, from: from, to: to,
                label: (side === "short" ? "Short " : "Long ") + (q ? q + " " : "") + (cp === "FUT" ? "fut" : "sh") + " @ " + p.toFixed(2) };
      }
      var key = [leg.label, leg.from, leg.to, leg.value].join("|");
      if (seen[key]) return;
      seen[key] = true;
      out.push(leg);
    });
    out.sort(function (a, b) { return a.from < b.from ? -1 : a.from > b.from ? 1 : a.value - b.value; });
    return out;
  }

  /**
   * Everything needed to draw one trade.
   * opts: { today: "yyyy-mm-dd" (default: real today), contextDays: 14 }
   * Returns null if the trade isn't in vwTradeChains.
   */
  function buildModel(ix, tradeId, opts) {
    opts = opts || {};
    tradeId = str(tradeId);
    var chain = chainFor(ix, tradeId);
    if (!chain) return null;
    var today = opts.today || fromUtc(Date.now() - new Date().getTimezoneOffset() * 60000);
    var ctxDays = Math.max(0, Math.min(120, parseInt(opts.contextDays, 10) || 14));
    var symbol = str(chain.Symbol).toUpperCase();
    var isFutures = symbol.charAt(0) === "/";
    var open = iso(chain["Open Date"]);
    var status = str(chain["Trade Status"]);
    var close = status.toLowerCase() === "open" ? null : iso(chain["Close Date"]);
    var ledgerRows = ix.ledger.get(tradeId) || [];
    if (!open) open = ledgerRows.map(function (r) { return iso(r["Trade Date"]); }).filter(Boolean).sort()[0] || today;

    var from = addDays(open, -ctxDays);
    var to = minD(addDays(close || today, ctxDays), today);
    if (to < open) to = open;

    var bars = [], priceNote = "";
    if (isFutures) priceNote = "No underlying price history for futures (not covered by the market-data subscription).";
    else {
      var series = ix.prices.get(symbol);
      if (series) Array.from(series.keys()).sort().forEach(function (d) {
        if (d >= from && d <= to) { var p = series.get(d); bars.push({ t: d, lo: p.lo, hi: p.hi, c: p.c }); }
      });
      if (!ix.hasPrices) priceNote = "factWiseDailyHistory isn't in this workbook.";
      else if (!bars.length) priceNote = "No price history for " + symbol + " in these dates yet — Ticker collects it on its next harvest.";
      else {
        var inTrade = bars.filter(function (b) { return b.t >= open && b.t <= (close || today); }).length;
        var tradeDays = weekdays(open, close || today).length;
        if (tradeDays && inTrade < tradeDays * 0.6) priceNote = "Price history is partial for " + symbol + " (" + inTrade + " of ~" + tradeDays + " trading days).";
      }
    }

    var legs = buildLegs(ix.legs.get(tradeId) || [], today).map(function (l) {
      return { kind: l.kind, side: l.side, value: l.value, label: l.label, from: maxD(l.from, from), to: minD(l.to, to) };
    }).filter(function (l) { return l.from <= l.to; });

    var events = buildEvents(ledgerRows, close).filter(function (e) { return e.t >= from && e.t <= to; });

    var pnl = (ix.pnl.get(tradeId) || []).map(function (r) { return { t: iso(r.AsOfDate), v: num(r["Cum Net PnL"]) }; })
      .filter(function (p) { return p.t && p.v !== null && p.t >= from && p.t <= to; })
      .sort(function (a, b) { return a.t < b.t ? -1 : 1; });
    var risk = (ix.risk.get(tradeId) || []).map(function (r) { return { t: iso(r.AsOfDate), s: str(r["Risk Status"]) }; })
      .filter(function (p) { return p.t && p.s && p.t >= from && p.t <= to; })
      .sort(function (a, b) { return a.t < b.t ? -1 : 1; });

    var days = num(chain["Days In Trade"]);
    if (days === null) days = Math.round((ms(close || today) - ms(open)) / DAY);
    return {
      id: str(tradeId), symbol: symbol, isFutures: isFutures,
      strategy: str(chain["Initial Trade Strategy"]), account: str(chain.Account),
      open: open, close: close, isOpen: !close, days: days,
      managed: num(chain.ManagedTradeCount) || 0, fromLedger: !!chain._fromLedger,
      netPnl: num(chain["Net PnL"]), result: str(chain.WinLoss),
      from: from, to: to, today: today, contextDays: ctxDays,
      bars: bars, priceNote: priceNote, legs: legs, events: events, pnl: pnl, risk: risk
    };
  }

  // ------------------------------------------------------------------ drawing
  function palette(theme) {
    var dark = theme === "dark";
    return {
      bg: dark ? "#1f1f1f" : "#ffffff", fg: dark ? "#d6d6d6" : "#333333", muted: dark ? "#8f8f8f" : "#6b6b6b",
      grid: dark ? "#2c2c2c" : "#f0f0f0", line: dark ? "#3a3a3a" : "#e0e0e0",
      bar: dark ? "#8a8f98" : "#9aa0a8", close: dark ? "#5b9bff" : "#2f6fde",
      short: "#d98a2b", long: "#2bb3a3", stock: dark ? "#b0b8c8" : "#6d7686",
      up: "#2e9e6b", down: "#e05252"
    };
  }

  function nearestOnOrAfter(dates, d) {
    for (var i = 0; i < dates.length; i++) if (dates[i] >= d) return dates[i];
    return dates.length ? dates[dates.length - 1] : null;
  }

  /**
   * Draw a model into `host` (an empty element with a real size).
   * env: { LightweightCharts, theme: "light"|"dark" }
   * Returns { destroy(), screenshot() → HTMLCanvasElement, chart }.
   */
  function drawChart(host, model, env) {
    var LC = env.LightweightCharts;
    var c = palette(env.theme);
    var chart = LC.createChart(host, {
      autoSize: true,
      layout: { background: { type: "solid", color: c.bg }, textColor: c.fg, fontSize: 11,
                panes: { separatorColor: c.line, separatorHoverColor: c.line, enableResize: true } },
      grid: { vertLines: { color: c.grid }, horzLines: { color: c.grid } },
      rightPriceScale: { borderVisible: false },
      timeScale: { borderVisible: false, rightOffset: 2 },
      crosshair: { mode: 0 },
      handleScroll: { mouseWheel: false, pressedMouseMove: true, horzTouchDrag: true, vertTouchDrag: false },
      handleScale: { mouseWheel: true, pinch: true, axisPressedMouseMove: true }
    });

    // Trading days to hang legs and markers on: the price bars, else the daily P&L snapshots (both skip
    // market holidays), else plain weekdays.
    var axisDates = model.bars.length ? model.bars.map(function (b) { return b.t; })
      : model.pnl.length ? model.pnl.map(function (x) { return x.t; })
      : model.risk.length ? model.risk.map(function (x) { return x.t; })
      : weekdays(model.from, model.to);
    var anchor = null;   // the series the action markers sit on

    // Whitespace before the first and after the last data point, so the time axis always spans
    // open−context → close+context even where there are no prices (futures, or history not harvested
    // yet). Only at the edges: a whitespace weekday inside the data (a market holiday) would show as a gap.
    var dataDates = model.bars.map(function (b) { return b.t; }).concat(model.pnl.map(function (x) { return x.t; }), model.risk.map(function (x) { return x.t; }),
                                     model.legs.map(function (l) { return l.from; }), model.legs.map(function (l) { return l.to; })).sort();
    var firstData = dataDates.length ? dataDates[0] : null;
    var lastData = dataDates.length ? dataDates[dataDates.length - 1] : null;
    var edge = weekdays(model.from, model.to).filter(function (d) { return !firstData || d < firstData || d > lastData; });
    var span = chart.addSeries(LC.LineSeries, { visible: false, priceLineVisible: false, lastValueVisible: false });
    span.setData(edge.map(function (d) { return { time: d }; }));

    if (model.bars.length) {
      var range = chart.addSeries(LC.BarSeries, {
        upColor: c.bar, downColor: c.bar, openVisible: false, thinBars: true,
        priceLineVisible: false, lastValueVisible: false, title: ""
      });
      range.setData(model.bars.map(function (b) { return { time: b.t, open: b.c, high: b.hi, low: b.lo, close: b.c }; }));
      anchor = chart.addSeries(LC.LineSeries, {
        color: c.close, lineWidth: 2, priceLineVisible: false, lastValueVisible: true, title: model.symbol
      });
      anchor.setData(model.bars.map(function (b) { return { time: b.t, value: b.c }; }));
    }

    model.legs.forEach(function (leg) {
      var pts = axisDates.filter(function (d) { return d >= leg.from && d <= leg.to; });
      if (!pts.length) pts = [nearestOnOrAfter(axisDates, leg.from)].filter(Boolean);
      if (!pts.length) return;
      var s = chart.addSeries(LC.LineSeries, {
        color: leg.kind === "option" ? (leg.side === "short" ? c.short : c.long) : c.stock,
        lineWidth: 2, lineStyle: leg.kind === "option" ? 2 : 1,
        priceLineVisible: false, lastValueVisible: false, crosshairMarkerVisible: false, title: ""
      });
      s.setData(pts.map(function (d) { return { time: d, value: leg.value }; }));
      if (!anchor) anchor = s;
    });

    if (anchor && model.events.length && LC.createSeriesMarkers) {
      var have = {};
      var markers = model.events.map(function (e) {
        var st = EVENT_STYLE[e.kind] || EVENT_STYLE.STOCK;
        var t = nearestOnOrAfter(axisDates, e.t);
        if (!t) return null;
        var key = t + st.pos;
        var amt = e.kind !== "EXPIRED" ? moneyShort(e.net) : "";
        var text = e.kind + (amt ? " " + amt : "");
        if (have[key]) { have[key].text += " · " + text; return null; }
        return (have[key] = { time: t, position: st.pos, color: st.color, shape: st.shape, text: text });
      }).filter(Boolean);
      LC.createSeriesMarkers(anchor, markers);
    }

    if (model.pnl.length) {
      var p = chart.addSeries(LC.BaselineSeries, {
        baseValue: { type: "price", price: 0 },
        topLineColor: c.up, bottomLineColor: c.down,
        topFillColor1: "rgba(46,158,107,0.28)", topFillColor2: "rgba(46,158,107,0.04)",
        bottomFillColor1: "rgba(224,82,82,0.04)", bottomFillColor2: "rgba(224,82,82,0.28)",
        lineWidth: 2, priceLineVisible: false, title: "P&L",
        priceFormat: { type: "price", precision: 0, minMove: 1 }
      }, 1);
      p.setData(model.pnl.map(function (x) { return { time: x.t, value: x.v }; }));
    }
    if (model.risk.length) {
      var paneIx = model.pnl.length ? 2 : 1;
      // On its own overlay scale: hiding the pane's right scale instead makes Lightweight Charts 5.3
      // throw "Value is null" on every redraw (verified), because the other panes keep theirs.
      var r = chart.addSeries(LC.HistogramSeries, {
        priceScaleId: "risk", priceLineVisible: false, lastValueVisible: false, base: 0,
        priceFormat: { type: "custom", formatter: function () { return ""; } }
      }, paneIx);
      r.setData(model.risk.map(function (x) { return { time: x.t, value: 1, color: RISK_COLORS[x.s] || c.muted }; }));
      r.priceScale().applyOptions({ scaleMargins: { top: 0.05, bottom: 0 } });
    }

    var panes = chart.panes();
    var weights = [3, 1.4, 0.35];
    panes.forEach(function (pane, i) { if (pane.setStretchFactor) pane.setStretchFactor(weights[i] || 1); });
    chart.timeScale().fitContent();
    try { chart.timeScale().setVisibleRange({ from: model.from, to: model.to }); } catch (e) { /* fitContent already applied */ }

    return {
      chart: chart,
      destroy: function () { try { chart.remove(); } catch (e) { /* already gone */ } },
      screenshot: function () { return chart.takeScreenshot(); }
    };
  }

  /** Plain-text summary bits for the header and the action list (no DOM). */
  function summary(model) {
    var stats = [
      ["Opened", longDate(model.open)],
      [model.isOpen ? "Open" : "Closed", model.isOpen ? model.days + " days so far" : longDate(model.close)],
      ["Days", String(model.days)]
    ];
    if (model.managed) stats.push(["Managed", String(model.managed) + "×"]);
    if (model.netPnl !== null) stats.push(["Net P&L", money(model.netPnl, true)]);
    if (model.result) stats.push(["Result", model.result]);
    return {
      title: model.id,
      subtitle: [model.strategy, model.account, model.symbol].filter(Boolean).join(" · "),
      stats: stats,
      riskStates: model.risk.reduce(function (acc, x) { if (acc.indexOf(x.s) < 0) acc.push(x.s); return acc; }, [])
    };
  }

  return {
    TABLES: TABLES, KPI_MARKER: KPI_MARKER, RISK_COLORS: RISK_COLORS, EVENT_STYLE: EVENT_STYLE,
    iso: iso, weekdays: weekdays, money: money, moneyShort: moneyShort, shortDate: shortDate, longDate: longDate,
    buildIndex: buildIndex, tradeList: tradeList, buildModel: buildModel, buildEvents: buildEvents, buildLegs: buildLegs,
    drawChart: drawChart, summary: summary, palette: palette
  };
});
