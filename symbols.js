/*
 * Ledger Charts — symbol resolution (pure logic, no Office or DOM dependencies).
 *
 * Turns whatever is in a ledger cell into a TradingView symbol:
 *   "AAPL"                     -> "AAPL"                (TradingView resolves the primary listing)
 *   "NASDAQ:AAPL"              -> "NASDAQ:AAPL"         (already exchange-qualified: passed through)
 *   "/MESZ5", "/MES"           -> "CME_MINI:MES1!"      (futures root parsed like vwLedger does, continuous contract)
 *   "SPX"                      -> "SP:SPX"              (index roots — same list vwLedger uses for IDX)
 *   "AAPL260918C00200000"      -> "AAPL"                (OCC contract -> underlying)
 *   "CSX ICS 2026.08.12"       -> "CSX"                 (Trade Identifier -> underlying)
 *
 * Precedence: workbook override table (tableTVSymbolMap) > symbol aliases (tableSymbolAliases)
 *             > built-in futures / index maps > bare ticker.
 *
 * Loaded as a plain <script> in the task pane (exposes window.LedgerSymbols) and via require() in tests.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.LedgerSymbols = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var MONTH_CODES = "FGHJKMNQUVXZ";

  // Continuous front-month contracts. Exchange prefixes follow TradingView's naming
  // (E-mini / Micro equity index futures live under CME_MINI / CBOT_MINI).
  // Anything missing or wrong here is fixed per-symbol in tableTVSymbolMap — no code change needed.
  var FUTURES_MAP = {
    ES: "CME_MINI:ES1!", MES: "CME_MINI:MES1!",
    NQ: "CME_MINI:NQ1!", MNQ: "CME_MINI:MNQ1!",
    RTY: "CME_MINI:RTY1!", M2K: "CME_MINI:M2K1!",
    YM: "CBOT_MINI:YM1!", MYM: "CBOT_MINI:MYM1!",
    CL: "NYMEX:CL1!", MCL: "NYMEX:MCL1!", NG: "NYMEX:NG1!",
    GC: "COMEX:GC1!", MGC: "COMEX:MGC1!", SI: "COMEX:SI1!", HG: "COMEX:HG1!",
    ZB: "CBOT:ZB1!", ZN: "CBOT:ZN1!", ZF: "CBOT:ZF1!", ZT: "CBOT:ZT1!",
    ZC: "CBOT:ZC1!", ZS: "CBOT:ZS1!", ZW: "CBOT:ZW1!",
    "6E": "CME:6E1!", "6J": "CME:6J1!", "6B": "CME:6B1!",
    BTC: "CME:BTC1!", MBT: "CME:MBT1!"
  };

  // Same index roots vwLedger classifies as IDX.
  var INDEX_MAP = {
    SPX: "SP:SPX",
    NDX: "NASDAQ:NDX",
    RUT: "TVC:RUT",
    VIX: "TVC:VIX",
    XSP: "CBOE:XSP",
    MRUT: "TVC:RUT" // Mini-Russell 2000 tracks RUT; charting the parent index
  };

  var RE_PREFIXED = /^[A-Z0-9_]+:[A-Z0-9.!_\-]+$/;
  var RE_OCC = /^([A-Z][A-Z0-9.]{0,5})(\d{6})([CP])(\d{8})$/;
  var RE_TRADE_ID = /^(\/?[A-Z0-9.\-]+)\s+.*\b\d{4}\.\d{2}\.\d{2}\b/;
  var RE_TICKER = /^[A-Z][A-Z0-9.\-]{0,9}$/;

  function clean(raw) {
    if (raw === null || raw === undefined) return "";
    return String(raw).replace(/ /g, " ").trim().replace(/^\$/, "");
  }

  /** Mirrors the futures root parse in vwLedger / Formatted Tasty Data: strip month code + 1- or 2-digit year. */
  function parseFuturesRoot(sym) {
    var s = clean(sym).toUpperCase().replace(/^\//, "");
    var len = s.length;
    var isDigit = function (c) { return c >= "0" && c <= "9"; };
    if (len >= 4 && MONTH_CODES.indexOf(s.charAt(len - 3)) >= 0 &&
        isDigit(s.charAt(len - 2)) && isDigit(s.charAt(len - 1))) {
      return s.slice(0, len - 3);
    }
    if (len >= 3 && MONTH_CODES.indexOf(s.charAt(len - 2)) >= 0 && isDigit(s.charAt(len - 1))) {
      return s.slice(0, len - 2);
    }
    return s;
  }

  function lookup(map, key) {
    if (!map || !key) return undefined;
    if (typeof map.get === "function") return map.get(key);
    return Object.prototype.hasOwnProperty.call(map, key) ? map[key] : undefined;
  }

  function result(input, display, tv, kind, note) {
    return { input: input, display: display, tv: tv, kind: kind, note: note || "" };
  }

  /**
   * Resolve one raw cell value to a TradingView symbol.
   * @param raw      cell value
   * @param opts     { overrides: Map<UPPER ledger symbol, tv symbol>,
   *                   aliases:   Map<UPPER old symbol, new symbol>,
   *                   strict:    true = only accept values typed in upper case (used for free cells
   *                              outside a table, so headers like "Symbol" are not mistaken for tickers) }
   * @returns { input, display, tv, kind, note } or null when the value is not a symbol.
   */
  function resolve(raw, opts) {
    opts = opts || {};
    var input = clean(raw);
    if (!input || input.length > 40) return null;
    if (opts.strict && input !== input.toUpperCase()) return null;
    var up = input.toUpperCase();

    var ov = lookup(opts.overrides, up);
    if (ov) return result(input, up, String(ov).trim().toUpperCase(), "override");

    if (RE_PREFIXED.test(up)) return result(input, up.split(":")[1], up, "prefixed");

    var tid = RE_TRADE_ID.exec(up);
    if (tid) {
      var fromTrade = resolve(tid[1], { overrides: opts.overrides, aliases: opts.aliases });
      if (fromTrade) { fromTrade.input = input; fromTrade.note = "from Trade Identifier"; }
      return fromTrade;
    }
    if (/\s/.test(up)) {
      // eTrade-style OCC with a space ("AAPL 260918C00200000"); any other multi-word text is not a symbol.
      var compact = up.replace(/\s+/g, "");
      if (!RE_OCC.test(compact)) return null;
      up = compact;
    }

    var occ = RE_OCC.exec(up);
    if (occ) {
      var under = resolve(occ[1], { overrides: opts.overrides, aliases: opts.aliases });
      if (under) { under.input = input; under.kind = "option"; under.note = "underlying of " + up; }
      return under;
    }

    if (up.charAt(0) === "/") {
      var rootSym = parseFuturesRoot(up);
      if (!rootSym) return null;
      var display = "/" + rootSym;
      var fov = lookup(opts.overrides, display) || lookup(opts.overrides, rootSym);
      if (fov) return result(input, display, String(fov).trim().toUpperCase(), "override");
      if (FUTURES_MAP[rootSym]) return result(input, display, FUTURES_MAP[rootSym], "future");
      return result(input, display, rootSym + "1!", "future",
        "unmapped future root — add it to tableTVSymbolMap if the chart is wrong");
    }

    var alias = lookup(opts.aliases, up);
    if (alias) {
      var aliased = resolve(alias, { overrides: opts.overrides });
      if (aliased) { aliased.input = input; aliased.note = "alias of " + up; }
      return aliased;
    }

    if (INDEX_MAP[up]) return result(input, up, INDEX_MAP[up], "index");
    if (RE_TICKER.test(up)) return result(input, up, up, "equity");
    return null;
  }

  /** Resolve many values, drop non-symbols, de-duplicate on TradingView symbol, keep first-seen order. */
  function resolveMany(values, opts) {
    var seen = {};
    var out = [];
    (values || []).forEach(function (v) {
      var r = resolve(v, opts);
      if (r && !seen[r.tv]) { seen[r.tv] = true; out.push(r); }
    });
    return out;
  }

  /** Parse a free-text watchlist: commas, semicolons, whitespace or new lines. */
  function parseWatchlist(text) {
    return String(text || "").split(/[\s,;]+/).filter(Boolean);
  }

  /** Rows of a 2-D values array (header row first) -> Map(UPPER key -> value). */
  function mapFromTable(values, keyHeader, valueHeader) {
    var m = new Map();
    if (!values || values.length < 2) return m;
    var hdr = values[0].map(function (h) { return clean(h).toLowerCase(); });
    var ki = hdr.indexOf(keyHeader.toLowerCase());
    var vi = hdr.indexOf(valueHeader.toLowerCase());
    if (ki < 0 || vi < 0) return m;
    for (var r = 1; r < values.length; r++) {
      var k = clean(values[r][ki]).toUpperCase();
      var v = clean(values[r][vi]);
      if (k && v) m.set(k, v);
    }
    return m;
  }

  function overviewConfig(list, theme) {
    var dark = theme === "dark";
    return {
      symbols: list.map(function (r) { return [r.display, r.tv + "|1D"]; }),
      chartOnly: false,
      width: "100%",
      height: "100%",
      locale: "en",
      colorTheme: dark ? "dark" : "light",
      autosize: true,
      showVolume: false,
      showMA: false,
      hideDateRanges: false,
      hideMarketStatus: false,
      hideSymbolLogo: false,
      scalePosition: "right",
      scaleMode: "Normal",
      fontFamily: "-apple-system, BlinkMacSystemFont, Trebuchet MS, Roboto, Ubuntu, sans-serif",
      fontSize: "10",
      noTimeScale: false,
      valuesTracking: "1",
      changeMode: "price-and-percent",
      chartType: "area",
      lineWidth: 2,
      lineType: 0,
      dateRanges: ["1d|1", "1m|30", "3m|60", "12m|1D", "60m|1W", "all|1M"],
      isTransparent: false,
      backgroundColor: dark ? "#1f1f1f" : "#ffffff",
      upColor: "#22ab94",
      downColor: "#f7525f",
      borderUpColor: "#22ab94",
      borderDownColor: "#f7525f",
      wickUpColor: "#22ab94",
      wickDownColor: "#f7525f"
    };
  }

  function advancedConfig(item, theme, interval) {
    return {
      autosize: true,
      symbol: item.tv,
      interval: interval || "D",
      timezone: "America/New_York",
      theme: theme === "dark" ? "dark" : "light",
      style: "1",
      locale: "en",
      allow_symbol_change: true,
      calendar: false,
      support_host: "https://www.tradingview.com"
    };
  }

  function tradingViewUrl(item) {
    return "https://www.tradingview.com/chart/?symbol=" + encodeURIComponent(item.tv);
  }

  return {
    FUTURES_MAP: FUTURES_MAP,
    INDEX_MAP: INDEX_MAP,
    parseFuturesRoot: parseFuturesRoot,
    resolve: resolve,
    resolveMany: resolveMany,
    parseWatchlist: parseWatchlist,
    mapFromTable: mapFromTable,
    overviewConfig: overviewConfig,
    advancedConfig: advancedConfig,
    tradingViewUrl: tradingViewUrl
  };
});
