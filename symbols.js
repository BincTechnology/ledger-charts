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

  // VERIFIED 2026-12-04 in a live browser: TradingView does NOT license exchange index or futures
  // feeds (SP:SPX, TVC:VIX, CME_MINI:*, CBOT:*, NYMEX:*, COMEX:*) to embedded widgets — they show
  // "This symbol is only available on TradingView". So each root maps to two symbols:
  //   w    – a widget-licensed proxy that tracks the same market (CFD / spot / ETF), verified to render;
  //   full – the real contract, used for the "Open in TradingView" link where the data IS available.
  // Anything missing or wrong here is fixed per-symbol in tableTVSymbolMap — no code change needed.
  //   q    – an exchange-listed ETF in EXCHANGE:TICKER form, for widgets that require qualified
  //          symbols and reject CFDs (Technical Analysis, News Feed) — each verified to render.
  function px(w, full, q) { return { w: w, full: full, q: q }; }
  var FUTURES_MAP = {
    ES: px("FOREXCOM:SPXUSD", "CME_MINI:ES1!", "AMEX:SPY"),   MES: px("FOREXCOM:SPXUSD", "CME_MINI:MES1!", "AMEX:SPY"),
    NQ: px("FOREXCOM:NSXUSD", "CME_MINI:NQ1!", "NASDAQ:QQQ"), MNQ: px("FOREXCOM:NSXUSD", "CME_MINI:MNQ1!", "NASDAQ:QQQ"),
    RTY: px("FOREXCOM:US2000", "CME_MINI:RTY1!", "AMEX:IWM"), M2K: px("FOREXCOM:US2000", "CME_MINI:M2K1!", "AMEX:IWM"),
    YM: px("FOREXCOM:DJI", "CBOT_MINI:YM1!", "AMEX:DIA"),     MYM: px("FOREXCOM:DJI", "CBOT_MINI:MYM1!", "AMEX:DIA"),
    CL: px("FOREXCOM:USOIL", "NYMEX:CL1!", "AMEX:USO"),       MCL: px("FOREXCOM:USOIL", "NYMEX:MCL1!", "AMEX:USO"),
    NG: px("CAPITALCOM:NATURALGAS", "NYMEX:NG1!", "AMEX:UNG"),
    GC: px("OANDA:XAUUSD", "COMEX:GC1!", "AMEX:GLD"),         MGC: px("OANDA:XAUUSD", "COMEX:MGC1!", "AMEX:GLD"),
    SI: px("OANDA:XAGUSD", "COMEX:SI1!", "AMEX:SLV"),         HG: px("CAPITALCOM:COPPER", "COMEX:HG1!", "AMEX:CPER"),
    ZC: px("CAPITALCOM:CORN", "CBOT:ZC1!", "AMEX:CORN"),      ZS: px("CAPITALCOM:SOYBEAN", "CBOT:ZS1!", "AMEX:SOYB"),
    ZW: px("CAPITALCOM:WHEAT", "CBOT:ZW1!", "AMEX:WEAT"),
    ZN: px("NASDAQ:IEF", "CBOT:ZN1!", "NASDAQ:IEF"),          ZB: px("NASDAQ:TLT", "CBOT:ZB1!", "NASDAQ:TLT"),
    "6E": px("FX:EURUSD", "CME:6E1!", "AMEX:FXE"),            "6B": px("FX:GBPUSD", "CME:6B1!", "AMEX:FXB"),
    BTC: px("BITSTAMP:BTCUSD", "CME:BTC1!", "NASDAQ:IBIT"),   MBT: px("BITSTAMP:BTCUSD", "CME:MBT1!", "NASDAQ:IBIT")
  };

  // Same index roots vwLedger classifies as IDX.
  var INDEX_MAP = {
    SPX: px("FOREXCOM:SPXUSD", "SP:SPX", "AMEX:SPY"),
    XSP: px("FOREXCOM:SPXUSD", "CBOE:XSP", "AMEX:SPY"),
    NDX: px("FOREXCOM:NSXUSD", "NASDAQ:NDX", "NASDAQ:QQQ"),
    RUT: px("FOREXCOM:US2000", "TVC:RUT", "AMEX:IWM"),
    MRUT: px("FOREXCOM:US2000", "TVC:RUT", "AMEX:IWM"),
    VIX: px("CAPITALCOM:VIX", "TVC:VIX", "CBOE:VIXY")
  };

  /**
   * TradingView exchange prefix from the names brokers / data tools use.
   * TradingView files NYSE Arca and NYSE American listings under AMEX, and Cboe BZX under CBOE (verified).
   */
  var EXCHANGE_ALIASES = {
    NASDAQ: "NASDAQ", NMS: "NASDAQ", NGS: "NASDAQ", NGM: "NASDAQ", NCM: "NASDAQ", NASDAQGS: "NASDAQ",
    NASDAQGM: "NASDAQ", NASDAQCM: "NASDAQ", ISLAND: "NASDAQ",
    NYSE: "NYSE", NYQ: "NYSE",
    ARCA: "AMEX", NYSEARCA: "AMEX", PCX: "AMEX", AMEX: "AMEX", NYSEAMERICAN: "AMEX", NYSEMKT: "AMEX", ASE: "AMEX",
    BATS: "CBOE", BZX: "CBOE", CBOEBZX: "CBOE", CBOE: "CBOE", BATSBZX: "CBOE",
    OTC: "OTC", OTCMKTS: "OTC", PINK: "OTC"
  };
  function normalizeExchange(name) {
    var k = clean(name).toUpperCase().replace(/[^A-Z]/g, "");
    if (!k) return "";
    if (EXCHANGE_ALIASES[k]) return EXCHANGE_ALIASES[k];
    if (k.indexOf("NASDAQ") === 0) return "NASDAQ";
    if (k.indexOf("ARCA") >= 0) return "AMEX";
    return k;
  }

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

  /** tv = symbol used in widgets; full = symbol for the tradingview.com chart link (defaults to tv). */
  /** q = exchange-qualified symbol for strict widgets, or null when the exchange isn't known. */
  function result(input, display, tv, kind, note, full, q) {
    return { input: input, display: display, tv: tv, full: full || tv, kind: kind, note: note || "",
             q: q === undefined ? (tv.indexOf(":") > 0 ? tv : null) : q };
  }

  /**
   * Resolve one raw cell value to a TradingView symbol.
   * @param raw      cell value
   * @param opts     { overrides: Map<UPPER ledger symbol, tv symbol>,
   *                   aliases:   Map<UPPER old symbol, new symbol>,
   *                   exchanges: Map<UPPER ticker, exchange name> (any broker spelling; see normalizeExchange),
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
      var fromTrade = resolve(tid[1], { overrides: opts.overrides, aliases: opts.aliases, exchanges: opts.exchanges });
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
      var under = resolve(occ[1], { overrides: opts.overrides, aliases: opts.aliases, exchanges: opts.exchanges });
      if (under) { under.input = input; under.kind = "option"; under.note = "underlying of " + up; }
      return under;
    }

    if (up.charAt(0) === "/") {
      var rootSym = parseFuturesRoot(up);
      if (!rootSym) return null;
      var display = "/" + rootSym;
      var fov = lookup(opts.overrides, display) || lookup(opts.overrides, rootSym);
      if (fov) return result(input, display, String(fov).trim().toUpperCase(), "override");
      var fm = FUTURES_MAP[rootSym];
      if (fm) return result(input, display, fm.w, "future",
        "widget proxy " + fm.w + " (futures data isn't licensed for widgets)", fm.full, fm.q);
      return result(input, display, rootSym + "1!", "future",
        "unmapped future root — widgets can't show exchange futures; add a proxy in tableTVSymbolMap", null, null);
    }

    var alias = lookup(opts.aliases, up);
    if (alias) {
      var aliased = resolve(alias, { overrides: opts.overrides, exchanges: opts.exchanges });
      if (aliased) { aliased.input = input; aliased.note = "alias of " + up; }
      return aliased;
    }

    if (INDEX_MAP[up]) return result(input, up, INDEX_MAP[up].w, "index",
      "widget proxy " + INDEX_MAP[up].w + " (index data isn't licensed for widgets)", INDEX_MAP[up].full, INDEX_MAP[up].q);
    if (RE_TICKER.test(up)) {
      var ex = normalizeExchange(lookup(opts.exchanges, up));
      return ex ? result(input, up, ex + ":" + up, "equity") : result(input, up, up, "equity", "", up, null);
    }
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

  function tradingViewUrl(item) {
    return "https://www.tradingview.com/chart/?symbol=" + encodeURIComponent(item.full || item.tv);
  }

  return {
    FUTURES_MAP: FUTURES_MAP,
    INDEX_MAP: INDEX_MAP,
    parseFuturesRoot: parseFuturesRoot,
    normalizeExchange: normalizeExchange,
    resolve: resolve,
    resolveMany: resolveMany,
    parseWatchlist: parseWatchlist,
    mapFromTable: mapFromTable,
    tradingViewUrl: tradingViewUrl
  };
});
