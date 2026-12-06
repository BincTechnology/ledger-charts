/*
 * Ledger Charts — TradingView widget catalog (pure data + helpers, no Office/DOM dependencies).
 *
 * Every entry below was verified on 2026-12-04 by loading TradingView's own modules in a browser:
 *   - Web Components: tag names and attribute lists are each element's `observedAttributes`;
 *     defaults are what TradingView's configuration wizard emits for its "default" preset.
 *   - Legacy (iframe) widgets: only the three that have no Web Component version yet.
 * Docs: https://www.tradingview.com/widget-docs/llms.txt
 *
 * Common to every Web Component: theme="light|dark" (omit = follow page color-scheme),
 * transparent (boolean), symbol-url (link template); clicks raise a bubbling, cancelable
 * `tv-link-open` CustomEvent with detail { href, context: { symbol, interval, widget } }.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.LedgerWidgets = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // Host the live constructor emits (verified 2026-12-04); the tutorial's www.tradingview-widget.com path
  // failed to load the modules in a real browser.
  var WC_BASE = "https://widgets.tradingview-widget.com/w/";
  var LEGACY_BASE = "https://s3.tradingview.com/external-embedding/embed-widget-";
  var DOCS = "https://www.tradingview.com/widget-docs/widgets/";
  var COMMON_ATTRS = ["theme", "transparent", "symbol-url"];

  // Suggested values for the settings editor (free text is always allowed).
  var SUGGEST = {
    "interval": ["1", "5", "15", "30", "60", "240", "1D", "1W", "1M"],
    "chart-type": ["candles", "bars", "line", "area"],
    "timezone": ["America/New_York", "America/Chicago", "America/Los_Angeles", "Etc/UTC"],
    "time-frame": ["1D", "1M", "3M", "12M", "60M", "ALL"],
    "line-chart-type": ["area", "baseline", "line"],
    "item-size": ["normal", "compact"],
    "chart-size": ["normal", "compact"],
    "layout-mode": ["flow", "grid"],
    "direction": ["horizontal", "vertical"],
    "hover-type": ["chart", "performance-grid", "chart-performance-grid"],
    "mode": ["custom", "market-movers"],
    "assets-type": ["all", "stocks", "crypto", "currencies", "indices", "futures"],
    "news-type": ["top-stories"],
    "heatmap-type": ["stock", "crypto-coins", "etf"],
    "data-source": ["SPX500", "NASDAQ100", "DJDJI", "TVCRUT", "USATop1000", "AllUSA", "AllUSEtf", "Crypto"],
    "grouping": ["sector", "asset_class", "no_group"],
    "block-size": ["market_cap_basic", "market_cap_calc", "volume"],
    "block-color": ["change", "24h_close_change|5"],
    "screener-type": ["stock", "forex", "crypto-pairs", "crypto-coins"],
    "market": ["america"],
    "screen": ["most_capitalized", "general"],
    "columns": ["overview"],
    "ratings-display-mode": ["gauge", "gauge-and-stats", "gauge-and-breakdown"],
    "ratings-mode": ["single", "multiple"],
    "view": ["map", "list", "overview"],
    "displayed-value": ["rate"],
    "sort": ["performance"],
    "size": ["small"],
    "region": ["global"],
    "metric": ["gdp"],
    "exchange": ["US"],
    "display-currency": ["USD"]
  };

  var BOOL_RE = /^(hide-|show-|disable-|allow-|no-|white-label$|chart-only$|heatmap$|extended-hours$|store-settings$|preserve-text$|high-importance-only$|mono-size$|transparent$)/;
  function isBooleanAttr(name) { return BOOL_RE.test(name); }

  /*
   * bind:  "symbol"   – one symbol (the focus symbol) in attribute `symbol`
   *        "symbols"  – list, comma-separated, in attribute `symbols`
   *        "sectors"  – list grouped by source table, JSON in `symbol-sectors` (+ mode=custom)
   *        "news"     – optional symbol: linked = that symbol's stories, unlinked = market feed
   *        "none"     – market-wide widget, no ledger symbols
   *        "trade"    – one trade (Trade Identifier) from the selection or the slot's own picker (native only)
   * height: pixels, "fill" (takes remaining space) or "auto" (widget sizes itself)
   */
  function wc(id, name, category, bind, height, attrs, defaults, docPath, extra) {
    var e = { id: id, name: name, category: category, kind: "wc", tag: "tv-" + id, bind: bind,
              height: height, attrs: attrs, defaults: defaults || {}, doc: DOCS + docPath + "/" };
    if (extra) Object.keys(extra).forEach(function (k) { e[k] = extra[k]; });
    return e;
  }
  function legacy(id, name, category, bind, height, script, defaults, docPath) {
    return { id: id, name: name, category: category, kind: "legacy", script: script, bind: bind,
             height: height, defaults: defaults || {}, doc: DOCS + docPath + "/" };
  }

  var CATALOG = [
    // ---- Charts
    wc("advanced-chart", "Advanced Chart", "Charts", "symbol", "fill",
      ["white-label", "symbol", "interval", "time-frame", "hide-legend", "timezone", "chart-type",
       "extended-hours", "hide-volume", "studies", "compare-symbols", "watchlist", "allow-symbol-change",
       "hide-top-toolbar", "show-drawing-toolbar", "hide-snapshot-button", "show-date-ranges",
       "show-details", "show-hotlist", "show-popup-button", "popup-width", "popup-height", "store-settings"],
      { interval: "1D", "chart-type": "candles", timezone: "America/New_York", "allow-symbol-change": "" },
      "charts/advanced-chart"),
    legacy("symbol-overview", "Symbol Overview", "Charts", "legacy-symbols", 420, "symbol-overview",
      { chartOnly: false, showVolume: false, showMA: false, hideDateRanges: false, hideMarketStatus: false,
        hideSymbolLogo: false, scalePosition: "right", scaleMode: "Normal", fontSize: "10",
        noTimeScale: false, valuesTracking: "1", changeMode: "price-and-percent", chartType: "area",
        lineWidth: 2, lineType: 0, dateRanges: ["1d|1", "1m|30", "3m|60", "12m|1D", "60m|1W", "all|1M"] },
      "charts/symbol-overview"),
    wc("mini-chart", "Mini Chart", "Charts", "symbol", 220,
      ["symbol", "show-time-range", "time-frame", "hide-market-status", "line-chart-type", "show-time-scale", "chart-only"],
      { "time-frame": "12M" }, "charts/mini-chart"),
    wc("seasonal-chart", "Seasonal Chart", "Charts", "symbol", 400,
      ["symbol", "show-series-labels", "show-average", "hide-price-scale", "hide-header"], {}, "charts/seasonal-chart"),

    // ---- Watchlists
    wc("market-summary", "Market Summary", "Watchlists", "sectors", 420,
      ["exchange", "symbol-sectors", "time-frame", "show-time-range", "direction", "hide-market-status",
       "layout-mode", "item-size", "mode", "assets-type"],
      { "assets-type": "stocks", direction: "vertical", exchange: "US", "item-size": "normal",
        "layout-mode": "flow", "time-frame": "12M" }, "watchlists/market-summary"),
    wc("market-overview", "Market Overview", "Watchlists", "sectors", 520,
      ["exchange", "symbol-sectors", "time-frame", "hide-market-status", "item-size", "mode", "assets-type", "chart-size"],
      { "assets-type": "stocks", "chart-size": "normal", exchange: "US", "item-size": "normal", "time-frame": "12M" },
      "watchlists/market-overview"),
    wc("market-data", "Market Data", "Watchlists", "sectors", 460,
      ["symbol-sectors", "view", "heatmap"], { view: "overview" }, "watchlists/market-data"),
    wc("world-market-summary", "World Market Summary", "Watchlists", "none", 420,
      ["hide-legend", "view", "hide-view-toggle", "focused-countries", "sort", "countries", "hover-type"],
      { view: "list", sort: "performance", "hover-type": "performance-grid" }, "watchlists/world-market-summary"),

    // ---- Tickers
    wc("ticker-tape", "Ticker Tape", "Tickers", "symbols", "auto",
      ["disable-scroll", "symbols", "direction", "hide-chart", "line-chart-type", "item-size", "hover-type",
       "show-hover", "hide-logo", "no-links"],
      { direction: "horizontal", "item-size": "compact", "hover-type": "chart" }, "tickers/ticker-tape"),
    wc("ticker-tag", "Ticker Tag", "Tickers", "symbol", "auto",
      ["symbol", "preserve-text", "hide-change", "hide-background", "size"], { size: "small" }, "tickers/ticker-tag"),
    wc("single-ticker", "Single Ticker", "Tickers", "symbol", "auto",
      ["symbol", "hide-market-status"], {}, "tickers/single-ticker"),
    wc("tickers", "Tickers", "Tickers", "symbols", "auto",
      ["symbols", "direction", "hide-chart", "line-chart-type", "item-size", "hover-type", "show-hover", "hide-logo", "no-links"],
      { direction: "vertical", "item-size": "compact", "hover-type": "chart" }, "tickers/tickers"),

    // ---- Heatmaps & screeners
    wc("heatmap", "Heatmap", "Heatmaps", "none", 520,
      ["white-label", "exchanges", "heatmap-type", "data-source", "grouping", "block-size", "block-color",
       "mono-size", "show-top-bar", "disable-zoom", "hide-symbol-tooltip"],
      { "heatmap-type": "stock", "data-source": "SPX500", grouping: "sector", "block-size": "market_cap_basic", "block-color": "change" },
      "heatmaps/heatmap",
      { presets: {
          "S&P 500 stocks": { "heatmap-type": "stock", "data-source": "SPX500", grouping: "sector", "block-size": "market_cap_basic", "block-color": "change" },
          "Crypto coins": { "heatmap-type": "crypto-coins", "data-source": "Crypto", "block-size": "market_cap_calc", "block-color": "24h_close_change|5" },
          "US ETFs": { "heatmap-type": "etf", "data-source": "AllUSEtf", grouping: "asset_class", "block-size": "volume", "block-color": "change" } } }),
    wc("forex-table", "Forex Table", "Heatmaps", "none", 380,
      ["currencies", "displayed-value", "heatmap"], { currencies: "EUR,USD,JPY,GBP,CHF,AUD,CAD", "displayed-value": "rate" },
      "heatmaps/forex-table"),
    wc("screener", "Screener", "Screeners", "none", 560,
      ["white-label", "market", "screener-type", "columns", "screen", "hide-toolbar", "display-currency"],
      { "screener-type": "stock", market: "america", screen: "most_capitalized", columns: "overview", "display-currency": "USD" },
      "screeners/screener"),

    // ---- Symbol details
    legacy("symbol-info", "Symbol Info", "Symbol details", "symbol", "auto", "symbol-info",
      { isTransparent: false }, "symbol-details/symbol-info"),
    wc("technical-analysis", "Technical Analysis", "Symbol details", "symbol", 420,
      ["symbol", "interval", "hide-logo-and-name", "hide-intervals", "ratings-display-mode", "ratings-mode", "no-links"],
      { interval: "1D", "ratings-display-mode": "gauge", "ratings-mode": "single" }, "symbol-details/technical-analysis",
      { qualified: true }),
    legacy("fundamental-data", "Fundamental Data", "Symbol details", "symbol", 480, "financials",
      { displayMode: "regular", isTransparent: false }, "symbol-details/fundamental-data"),
    wc("company-profile", "Company Profile", "Symbol details", "symbol", 380, ["symbol"], {}, "symbol-details/company-profile"),

    // ---- News & economics
    wc("news-feed", "News Feed", "News", "news", 520,
      ["symbol", "layout-mode", "item-size", "show-daily-summary", "assets-type", "news-type"],
      { "news-type": "top-stories", "assets-type": "all", "layout-mode": "flow", "item-size": "normal" }, "news/news-feed",
      { qualified: true }),
    wc("economic-calendar", "Economic Calendar", "Calendars", "none", 520,
      ["white-label", "countries", "high-importance-only"], { countries: "us", "high-importance-only": "" },
      "calendars/economic-calendar"),
    wc("economic-map", "Economic Map", "Economics", "none", 420,
      ["region", "metric", "hide-legend", "metrics", "hide-selection"], { region: "global", metric: "gdp" },
      "economics/economic-map"),

    // ---- Ledger (drawn by the pane itself from workbook data with Lightweight Charts, not a TradingView widget)
    { id: "trade-lifecycle", name: "Trade lifecycle", category: "Ledger", kind: "native", bind: "trade",
      height: "fill", defaults: { contextDays: 14, showActions: true }, doc: "" },
    { id: "trade-snapshots", name: "Snapshots", category: "Ledger", kind: "native", bind: "trade",
      height: "fill", defaults: { columns: 2 }, doc: "" }
  ];

  var BY_ID = {};
  CATALOG.forEach(function (e) { BY_ID[e.id] = e; });
  var LEGACY_BY_SCRIPT = {};
  CATALOG.forEach(function (e) { if (e.kind === "legacy") LEGACY_BY_SCRIPT[e.script] = e.id; });

  function get(id) { return BY_ID[id] || null; }
  function moduleUrl(entry, locale) { return WC_BASE + (locale || "en") + "/" + entry.tag + ".js"; }
  function legacyUrl(entry) { return LEGACY_BASE + entry.script + ".js"; }
  function categories() {
    var seen = [], out = {};
    CATALOG.forEach(function (e) { if (!out[e.category]) { out[e.category] = []; seen.push(e.category); } out[e.category].push(e); });
    return seen.map(function (c) { return { name: c, widgets: out[c] }; });
  }

  /** Is this slot fed by the ledger? (symbol / list widgets with "link" on) */
  /** What "Follow …" means for this widget, for the editor's checkbox. */
  function linkLabel(entry) {
    return { symbol: "focus symbol", news: "focus symbol", symbols: "list", sectors: "list",
             "legacy-symbols": "focus symbol + list", trade: "selected trade" }[entry.bind] || "ledger";
  }
  function isLinked(entry, slot) { return entry.bind !== "none" && slot.link !== false; }
  function needsFocus(entry, slot) {
    return isLinked(entry, slot) && (entry.bind === "symbol");
  }

  /**
   * Attributes for a Web Component slot.
   * ctx: { focus: resolved|null, list: [resolved], groups: [{name, items:[resolved]}], theme: "light"|"dark"|"auto" }
   * Returns { attrs: {name: value}, missing: "reason" | "" }  — value "" = boolean present.
   */
  function buildAttributes(entry, slot, ctx) {
    var a = {}, k;
    for (k in entry.defaults) a[k] = entry.defaults[k];
    var user = (slot && slot.attrs) || {};
    for (k in user) {
      if (user[k] === null || user[k] === false) delete a[k];
      else a[k] = user[k] === true ? "" : String(user[k]);
    }
    if (ctx.theme === "light" || ctx.theme === "dark") a.theme = ctx.theme; else delete a.theme;

    var missing = "";
    if (isLinked(entry, slot)) {
      // Technical Analysis and News Feed only accept EXCHANGE:TICKER and reject CFDs (verified live).
      var sym = ctx.focus ? (entry.qualified ? ctx.focus.q : ctx.focus.tv) : null;
      var needEx = ctx.focus && entry.qualified && !ctx.focus.q
        ? entry.name + " needs the exchange for " + ctx.focus.display +
          " — add it to tableTVSymbolMap (Symbol + Exchange columns), then press ⟳." : "";
      if (entry.bind === "symbol") {
        if (sym) a.symbol = sym;
        else missing = needEx || "Select a symbol to show " + entry.name + ".";
      } else if (entry.bind === "news") {
        if (sym) a.symbol = sym;
        else if (needEx) missing = needEx;
        else delete a.symbol;
      } else if (entry.bind === "symbols") {
        if (ctx.list.length) a.symbols = ctx.list.map(function (r) { return r.tv; }).join(",");
        else missing = "No symbols in the list source.";
      } else if (entry.bind === "sectors") {
        var groups = (ctx.groups || []).filter(function (g) { return g.items.length; });
        if (groups.length) {
          a["symbol-sectors"] = JSON.stringify(groups.map(function (g) {
            return { sectionName: g.name, symbols: g.items.map(function (r) { return r.tv; }) };
          }));
          if (entry.attrs.indexOf("mode") >= 0) a.mode = "custom";
        } else missing = "No symbols in the list source.";
      }
    } else if (entry.bind === "news") {
      delete a.symbol;
    }
    return { attrs: a, missing: missing };
  }

  /** JSON config for a legacy (iframe) slot. */
  function buildLegacyConfig(entry, slot, ctx) {
    var c = {}, k;
    for (k in entry.defaults) c[k] = entry.defaults[k];
    var user = (slot && slot.config) || {};
    for (k in user) c[k] = user[k];
    c.locale = "en";
    c.colorTheme = ctx.theme === "dark" ? "dark" : "light";
    c.width = "100%";
    if (entry.height !== "auto") { c.height = "100%"; c.autosize = true; }
    var missing = "";
    if (isLinked(entry, slot)) {
      if (entry.bind === "symbol") {
        if (ctx.focus) c.symbol = ctx.focus.tv; else missing = "Select a symbol to show " + entry.name + ".";
      } else if (entry.bind === "legacy-symbols") {
        // Focus symbol first (it is the tab the widget opens on), then the list, without repeats.
        var seen = {}, items = [];
        (ctx.focus ? [ctx.focus] : []).concat(ctx.list).forEach(function (r) {
          if (!seen[r.tv]) { seen[r.tv] = true; items.push(r); }
        });
        if (items.length) c.symbols = items.map(function (r) { return [r.display, r.tv + "|1D"]; });
        else missing = "Select a symbol to show " + entry.name + ".";
      }
    }
    return { config: c, missing: missing };
  }

  // ------------------------------------------------------------------ embed-code import
  function decodeEntities(s) {
    return String(s).replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
  }
  function parseAttributes(s) {
    var out = {}, re = /([a-zA-Z_:][-a-zA-Z0-9_:.]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g, m;
    while ((m = re.exec(s))) {
      var v = m[2] !== undefined ? m[2] : m[3] !== undefined ? m[3] : m[4] !== undefined ? m[4] : "";
      out[m[1].toLowerCase()] = decodeEntities(v);
    }
    return out;
  }

  /**
   * Turn a TradingView embed snippet into a slot.
   * Returns { widget, attrs } (Web Component), { widget, config } (legacy) or throws Error.
   */
  function parseEmbedCode(text) {
    var src = String(text || "");
    var tagM = /<(tv-[a-z0-9-]+)\b([^>]*)>/i.exec(src);
    if (tagM && tagM[1].toLowerCase() !== "tv-custom-settings") {
      var id = tagM[1].toLowerCase().replace(/^tv-/, "");
      var entry = get(id);
      if (!entry || entry.kind !== "wc") throw new Error("Unknown widget <" + tagM[1] + ">.");
      var raw = parseAttributes(tagM[2]);
      var attrs = {};
      Object.keys(raw).forEach(function (k) {
        if (k === "style" || k === "class" || k === "id") return;
        if (entry.attrs.indexOf(k) < 0 && COMMON_ATTRS.indexOf(k) < 0) return;   // ignore what the widget doesn't understand
        if (k === "theme") return;                                                // the pane controls theme
        attrs[k] = raw[k];
      });
      return { widget: id, attrs: attrs };
    }
    var scrM = /embed-widget-([a-z0-9-]+)\.js[^>]*>([\s\S]*?)<\/script>/i.exec(src);
    if (scrM) {
      var lid = LEGACY_BY_SCRIPT[scrM[1]];
      if (!lid) throw new Error("This legacy widget (" + scrM[1] + ") has a Web Component version — copy the embed code from its current (non-legacy) page instead.");
      var cfg;
      try { cfg = JSON.parse(scrM[2].trim()); } catch (e) { throw new Error("The widget settings in that snippet are not valid JSON."); }
      ["colorTheme", "theme", "locale", "width", "height", "autosize"].forEach(function (k) { delete cfg[k]; });
      return { widget: lid, config: cfg };
    }
    throw new Error("No TradingView widget found. Paste the full embed code from a widget page.");
  }

  // ------------------------------------------------------------------ layouts
  var slotSeq = 0;
  function newSlot(widgetId, over) {
    var entry = get(widgetId);
    var s = { id: "s" + Date.now().toString(36) + (slotSeq++), widget: widgetId, height: entry ? entry.height : 300, link: true };
    if (entry && entry.kind === "wc") s.attrs = {}; else s.config = {};
    if (over) Object.keys(over).forEach(function (k) { s[k] = over[k]; });
    return s;
  }

  function defaultLayouts() {
    return [
      { id: "chart", name: "Chart", slots: [newSlot("advanced-chart", { id: "d1" })] },
      { id: "desk", name: "Trade desk", slots: [
        newSlot("ticker-tape", { id: "d2" }),
        newSlot("advanced-chart", { id: "d3" }),
        newSlot("technical-analysis", { id: "d4", height: 380 })] },
      { id: "research", name: "Research", slots: [
        newSlot("symbol-info", { id: "d5" }),
        newSlot("technical-analysis", { id: "d6", height: 380 }),
        newSlot("fundamental-data", { id: "d7" }),
        newSlot("company-profile", { id: "d8" }),
        newSlot("news-feed", { id: "d9", height: 480 })] },
      { id: "positions", name: "Positions", slots: [
        newSlot("market-overview", { id: "d10", height: "fill" }),
        newSlot("mini-chart", { id: "d11" })] },
      { id: "markets", name: "Markets", slots: [
        newSlot("heatmap", { id: "d12" }),
        newSlot("news-feed", { id: "d13", link: false, height: 480 }),
        newSlot("economic-calendar", { id: "d14" })] },
      lifecycleLayout(),
      snapshotsLayout()
    ];
  }

  /** The "Snapshots" gallery layout (also added once to layouts saved before it existed). */
  function snapshotsLayout() {
    return { id: "snapshots", name: "Snapshots", slots: [newSlot("trade-snapshots", { id: "d16" })] };
  }

  /** The "Trade lifecycle" default layout (also added once to layouts saved before it existed). */
  function lifecycleLayout() {
    return { id: "lifecycle", name: "Trade lifecycle", slots: [newSlot("trade-lifecycle", { id: "d15" })] };
  }

  /** Validate imported layouts JSON; drops unknown widgets instead of failing. */
  function sanitizeLayouts(data) {
    if (!Array.isArray(data)) throw new Error("Expected a list of layouts.");
    var ids = {};
    return data.filter(function (l) { return l && typeof l.name === "string" && Array.isArray(l.slots); }).map(function (l, i) {
      var id = String(l.id || "l" + i).replace(/[^\w-]/g, "") || "l" + i;
      while (ids[id]) id += "_";
      ids[id] = true;
      return {
        id: id,
        name: l.name.slice(0, 40),
        slots: l.slots.filter(function (s) { return s && get(s.widget); }).map(function (s) {
          var e = get(s.widget);
          var h = s.height === "fill" || s.height === "auto" ? s.height : Math.max(80, Math.min(2000, parseInt(s.height, 10) || 300));
          var out = { id: String(s.id || "") || newSlot(s.widget).id, widget: s.widget, height: h, link: s.link !== false };
          if (e.kind === "wc") out.attrs = (s.attrs && typeof s.attrs === "object") ? s.attrs : {};
          else out.config = (s.config && typeof s.config === "object") ? s.config : {};
          return out;
        })
      };
    });
  }

  return {
    CATALOG: CATALOG, SUGGEST: SUGGEST, COMMON_ATTRS: COMMON_ATTRS,
    get: get, categories: categories, moduleUrl: moduleUrl, legacyUrl: legacyUrl,
    isBooleanAttr: isBooleanAttr, isLinked: isLinked, linkLabel: linkLabel, needsFocus: needsFocus,
    buildAttributes: buildAttributes, buildLegacyConfig: buildLegacyConfig,
    parseEmbedCode: parseEmbedCode, parseAttributes: parseAttributes,
    newSlot: newSlot, defaultLayouts: defaultLayouts, lifecycleLayout: lifecycleLayout, snapshotsLayout: snapshotsLayout, sanitizeLayouts: sanitizeLayouts
  };
});
