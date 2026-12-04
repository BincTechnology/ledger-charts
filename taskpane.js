/*
 * Ledger Charts — Excel task pane that hosts TradingView widgets driven by the workbook.
 *
 * Modes
 *   Selection  – follows the selected cell. Inside a table it reads that row's Symbol column
 *                (falling back to Trade Identifier / OCC Contract); outside a table it uses the
 *                cell text if it is an upper-case ticker.
 *   Positions  – every distinct symbol in the configured tables (default vwOpenTradeChains, tblHoldings).
 *   Watchlist  – a free-text list kept in the pane's settings.
 *
 * The pane only READS the workbook. The single exception is the optional "open with this workbook"
 * checkbox, which writes Office's own auto-open flag into the document settings.
 */
(function () {
  "use strict";

  var S = window.LedgerSymbols;
  var VERSION = "1.0.0";
  var STORE_KEY = "ledgerCharts.settings.v1";
  var SYMBOL_HEADERS = ["symbol", "underlying symbol", "underlying", "ticker", "tv symbol",
                        "trade identifier", "occ contract", "contractkey"];
  var WIDGET_SRC = {
    overview: "https://s3.tradingview.com/external-embedding/embed-widget-symbol-overview.js",
    advanced: "https://s3.tradingview.com/external-embedding/embed-widget-advanced-chart.js"
  };
  var DEFAULTS = {
    mode: "selection",
    widget: "auto",
    interval: "D",
    theme: "auto",
    maxSymbols: 12,
    sources: "vwOpenTradeChains, tblHoldings",
    watchlist: "SPY, QQQ, IWM, /MES",
    pinned: false
  };

  var state = {
    inExcel: false,
    canReadTables: false,
    settings: loadSettings(),
    overrides: new Map(),
    aliases: new Map(),
    renderedKey: "",
    current: [],            // resolved symbols currently charted
    selectionSeq: 0,
    selectionTimer: null
  };

  var $ = function (id) { return document.getElementById(id); };

  // ---------------------------------------------------------------- settings
  function loadSettings() {
    var s = {};
    try { s = JSON.parse(window.localStorage.getItem(STORE_KEY) || "{}") || {}; } catch (e) { s = {}; }
    var out = {};
    Object.keys(DEFAULTS).forEach(function (k) { out[k] = (k in s) ? s[k] : DEFAULTS[k]; });
    out.maxSymbols = clampInt(out.maxSymbols, 1, 40, DEFAULTS.maxSymbols);
    return out;
  }
  function saveSettings() {
    try { window.localStorage.setItem(STORE_KEY, JSON.stringify(state.settings)); } catch (e) { /* storage unavailable: keep in memory */ }
  }
  function clampInt(v, lo, hi, dflt) {
    var n = parseInt(v, 10);
    if (isNaN(n)) return dflt;
    return Math.max(lo, Math.min(hi, n));
  }

  // ---------------------------------------------------------------- status / theme
  function setStatus(text, warn) {
    var el = $("status");
    el.textContent = text;
    el.title = text;
    el.classList.toggle("warn", !!warn);
  }

  function effectiveTheme() {
    var t = state.settings.theme;
    if (t === "light" || t === "dark") return t;
    try {
      var bg = window.Office && Office.context && Office.context.officeTheme && Office.context.officeTheme.bodyBackgroundColor;
      if (bg && /^#?[0-9a-f]{6}$/i.test(bg)) {
        var hex = bg.replace("#", "");
        var r = parseInt(hex.substr(0, 2), 16), g = parseInt(hex.substr(2, 2), 16), b = parseInt(hex.substr(4, 2), 16);
        return (0.299 * r + 0.587 * g + 0.114 * b) < 128 ? "dark" : "light";
      }
    } catch (e) { /* officeTheme not available in this host */ }
    return window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  }

  // ---------------------------------------------------------------- widget rendering
  function widgetKindFor(list) {
    if (state.settings.widget === "advanced") return "advanced";
    if (state.settings.widget === "overview") return "overview";
    return list.length === 1 ? "advanced" : "overview";
  }

  function render(list, sourceLabel) {
    var host = $("chartHost");
    var theme = effectiveTheme();
    document.body.classList.toggle("dark", theme === "dark");

    if (!list.length) {
      state.current = [];
      state.renderedKey = "";
      host.innerHTML = '<div class="empty">No symbols to chart.</div>';
      $("openTvBtn").disabled = true;
      return;
    }

    var kind = widgetKindFor(list);
    var shown = kind === "advanced" ? [list[0]] : list;
    var key = [kind, theme, state.settings.interval, shown.map(function (r) { return r.tv; }).join(",")].join("|");
    state.current = shown;
    $("openTvBtn").disabled = false;
    if (key === state.renderedKey) return;   // same chart already on screen: skip the reload flicker
    state.renderedKey = key;

    var config = kind === "advanced"
      ? S.advancedConfig(shown[0], theme, state.settings.interval)
      : S.overviewConfig(shown, theme);

    var container = document.createElement("div");
    container.className = "tradingview-widget-container";
    var target = document.createElement("div");
    target.className = "tradingview-widget-container__widget";
    // TradingView's embed terms require the attribution link to stay with the widget.
    var credit = document.createElement("div");
    credit.className = "tradingview-widget-copyright";
    var a = document.createElement("a");
    a.href = "https://www.tradingview.com/";
    a.rel = "noopener nofollow";
    a.target = "_blank";
    a.textContent = (sourceLabel ? sourceLabel + " · " : "") + "Charts by TradingView";
    credit.appendChild(a);

    var script = document.createElement("script");
    script.type = "text/javascript";
    script.async = true;
    script.src = WIDGET_SRC[kind];
    script.textContent = JSON.stringify(config);   // the embed script reads its config from its own body
    script.setAttribute("data-widget", kind);

    container.appendChild(target);
    container.appendChild(credit);
    container.appendChild(script);
    host.innerHTML = "";
    host.appendChild(container);
  }

  // ---------------------------------------------------------------- workbook reads
  function readTableValues(context, name) {
    var t = context.workbook.tables.getItemOrNullObject(name);
    return { table: t, load: function () { t.load("isNullObject"); } };
  }

  /** Load tableTVSymbolMap / tableSymbolAliases if the open workbook has them. */
  function loadSymbolMaps() {
    if (!state.inExcel) return Promise.resolve();
    return Excel.run(function (context) {
      var names = ["tableTVSymbolMap", "tableSymbolAliases"];
      var tables = names.map(function (n) { var r = readTableValues(context, n); r.load(); return r.table; });
      return context.sync().then(function () {
        var ranges = tables.map(function (t) {
          if (t.isNullObject) return null;
          var rg = t.getRange();
          rg.load("values");
          return rg;
        });
        return context.sync().then(function () {
          state.overrides = ranges[0] ? S.mapFromTable(ranges[0].values, "Symbol", "TV Symbol") : new Map();
          state.aliases = ranges[1] ? S.mapFromTable(ranges[1].values, "Old Symbol", "New Symbol") : new Map();
        });
      });
    }).catch(function (e) {
      setStatus("Could not read symbol map tables: " + errText(e), true);
    });
  }

  /** "vwOpenTradeChains, tblHoldings[Symbol]" -> [{table, column}] */
  function parseSources(text) {
    return String(text || "").split(/[,;\n]+/).map(function (s) { return s.trim(); }).filter(Boolean)
      .map(function (s) {
        var m = /^([^\[\]]+?)\s*(?:\[([^\]]+)\])?$/.exec(s);
        return m ? { table: m[1].trim(), column: (m[2] || "Symbol").trim() } : null;
      }).filter(Boolean);
  }

  function readPositionSymbols() {
    var sources = parseSources(state.settings.sources);
    if (!state.inExcel) return Promise.resolve({ values: [], found: [], missing: sources.map(fmtSource) });
    return Excel.run(function (context) {
      var cols = sources.map(function (src) {
        var t = context.workbook.tables.getItemOrNullObject(src.table);
        var c = t.columns.getItemOrNullObject(src.column);
        c.load("isNullObject");
        return { src: src, table: t, col: c };
      });
      return context.sync().then(function () {
        var bodies = cols.map(function (x) {
          if (x.col.isNullObject) return null;
          var b = x.col.getDataBodyRange();
          b.load("values");
          return b;
        });
        return context.sync().then(function () {
          var values = [], found = [], missing = [];
          cols.forEach(function (x, i) {
            if (!bodies[i]) { missing.push(fmtSource(x.src)); return; }
            found.push(fmtSource(x.src));
            bodies[i].values.forEach(function (row) { values.push(row[0]); });
          });
          return { values: values, found: found, missing: missing };
        });
      });
    });
  }
  function fmtSource(s) { return s.column === "Symbol" ? s.table : s.table + "[" + s.column + "]"; }

  /**
   * Work out the symbol for the current selection.
   * Returns { raw, strict, label } or null.
   */
  function readSelection() {
    return Excel.run(function (context) {
      var sel = context.workbook.getSelectedRange();
      sel.load("rowIndex,values");
      var tables = state.canReadTables ? sel.getTables(false) : null;
      if (tables) tables.load("items/name");
      return context.sync().then(function () {
        var cellValue = sel.values && sel.values[0] ? sel.values[0][0] : "";
        var fallback = { raw: cellValue, strict: true, label: "selected cell" };
        if (!tables || !tables.items.length) return fallback;

        var t = tables.items[0];
        var header = t.getHeaderRowRange();
        header.load("values");
        var body = t.getDataBodyRange();
        body.load("rowIndex,rowCount");
        return context.sync().then(function () {
          var names = header.values[0].map(function (h) { return String(h).trim().toLowerCase(); });
          var rowOff = sel.rowIndex - body.rowIndex;
          if (rowOff < 0 || rowOff >= body.rowCount) return fallback;   // header / total row
          var colIdx = -1, colName = "";
          for (var i = 0; i < SYMBOL_HEADERS.length && colIdx < 0; i++) {
            colIdx = names.indexOf(SYMBOL_HEADERS[i]);
            if (colIdx >= 0) colName = header.values[0][colIdx];
          }
          if (colIdx < 0) return fallback;
          var cell = body.getCell(rowOff, colIdx);
          cell.load("values");
          return context.sync().then(function () {
            return { raw: cell.values[0][0], strict: false, label: t.name + " › " + colName };
          });
        });
      });
    });
  }

  // ---------------------------------------------------------------- modes
  function opts(strict) { return { overrides: state.overrides, aliases: state.aliases, strict: !!strict }; }

  function refresh() {
    var mode = state.settings.mode;
    updateModeButtons();
    $("pinBtn").disabled = mode !== "selection";
    if (mode === "selection") return refreshSelection(true);
    if (mode === "positions") return refreshPositions();
    return refreshWatchlist();
  }

  function refreshWatchlist() {
    var all = S.resolveMany(S.parseWatchlist(state.settings.watchlist), opts(false));
    var list = all.slice(0, state.settings.maxSymbols);
    render(list, "Watchlist");
    setStatus(list.length
      ? "Watchlist · " + list.length + " symbol" + (list.length === 1 ? "" : "s") + truncNote(all.length, list.length)
      : "Watchlist is empty — add symbols in ⚙ Settings.", !list.length);
    return Promise.resolve();
  }

  function refreshPositions() {
    if (!state.inExcel) { setStatus("Positions needs Excel — open this pane from the Excel ribbon.", true); render([], ""); return Promise.resolve(); }
    setStatus("Reading positions…");
    return readPositionSymbols().then(function (res) {
      var all = S.resolveMany(res.values, opts(false));
      all.sort(function (a, b) { return a.display.localeCompare(b.display); });
      var list = all.slice(0, state.settings.maxSymbols);
      render(list, "Open positions");
      var msg = list.length
        ? "Positions · " + list.length + " symbol" + (list.length === 1 ? "" : "s") + truncNote(all.length, list.length) +
          " from " + (res.found.join(", ") || "—")
        : "No symbols found in " + (res.found.join(", ") || "the configured tables") + ".";
      if (res.missing.length) msg += " · not in this workbook: " + res.missing.join(", ");
      setStatus(msg, !list.length);
    }).catch(function (e) { setStatus("Could not read positions: " + errText(e), true); });
  }

  function truncNote(total, shown) {
    return total > shown ? " (first " + shown + " of " + total + " — raise the limit in ⚙)" : "";
  }

  function refreshSelection(force) {
    if (!state.inExcel) {
      setStatus("Selection mode needs Excel. Showing your watchlist instead.", true);
      return refreshWatchlist();
    }
    if (state.settings.pinned && !force) return Promise.resolve();
    var seq = ++state.selectionSeq;
    return readSelection().then(function (sel) {
      if (seq !== state.selectionSeq) return;                 // a newer selection already won
      var r = sel ? S.resolve(sel.raw, opts(sel.strict)) : null;
      if (!r) {
        if (!state.current.length) setStatus("Select a row in a ledger table (or a ticker cell) to chart it.");
        else setStatus("No symbol in this selection — still showing " + state.current[0].display + ".");
        return;
      }
      render([r], r.display);
      var detail = r.tv + " · " + sel.label + (r.note ? " · " + r.note : "");
      setStatus((state.settings.pinned ? "Pinned · " : "") + detail, /unmapped/.test(r.note));
    }).catch(function (e) {
      if (seq === state.selectionSeq) setStatus("Could not read the selection: " + errText(e), true);
    });
  }

  function onSelectionChanged() {
    if (state.settings.mode !== "selection" || state.settings.pinned) return Promise.resolve();
    clearTimeout(state.selectionTimer);
    // Debounce: arrow-key navigation fires many events; only chart where the cursor settles.
    state.selectionTimer = setTimeout(function () { refreshSelection(false); }, 250);
    return Promise.resolve();
  }

  function errText(e) {
    if (!e) return "unknown error";
    return (e.debugInfo && e.debugInfo.message) || e.message || String(e);
  }

  // ---------------------------------------------------------------- UI wiring
  function updateModeButtons() {
    Array.prototype.forEach.call(document.querySelectorAll(".modes button"), function (b) {
      b.setAttribute("aria-selected", String(b.getAttribute("data-mode") === state.settings.mode));
    });
    $("pinBtn").setAttribute("aria-pressed", String(!!state.settings.pinned));
  }

  function bindUi() {
    Array.prototype.forEach.call(document.querySelectorAll(".modes button"), function (b) {
      b.addEventListener("click", function () {
        state.settings.mode = b.getAttribute("data-mode");
        saveSettings();
        refresh();
      });
    });

    $("pinBtn").addEventListener("click", function () {
      state.settings.pinned = !state.settings.pinned;
      saveSettings();
      updateModeButtons();
      if (!state.settings.pinned) refreshSelection(true);
      else if (state.current.length) setStatus("Pinned · " + state.current[0].tv);
    });

    $("refreshBtn").addEventListener("click", function () {
      state.renderedKey = "";
      loadSymbolMaps().then(refresh);
    });

    $("openTvBtn").addEventListener("click", function () {
      if (!state.current.length) return;
      var url = S.tradingViewUrl(state.current[0]);
      try {
        if (window.Office && Office.context && Office.context.ui && Office.context.ui.openBrowserWindow) {
          Office.context.ui.openBrowserWindow(url);
          return;
        }
      } catch (e) { /* fall through */ }
      window.open(url, "_blank", "noopener");
    });

    $("settingsBtn").addEventListener("click", function () {
      var panel = $("settings");
      panel.hidden = !panel.hidden;
      $("settingsBtn").setAttribute("aria-expanded", String(!panel.hidden));
    });

    var s = state.settings;
    $("setWidget").value = s.widget;
    $("setInterval").value = s.interval;
    $("setTheme").value = s.theme;
    $("setMax").value = s.maxSymbols;
    $("setSources").value = s.sources;
    $("setWatchlist").value = s.watchlist;

    function bind(id, key, transform, evt) {
      $(id).addEventListener(evt || "change", function () {
        var v = $(id).value;
        state.settings[key] = transform ? transform(v) : v;
        saveSettings();
        state.renderedKey = "";
        refresh();
      });
    }
    bind("setWidget", "widget");
    bind("setInterval", "interval");
    bind("setTheme", "theme");
    bind("setMax", "maxSymbols", function (v) { var n = clampInt(v, 1, 40, DEFAULTS.maxSymbols); $("setMax").value = n; return n; });
    bind("setSources", "sources");
    bind("setWatchlist", "watchlist");

    var auto = $("setAutoOpen");
    if (state.inExcel && Office.context.document && Office.context.document.settings) {
      auto.checked = !!Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument");
      auto.addEventListener("change", function () {
        var ds = Office.context.document.settings;
        if (auto.checked) ds.set("Office.AutoShowTaskpaneWithDocument", true);
        else ds.remove("Office.AutoShowTaskpaneWithDocument");
        ds.saveAsync(function (res) {
          if (res.status !== Office.AsyncResultStatus.Succeeded) {
            setStatus("Could not save the auto-open setting: " + (res.error && res.error.message), true);
            auto.checked = !auto.checked;
          } else {
            setStatus(auto.checked
              ? "This workbook will open the pane automatically (takes effect after you save the workbook)."
              : "Auto-open removed (save the workbook to keep the change).");
          }
        });
      });
    } else {
      auto.disabled = true;
    }

    $("versionInfo").textContent = "Ledger Charts " + VERSION +
      (state.inExcel ? (state.canReadTables ? "" : " · table-aware selection needs ExcelApi 1.9") : " · running outside Excel");
  }

  // ---------------------------------------------------------------- startup
  function start(info) {
    state.inExcel = !!(info && window.Office && info.host === Office.HostType.Excel);
    state.canReadTables = state.inExcel && Office.context.requirements.isSetSupported("ExcelApi", "1.9");
    bindUi();
    updateModeButtons();

    var ready = Promise.resolve();
    if (state.inExcel) {
      ready = loadSymbolMaps().then(function () {
        return Excel.run(function (context) {
          context.workbook.onSelectionChanged.add(onSelectionChanged);
          return context.sync();
        });
      }).catch(function (e) { setStatus("Startup issue: " + errText(e), true); });
    }
    ready.then(refresh);
  }

  if (window.Office && typeof Office.onReady === "function") {
    Office.onReady(start);
  } else {
    // office.js unavailable (opened directly in a browser): run as a plain watchlist page.
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", function () { start(null); });
    else start(null);
  }

  // Exposed for the test harness only.
  window.__ledgerCharts = { state: state, refresh: refresh, onSelectionChanged: onSelectionChanged, parseSources: parseSources };
})();
