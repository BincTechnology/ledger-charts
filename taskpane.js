/*
 * Ledger Charts 2 — Excel task pane hosting any TradingView widget, driven by the workbook.
 *
 * Concepts
 *   Layout        a named, ordered stack of widget slots (editable; several defaults provided).
 *   Focus symbol  the one symbol single-symbol widgets show. Set by the Excel selection (unless pinned),
 *                 by clicking a symbol inside any Web Component widget, or by typing it.
 *   List          the symbols list widgets show — open positions (grouped by source table) or the watchlist.
 *
 * Web Component widgets are updated in place by changing attributes (TradingView documents live
 * attribute updates); legacy iframe widgets are rebuilt only when their config actually changes.
 * The pane only READS the workbook; the one write is the optional Office auto-open flag.
 */
(function () {
  "use strict";

  var S = window.LedgerSymbols;
  var W = window.LedgerWidgets;
  var LC = window.LedgerLifecycle;
  var SN = window.LedgerSnapshots;
  var VERSION = "2.4.0";
  var SETTINGS_KEY = "ledgerCharts.settings.v2";
  var LAYOUTS_KEY = "ledgerCharts.layouts.v2";
  var V1_KEY = "ledgerCharts.settings.v1";
  var POPOUT_KEY = "ledgerCharts.popout.v2";
  var LIFECYCLE_ADDED_KEY = "ledgerCharts.lifecycleLayout.v1";   // the Trade lifecycle layout was offered once
  var SNAPSHOTS_ADDED_KEY = "ledgerCharts.snapshotsLayout.v1";   // the Snapshots layout was offered once
  var GALLERY_TABLES = ["qChartImages"];
  var LC_CHUNK = 10000;                // rows per read when loading the big tables (keeps each sync small)
  var LC_RELOAD_DEBOUNCE_MS = 2000;    // a KPI refresh rewrites these tables many times: reload once it settles
  // FT owns tableTVSymbolMap / tableSymbolAliases; KPI reads them through Power Query bridges named vw*.
  var MAP_TABLES = ["tableTVSymbolMap", "vwTVSymbolMap"];
  var ALIAS_TABLES = ["tableSymbolAliases", "vwSymbolAliases"];
  var RELOAD_DEBOUNCE_MS = 1000;    // a Power Query refresh rewrites many cells: reload once it settles
  var SAFETY_CHECK_MS = 30000;      // re-check the tables at most this often, in case a change event was missed
  // This same page runs as the pop-out window (an Office dialog) when opened with ?popout=1.
  var POPOUT = /[?&]popout=1(?:&|$)/.test(window.location.search);
  var SYMBOL_HEADERS = ["symbol", "underlying symbol", "underlying", "ticker", "tv symbol",
                        "trade identifier", "occ contract", "contractkey"];
  var SOURCE_LABELS = { vwopentradechains: "Open trades", tblholdings: "Holdings", vwopenpositions: "Open positions" };
  var DEFAULTS = {
    theme: "auto",
    listSource: "positions",
    maxSymbols: 20,
    sources: "vwOpenTradeChains, tblHoldings",
    watchlist: "SPY, QQQ, IWM, /MES",
    pinned: false,
    activeLayout: "chart",
    snapshotFolder: "Fraxional Trading/Trading Ledgers/Chart Images"
  };

  var state = {
    inExcel: false,
    canReadTables: false,
    settings: loadSettings(),
    layouts: loadLayouts(),
    overrides: new Map(),
    aliases: new Map(),
    exchanges: new Map(),
    focus: null,          // resolved symbol
    focusLabel: "",
    list: [],             // resolved symbols
    groups: [],           // [{name, items}]
    listNote: "",
    slotEls: {},          // slot.id -> { wrap, holder, el, kind, key }
    loadedModules: {},
    selectionSeq: 0,
    selectionTimer: null,
    editorOpenSlot: null,
    mapTable: "",          // which map / alias tables this workbook has (for change watching)
    aliasTable: "",
    tableHandlers: [],     // Excel event registrations, removed before re-registering
    reloadTimer: null,
    lastCheck: 0,
    listSig: "",
    dialog: null,          // pane side: the open pop-out
    canPopOut: false,
    broadcastTimer: null,
    themeOverride: "",     // pop-out side: theme pushed by the pane
    popoutLayout: (readJsonEarly(POPOUT_KEY) || {}).layout || "",
    lc: {                  // Trade lifecycle (KPI data)
      index: null,         // LedgerLifecycle.buildIndex(...) once loaded
      loading: null,       // promise while loading
      error: "",
      version: 0,          // bumps on every (re)load, so open charts redraw
      stale: false,
      tables: {},          // role -> table name actually found
      handlers: [],
      timer: null,
      tradeId: "",         // the trade being shown
      tradeLabel: "",      // where it came from
      list: [],            // trade ids for the picker
      model: null,         // pop-out side: model pushed by the pane
      popoutTrades: false
    },
    snap: {                // chart snapshots in OneDrive
      saved: {},           // tradeId -> [{name, webUrl}] (from the folder listing)
      saving: false
    },
    gal: {                 // Snapshots gallery
      rows: null,          // qChartImages rows ({}s), or [] when the table isn't in this workbook
      table: "",           // the table found
      loading: null, error: "", handlers: [], timer: null, version: 0,
      items: null,         // OneDrive listing with thumbnails (Graph), or null until loaded
      itemsError: "", itemsLoading: null, itemsAt: 0,
      view: null           // enlarged image: { tradeId, name }
    }
  };
  function readJsonEarly(key) {
    try { return JSON.parse(window.localStorage.getItem(key) || "null"); } catch (e) { return null; }
  }

  var $ = function (id) { return document.getElementById(id); };

  // ================================================================ persistence
  function readJson(key) {
    try { return JSON.parse(window.localStorage.getItem(key) || "null"); } catch (e) { return null; }
  }
  function writeJson(key, v) {
    try { window.localStorage.setItem(key, JSON.stringify(v)); } catch (e) { /* storage unavailable: in-memory only */ }
  }
  function loadSettings() {
    var s = readJson(SETTINGS_KEY);
    if (!s) {   // carry over what still applies from version 1
      var v1 = readJson(V1_KEY) || {};
      s = {};
      ["theme", "sources", "watchlist", "maxSymbols", "pinned"].forEach(function (k) { if (k in v1) s[k] = v1[k]; });
      if (v1.mode === "watchlist") s.listSource = "watchlist";
    }
    var out = {};
    Object.keys(DEFAULTS).forEach(function (k) { out[k] = (k in s) ? s[k] : DEFAULTS[k]; });
    out.maxSymbols = clampInt(out.maxSymbols, 1, 60, DEFAULTS.maxSymbols);
    return out;
  }
  function saveSettings() { writeJson(SETTINGS_KEY, state.settings); }
  function loadLayouts() {
    var raw = readJson(LAYOUTS_KEY);
    if (raw) {
      try {
        var l = W.sanitizeLayouts(raw);
        if (l.length) {
          // Layouts saved before 2.2/2.4 lack Trade lifecycle / Snapshots: add each once
          // (deleting it later is respected).
          [[LIFECYCLE_ADDED_KEY, "trade-lifecycle", W.lifecycleLayout],
           [SNAPSHOTS_ADDED_KEY, "trade-snapshots", W.snapshotsLayout]].forEach(function (m) {
            if (readJson(m[0])) return;
            if (!l.some(function (x) { return x.slots.some(function (sl) { return sl.widget === m[1]; }); })) {
              var add = m[2]();
              while (l.some(function (x) { return x.id === add.id; })) add.id += "_";
              l.push(add);
              writeJson(LAYOUTS_KEY, l);
            }
            writeJson(m[0], true);
          });
          return l;
        }
      } catch (e) { /* fall through */ }
    }
    writeJson(LIFECYCLE_ADDED_KEY, true);
    writeJson(SNAPSHOTS_ADDED_KEY, true);
    return W.defaultLayouts();
  }
  function saveLayouts() { writeJson(LAYOUTS_KEY, state.layouts); }
  function clampInt(v, lo, hi, dflt) {
    var n = parseInt(v, 10);
    return isNaN(n) ? dflt : Math.max(lo, Math.min(hi, n));
  }

  function activeLayout() {
    var want = POPOUT ? state.popoutLayout : state.settings.activeLayout;
    var l = state.layouts.filter(function (x) { return x.id === want; })[0];
    if (!l) {
      l = state.layouts[0];
      if (POPOUT) state.popoutLayout = l.id; else state.settings.activeLayout = l.id;
    }
    return l;
  }

  // ================================================================ status / theme
  function setStatus(text, warn) {
    var el = $("status");
    el.textContent = text;
    el.title = text;
    el.classList.toggle("warn", !!warn);
  }
  function effectiveTheme() {
    if (POPOUT && state.themeOverride) return state.themeOverride;
    var t = state.settings.theme;
    if (t === "light" || t === "dark") return t;
    try {
      var bg = window.Office && Office.context && Office.context.officeTheme && Office.context.officeTheme.bodyBackgroundColor;
      if (bg && /^#?[0-9a-f]{6}$/i.test(bg)) {
        var h = bg.replace("#", "");
        var r = parseInt(h.substr(0, 2), 16), g = parseInt(h.substr(2, 2), 16), b = parseInt(h.substr(4, 2), 16);
        return (0.299 * r + 0.587 * g + 0.114 * b) < 128 ? "dark" : "light";
      }
    } catch (e) { /* officeTheme not available */ }
    return window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  }
  function errText(e) {
    if (!e) return "unknown error";
    return (e.debugInfo && e.debugInfo.message) || e.message || String(e);
  }

  // ================================================================ widget rendering
  function ensureModule(entry) {
    var url = W.moduleUrl(entry, "en");
    if (state.loadedModules[url]) return;
    state.loadedModules[url] = true;
    var s = document.createElement("script");
    s.type = "module";
    s.src = url;
    s.onerror = function () { setStatus("Could not load " + entry.name + " from TradingView (offline?).", true); };
    document.head.appendChild(s);
  }

  function ctx() {
    return { focus: state.focus, list: state.list, groups: state.groups, theme: effectiveTheme() };
  }

  function renderAll() {
    var layout = activeLayout();
    var host = $("slots");
    var theme = effectiveTheme();
    document.documentElement.classList.toggle("dark", theme === "dark");
    var c = ctx();

    var keep = {};
    layout.slots.forEach(function (slot) { keep[slot.id] = true; });
    Object.keys(state.slotEls).forEach(function (id) {
      if (!keep[id]) { clearHolder(state.slotEls[id]); state.slotEls[id].wrap.remove(); delete state.slotEls[id]; }
    });

    if (!layout.slots.length) {
      Object.keys(state.slotEls).forEach(function (id) { clearHolder(state.slotEls[id]); });
      host.innerHTML = '<div class="empty">This layout is empty — press ✎ to add widgets.</div>';
      state.slotEls = {};
      updateOpenButton();
      scheduleBroadcast();
      return;
    }
    var emptyMsg = host.querySelector(".empty");
    if (emptyMsg) emptyMsg.remove();

    var pos = 0;
    layout.slots.forEach(function (slot) {
      var entry = W.get(slot.widget);
      if (!entry) return;
      var rec = state.slotEls[slot.id];
      if (!rec) {
        var wrap = document.createElement("div");
        wrap.className = "slot";
        wrap.setAttribute("data-slot", slot.id);
        var holder = document.createElement("div");
        holder.className = "w";
        wrap.appendChild(holder);
        rec = state.slotEls[slot.id] = { wrap: wrap, holder: holder, el: null, kind: "", key: "" };
      }
      // Never re-attach a widget that is already in place: detaching a TradingView Web Component
      // (even to re-append it in the same spot) breaks its data feed, and later symbol changes then
      // only half-apply (verified live 2026-12-04; the Advanced Chart is the one that recovers).
      // A widget that really has to move (reordered) is rebuilt instead.
      var here = host.children[pos];
      if (here !== rec.wrap) {
        var moving = rec.wrap.parentNode === host;
        host.insertBefore(rec.wrap, here || null);
        if (moving) { clearHolder(rec); rec.el = null; rec.kind = ""; rec.key = ""; }
      }
      pos++;
      var h = slot.height;
      rec.wrap.className = "slot " + (h === "fill" ? "fill" : h === "auto" ? "auto" : "fixed");
      rec.wrap.style.height = (typeof h === "number") ? h + "px" : "";

      if (entry.kind === "wc") renderWc(rec, entry, slot, c);
      else if (entry.id === "trade-snapshots") renderGallery(rec, entry, slot, c);
      else if (entry.kind === "native") renderLifecycle(rec, entry, slot, c);
      else renderLegacy(rec, entry, slot, c);
    });
    updateOpenButton();
    scheduleBroadcast();
  }

  /** Empty a slot, first letting whatever is in it clean up (a Lightweight Chart must be removed explicitly). */
  function clearHolder(rec) {
    if (rec.destroy) { try { rec.destroy(); } catch (e) { /* already gone */ } rec.destroy = null; }
    rec.holder.innerHTML = "";
  }

  function showMsg(rec, text) {
    rec.wrap.classList.add("has-msg");   // a message needs no widget-sized box
    if (rec.kind === "msg" && rec.key === text) return;
    clearHolder(rec);
    var d = document.createElement("div");
    d.className = "slot-msg";
    d.textContent = text;
    rec.holder.appendChild(d);
    rec.el = null; rec.kind = "msg"; rec.key = text;
  }

  function renderWc(rec, entry, slot, c) {
    var b = W.buildAttributes(entry, slot, c);
    if (b.missing) { showMsg(rec, b.missing); return; }
    ensureModule(entry);
    rec.wrap.classList.remove("has-msg");
    if (!rec.el || rec.kind !== "wc" || rec.el.tagName.toLowerCase() !== entry.tag) {
      clearHolder(rec);
      rec.el = document.createElement(entry.tag);
      rec.el.className = "tv-el";
      rec.holder.appendChild(rec.el);
      rec.kind = "wc";
    }
    // Live attribute diff: TradingView Web Components re-render on attribute change.
    var el = rec.el, want = b.attrs;
    Array.prototype.slice.call(el.attributes).forEach(function (a) {
      if (a.name === "class" || a.name === "style") return;
      if (!(a.name in want)) el.removeAttribute(a.name);
    });
    Object.keys(want).forEach(function (k) {
      if (el.getAttribute(k) !== want[k]) el.setAttribute(k, want[k]);
    });
    rec.key = JSON.stringify(want);
  }

  function renderLegacy(rec, entry, slot, c) {
    var b = W.buildLegacyConfig(entry, slot, c);
    if (b.missing) { showMsg(rec, b.missing); return; }
    var key = JSON.stringify(b.config);
    rec.wrap.classList.remove("has-msg");
    if (rec.kind === "legacy" && rec.key === key) return;   // unchanged: don't reload the iframe
    clearHolder(rec);
    var container = document.createElement("div");
    container.className = "tradingview-widget-container";
    var target = document.createElement("div");
    target.className = "tradingview-widget-container__widget";
    var credit = document.createElement("div");
    credit.className = "tradingview-widget-copyright";
    var a = document.createElement("a");
    a.href = "https://www.tradingview.com/";
    a.rel = "noopener nofollow";
    a.target = "_blank";
    a.textContent = "Track all markets on TradingView";   // attribution required by TradingView's embed terms
    credit.appendChild(a);
    var script = document.createElement("script");
    script.type = "text/javascript";
    script.async = true;
    script.src = W.legacyUrl(entry);
    script.textContent = key;   // the embed script reads its config from its own body
    container.appendChild(target);
    container.appendChild(credit);
    container.appendChild(script);
    rec.holder.appendChild(container);
    rec.kind = "legacy"; rec.key = key; rec.el = container;
  }

  // ================================================================ Trade lifecycle (KPI data, Lightweight Charts)
  function layoutHasLifecycle(layout) {
    return (layout || activeLayout()).slots.some(function (sl) { return sl.widget === "trade-lifecycle"; });
  }
  function lifecycleFollows() {
    return activeLayout().slots.some(function (sl) { return sl.widget === "trade-lifecycle" && sl.link !== false; });
  }
  function galleryFollows() {
    return activeLayout().slots.some(function (sl) { return sl.widget === "trade-snapshots" && sl.link !== false; });
  }
  /** A Trade Identifier we know of: a KPI trade, or one with images in qChartImages. */
  function knownTrade(id) {
    if (!id) return false;
    if (state.lc.index && (state.lc.index.chains.has(id) || state.lc.index.ledger.has(id))) return true;
    return (state.gal.rows || []).some(function (r) { return r["Trade Identifier"] === id; });
  }

  /**
   * Read the named columns of one table in chunks. Returns { name, cols, rows } (rows as arrays, in
   * `cols` order; a column the table doesn't have is left out of `cols`) or null when no table of
   * any of `def.names` exists.
   */
  function readLcTable(context, def) {
    var tables = def.names.map(function (n) { var t = context.workbook.tables.getItemOrNullObject(n); t.load("isNullObject,name"); return t; });
    return context.sync().then(function () {
      var t = tables.filter(function (x) { return !x.isNullObject; })[0];
      if (!t) return null;
      var header = t.getHeaderRowRange(); header.load("values");
      var body = t.getDataBodyRange(); body.load("rowIndex,columnIndex,rowCount");
      var ws = t.worksheet;
      return context.sync().then(function () {
        var names = header.values[0].map(function (h) { return String(h).trim(); });
        var missing = def.need.filter(function (c) { return names.indexOf(c) < 0; });
        if (missing.length) throw new Error(t.name + " has no column " + missing.join(", "));
        var cols = def.need.concat(def.opt).filter(function (c) { return names.indexOf(c) >= 0; });
        var idx = cols.map(function (c) { return names.indexOf(c); });
        var rows = [];
        var total = body.rowCount;
        // An empty table still reports one (blank) body row.
        var start = 0;
        function next() {
          if (start >= total) return { name: t.name, cols: cols, rows: rows };
          var n = Math.min(LC_CHUNK, total - start);
          var parts = idx.map(function (ci) {
            var r = ws.getRangeByIndexes(body.rowIndex + start, body.columnIndex + ci, n, 1);
            r.load("values");
            return r;
          });
          return context.sync().then(function () {
            for (var i = 0; i < n; i++) {
              var row = new Array(parts.length), blank = true;
              for (var j = 0; j < parts.length; j++) { row[j] = parts[j].values[i][0]; if (row[j] !== "" && row[j] !== null) blank = false; }
              if (!blank) rows.push(row);
            }
            start += n;
            return next();
          });
        }
        return next();
      });
    });
  }

  /** Load (or reload) every table the lifecycle view uses. Resolves when state.lc.index is ready. */
  function loadLifecycleData(reason) {
    if (!state.inExcel) return Promise.resolve();
    if (state.lc.loading) return state.lc.loading;
    var t0 = Date.now();
    setStatus("Loading trade data" + (reason ? " (" + reason + ")" : "") + "…");
    state.lc.loading = Excel.run(function (context) {
      var raw = {}, found = {};
      // The KPI marker table is read first: in FT it's missing, and FT then reads nothing else
      // (the lifecycle view is KPI-only, and FT never reads KPI data).
      var roles = [LC.KPI_MARKER].concat(Object.keys(LC.TABLES).filter(function (r) { return r !== LC.KPI_MARKER; }));
      var chain = Promise.resolve();
      roles.forEach(function (role) {
        chain = chain.then(function () {
          if (role !== LC.KPI_MARKER && !raw[LC.KPI_MARKER]) return;
          return readLcTable(context, LC.TABLES[role]).then(function (t) { raw[role] = t; if (t) found[role] = t.name; });
        });
      });
      return chain.then(function () { return { raw: raw, found: found }; });
    }).then(function (res) {
      state.lc.tables = res.found;
      state.lc.index = LC.buildIndex(res.raw);
      state.lc.list = LC.tradeList(state.lc.index);
      state.lc.error = "";
      state.lc.stale = false;
      state.lc.version++;
      watchLifecycleTables();
      setStatus(state.lc.index.kpi
        ? "Trade data loaded (" + state.lc.list.length + " trades, " + ((Date.now() - t0) / 1000).toFixed(1) + " s)."
        : "Trade lifecycle charts are drawn in the KPI workbook.");
    }).catch(function (e) {
      state.lc.error = "Could not read the trade tables: " + errText(e);
      setStatus(state.lc.error, true);
    }).then(function () {
      state.lc.loading = null;
      renderAll();
    });
    return state.lc.loading;
  }

  /** Reload the lifecycle data after KPI refreshes those tables (debounced; only while it's on screen). */
  function onLifecycleTableChanged() {
    clearTimeout(state.lc.timer);
    state.lc.timer = setTimeout(function () {
      state.lc.stale = true;
      if (layoutHasLifecycle()) loadLifecycleData("tables changed");
    }, LC_RELOAD_DEBOUNCE_MS);
    return Promise.resolve();
  }
  function watchLifecycleTables() {
    if (!state.inExcel || !Office.context.requirements.isSetSupported("ExcelApi", "1.7")) return;
    var old = state.lc.handlers;
    state.lc.handlers = [];
    var names = Object.keys(state.lc.tables).map(function (k) { return state.lc.tables[k]; });
    Promise.all(old.map(function (h) {
      return Excel.run(h.context, function (ctx2) { h.remove(); return ctx2.sync(); }).catch(function () { /* gone */ });
    })).then(function () {
      if (!names.length) return;
      return Excel.run(function (context) {
        names.forEach(function (n) { state.lc.handlers.push(context.workbook.tables.getItem(n).onChanged.add(onLifecycleTableChanged)); });
        return context.sync();
      });
    }).catch(function (e) { setStatus("Could not watch the trade tables for changes: " + errText(e), true); });
  }

  function setTrade(id, label) {
    id = String(id || "").trim();
    if (!id || id === state.lc.tradeId) return false;
    state.lc.tradeId = id;
    state.lc.tradeLabel = label || "";
    return true;
  }

  function lifecycleModel(slot) {
    var cfg = slot.config || {};
    var e = W.get("trade-lifecycle").defaults;
    return LC.buildModel(state.lc.index, state.lc.tradeId, { contextDays: cfg.contextDays || e.contextDays });
  }

  function renderLifecycle(rec, entry, slot) {
    if (!LC || !window.LightweightCharts) { showMsg(rec, "The chart library didn't load — check the connection and press ⟳."); return; }
    var model;
    if (POPOUT) {
      model = state.lc.model;
      if (!model) {
        if (!state.lc.popoutTrades) { state.lc.popoutTrades = true; sendToPane({ type: "lifecycle" }); }
        showMsg(rec, "Waiting for trade data from the pane… (it follows the trade selected in Excel or in the pane).");
        return;
      }
    } else {
      if (!state.inExcel) { showMsg(rec, "Trade lifecycle reads the KPI workbook — open the pane in Excel."); return; }
      if (state.lc.error) { showMsg(rec, state.lc.error + " Press ⟳ to retry."); return; }
      if (!state.lc.index) {
        showMsg(rec, "Loading trade data…");
        if (!state.lc.loading) loadLifecycleData();
        return;
      }
      if (!state.lc.index.kpi) {
        showMsg(rec, "Trade lifecycle charts are drawn in the KPI workbook — FT doesn't read KPI's snapshot tables. " +
                     "Open the pane in KPI to chart a trade.");
        return;
      }
      if (!state.lc.tradeId && state.lc.list.length) setTrade(state.lc.list[0], "most recent trade");
      model = state.lc.tradeId ? lifecycleModel(slot) : null;
    }
    var theme = effectiveTheme();
    var cfg = slot.config || {};
    var showActions = cfg.showActions !== false;
    var key = JSON.stringify([POPOUT ? (model && model.id) + "|" + JSON.stringify(model) : state.lc.tradeId, state.lc.version,
                              theme, cfg.contextDays || 14, showActions]);
    if (rec.kind === "lifecycle" && rec.key === key) return;
    rec.wrap.classList.remove("has-msg");
    clearHolder(rec);
    rec.kind = "lifecycle"; rec.key = key; rec.el = null;

    var box = el("div", { className: "lc" });
    var head = el("div", { className: "lc-head" });
    if (!POPOUT) {
      var dlId = "lcTrades";
      if (!document.getElementById(dlId)) document.body.appendChild(el("datalist", { id: dlId }));
      var dl = document.getElementById(dlId);
      if (dl.getAttribute("data-version") !== String(state.lc.version)) {
        dl.innerHTML = "";
        state.lc.list.forEach(function (id) { dl.appendChild(el("option", { value: id })); });
        dl.setAttribute("data-version", String(state.lc.version));
      }
      var pick = el("input", { type: "text", className: "lc-pick", spellcheck: false, value: state.lc.tradeId,
        title: "Type or pick a Trade Identifier" + (slot.link !== false ? " — selecting a row with a Trade Identifier in Excel also switches it" : ""),
        "aria-label": "Trade Identifier",
        on: { change: function () {
          var v = pick.value.trim();
          if (!LC.buildModel(state.lc.index, v, {})) { setStatus("“" + v + "” isn't a Trade Identifier in this workbook.", true); pick.value = state.lc.tradeId; return; }
          if (setTrade(v, "picked")) {
            // Keep the focus symbol (other widgets, Open in TradingView) on the trade's underlying.
            var m = LC.buildModel(state.lc.index, v, {});
            var r = !state.settings.pinned && m ? S.resolve(m.symbol, opts(false)) : null;
            if (r) setFocus(r, "trade picked");
            renderAll();
          }
        } } });
      pick.setAttribute("list", dlId);
      head.appendChild(pick);
      if (state.lc.tradeId && state.lc.index && state.lc.index.kpi && SN) head.appendChild(snapshotControls(rec, slot));
    } else {
      head.appendChild(el("span", { className: "lc-title", text: model ? model.id : "" }));
    }
    box.appendChild(head);

    if (!model) {
      box.appendChild(el("div", { className: "slot-msg", text: state.lc.tradeId ? "“" + state.lc.tradeId + "” isn't in this workbook's trades." : "No trades found." }));
      rec.holder.appendChild(box);
      return;
    }
    var sum = LC.summary(model);
    var windowText = "Chart " + LC.longDate(model.from) + " → " + LC.longDate(model.to) +
      (state.lc.tradeLabel && !POPOUT ? " · " + state.lc.tradeLabel : "");
    head.appendChild(el("span", { className: "lc-sub", text: sum.subtitle, title: sum.subtitle + "\n" + windowText }));
    var stats = el("div", { className: "lc-stats" });
    sum.stats.forEach(function (st) {
      var v = el("b", { text: st[1] });
      if (st[0] === "Net P&L" && model.netPnl !== null) v.className = model.netPnl >= 0 ? "pos" : "neg";
      stats.appendChild(el("span", null, [el("span", { className: "k", text: st[0] }), v]));
    });
    box.appendChild(stats);
    var notes = [];
    if (model.priceNote) notes.push(model.priceNote);
    if (model.fromLedger) notes.push("Not in vwTradeChains yet — summary built from the ledger rows.");
    if (notes.length) box.appendChild(el("div", { className: "lc-note", text: notes.join(" ") }));

    var chartHost = el("div", { className: "lc-chart" });
    box.appendChild(chartHost);

    var legend = el("div", { className: "lc-legend" });
    function key2(color, text, style) {
      legend.appendChild(el("span", null, [el("i", { className: "sw " + (style || ""), style: "--c:" + color }), document.createTextNode(text)]));
    }
    var pal = LC.palette(theme);
    if (model.bars.length) { key2(pal.close, model.symbol + " close"); key2(pal.bar, "daily range", "bar"); }
    if (model.legs.some(function (l) { return l.kind === "option" && l.side === "short"; })) key2(pal.short, "short strike", "dash");
    if (model.legs.some(function (l) { return l.kind === "option" && l.side === "long"; })) key2(pal.long, "long strike", "dash");
    if (model.legs.some(function (l) { return l.kind !== "option"; })) key2(pal.stock, "entry price");
    if (model.pnl.length) key2(pal.up, "cum net P&L (cash)");
    sum.riskStates.forEach(function (st) { key2(LC.RISK_COLORS[st] || pal.muted, st, "block"); });
    box.appendChild(legend);

    if (showActions && model.events.length) {
      var tbl = el("table", { className: "lc-actions" });
      model.events.forEach(function (ev) {
        var stl = LC.EVENT_STYLE[ev.kind] || {};
        tbl.appendChild(el("tr", null, [
          el("td", { className: "d", text: LC.shortDate(ev.t) }),
          el("td", { className: "kind", style: "color:" + (stl.color || "inherit"), text: ev.kind }),
          el("td", { className: "what", text: ev.rows.join(" · ") }),
          el("td", { className: "net " + (ev.net === null ? "" : ev.net >= 0 ? "pos" : "neg"), text: ev.net === null ? "" : LC.money(ev.net, true) })
        ]));
      });
      var det = el("details", { className: "lc-actions-box" }, [el("summary", { text: "Ledger actions (" + model.events.length + ")" }), tbl]);
      box.appendChild(det);
    }
    rec.holder.appendChild(box);
    try {
      var drawn = LC.drawChart(chartHost, model, { LightweightCharts: window.LightweightCharts, theme: theme });
      rec.destroy = drawn.destroy;
      rec.chart = drawn;
    } catch (e) {
      chartHost.appendChild(el("div", { className: "slot-msg", text: "Could not draw the chart: " + errText(e) }));
    }
  }

  // ---------------------------------------------------------------- Snapshots gallery (FT and KPI)
  // Lists a trade's images from the OneDrive Chart Images folder. Pictures come from OneDrive
  // (Microsoft Graph, silent sign-in through Excel); notes and dates from this workbook's own
  // qChartImages table when it has one. Reads nothing from the other workbook, so it's fine in FT.
  function loadGalleryRows(reason) {
    if (!state.inExcel) return Promise.resolve();
    if (state.gal.loading) return state.gal.loading;
    state.gal.loading = Excel.run(function (context) {
      return readLcTable(context, { names: GALLERY_TABLES, need: ["Trade Identifier", "Image Name"],
                                    opt: ["Image Number", "Tag", "Image Link", "Saved At", "Note", "Data As Of", "Source"] });
    }).then(function (t) {
      state.gal.table = t ? t.name : "";
      state.gal.rows = t ? t.rows.map(function (r) { var o = {}; t.cols.forEach(function (c, i) { o[c] = r[i]; }); return o; }) : [];
      state.gal.error = "";
      state.gal.version++;
      watchGalleryTable();
    }).catch(function (e) {
      state.gal.rows = [];
      state.gal.error = "Could not read qChartImages: " + errText(e);
    }).then(function () { state.gal.loading = null; renderAll(); });
    return state.gal.loading;
  }
  function watchGalleryTable() {
    if (!state.inExcel || !state.gal.table || state.gal.handlers.length || !Office.context.requirements.isSetSupported("ExcelApi", "1.7")) return;
    Excel.run(function (context) {
      state.gal.handlers.push(context.workbook.tables.getItem(state.gal.table).onChanged.add(function () {
        clearTimeout(state.gal.timer);
        state.gal.timer = setTimeout(function () { state.gal.items = null; loadGalleryRows("qChartImages changed"); }, LC_RELOAD_DEBOUNCE_MS);
        return Promise.resolve();
      }));
      return context.sync();
    }).catch(function () { /* auto-refresh is a convenience; ⟳ still works */ });
  }
  function loadGalleryItems(force) {
    if (!SN || !SN.authSupported()) { state.gal.itemsError = "no-auth"; return Promise.resolve(); }
    if (state.gal.itemsLoading) return state.gal.itemsLoading;
    if (state.gal.items && !force && Date.now() - state.gal.itemsAt < 45 * 60000) return Promise.resolve();   // thumbnail links expire
    state.gal.itemsLoading = SN.gallery(state.settings.snapshotFolder).then(function (g) {
      state.gal.items = g.items; state.gal.itemsAt = Date.now(); state.gal.itemsError = "";
    }, function (e) {
      state.gal.items = null; state.gal.itemsError = SN.describe(e);
    }).then(function () { state.gal.itemsLoading = null; state.gal.version++; renderAll(); });
    return state.gal.itemsLoading;
  }

  /** The trade's images: OneDrive listing joined to qChartImages (either may be missing). Newest first. */
  function galleryImages(tradeId) {
    var byName = {};
    (state.gal.rows || []).forEach(function (r) { if (r["Trade Identifier"] === tradeId) byName[r["Image Name"]] = { row: r }; });
    if (state.gal.items) {
      var mine = SN.imagesFor(tradeId, state.gal.items.map(function (i) { return i.name; }));
      mine.forEach(function (m) {
        var it = state.gal.items.filter(function (i) { return i.name === m.name; })[0];
        byName[m.name] = byName[m.name] || {};
        byName[m.name].item = it; byName[m.name].n = m.n;
      });
    }
    return Object.keys(byName).map(function (name) {
      var x = byName[name], r = x.row || {};
      var n = x.n || (r["Image Number"] === "" ? null : r["Image Number"]);
      return { name: name, n: n === undefined ? null : n, tag: r.Tag || "", note: r.Note || "",
               saved: LC.iso(r["Saved At"]) || "", source: r.Source || "", link: r["Image Link"] || (x.item && x.item.webUrl) || "",
               item: x.item || null };
    }).sort(function (a, b) { return (b.n || 0) - (a.n || 0) || (a.name < b.name ? -1 : 1); });
  }

  function renderGallery(rec, entry, slot) {
    if (POPOUT) { showMsg(rec, "The Snapshots gallery shows in the pane (it signs in through Excel)."); return; }
    if (!state.inExcel) { showMsg(rec, "Snapshots reads this workbook's qChartImages table — open the pane in Excel."); return; }
    if (state.gal.rows === null) { showMsg(rec, "Loading snapshots…"); loadGalleryRows(); return; }
    if (state.gal.items === null && !state.gal.itemsError && !state.gal.itemsLoading) loadGalleryItems();
    var tradeId = state.lc.tradeId;
    var ids = {};
    (state.gal.rows || []).forEach(function (r) { ids[r["Trade Identifier"]] = true; });
    (state.gal.items || []).forEach(function (i) {
      var m = /^(.*?)(?: [A-Za-z]{1,12})?-(\d+)\.(png|jpe?g)$/i.exec(i.name);
      if (m) ids[m[1].replace(/_/g, "/")] = true;
    });
    var idList = Object.keys(ids).filter(Boolean).sort();
    if (!tradeId && idList.length) {
      // start on the most recently saved image's trade
      var latest = (state.gal.rows || []).slice().sort(function (a, b) { return String(LC.iso(b["Saved At"]) || "").localeCompare(String(LC.iso(a["Saved At"]) || "")); })[0];
      setTrade(latest ? latest["Trade Identifier"] : idList[0], "latest snapshot");
    }
    tradeId = state.lc.tradeId;
    var imgs = tradeId ? galleryImages(tradeId) : [];
    var cols = Math.max(1, Math.min(4, (slot.config && slot.config.columns) || 2));
    var key = JSON.stringify([tradeId, state.gal.version, state.gal.view && state.gal.view.name, cols, !!state.gal.itemsError]);
    if (rec.kind === "gallery" && rec.key === key) return;
    rec.wrap.classList.remove("has-msg");
    clearHolder(rec);
    rec.kind = "gallery"; rec.key = key; rec.el = null;

    var box = el("div", { className: "gal" });
    var head = el("div", { className: "lc-head" });
    var dlId = "galTrades";
    if (!document.getElementById(dlId)) document.body.appendChild(el("datalist", { id: dlId }));
    var dl = document.getElementById(dlId);
    dl.innerHTML = ""; idList.forEach(function (id) { dl.appendChild(el("option", { value: id })); });
    var pick = el("input", { type: "text", className: "lc-pick", spellcheck: false, value: tradeId || "",
      "aria-label": "Trade Identifier", title: "Type or pick a Trade Identifier — selecting a row with a Trade Identifier in Excel also switches it",
      on: { change: function () { if (setTrade(pick.value.trim(), "picked")) { state.gal.view = null; renderAll(); } } } });
    pick.setAttribute("list", dlId);
    head.appendChild(pick);
    head.appendChild(el("span", { className: "lc-sub", text: imgs.length ? imgs.length + (imgs.length === 1 ? " image" : " images") : "" }));
    box.appendChild(head);

    var notes = [];
    if (!state.gal.table) notes.push("qChartImages isn't in this workbook — add it for notes and dates (see Help).");
    if (state.gal.error) notes.push(state.gal.error);
    if (state.gal.itemsError === "no-auth") notes.push("Pictures need Excel's built-in sign-in (Excel for Windows 2409+); links still work.");
    else if (state.gal.itemsError) notes.push("Couldn't load pictures from OneDrive: " + state.gal.itemsError + " — save one snapshot in KPI to sign in, then ⟳.");
    if (notes.length) box.appendChild(el("div", { className: "lc-note", text: notes.join(" ") }));

    if (!tradeId) {
      box.appendChild(el("div", { className: "slot-msg", text: "No snapshots yet — save one from Trade lifecycle in KPI." }));
    } else if (!imgs.length) {
      box.appendChild(el("div", { className: "slot-msg", text: state.gal.itemsLoading ? "Loading pictures…" : "No snapshots for " + tradeId + "." }));
    } else if (state.gal.view && state.gal.view.tradeId === tradeId) {
      box.appendChild(galleryViewer(imgs, state.gal.view.name));
    } else {
      var grid = el("div", { className: "gal-grid", style: "grid-template-columns:repeat(" + cols + ",minmax(0,1fr))" });
      imgs.forEach(function (im) {
        var pic = im.item && im.item.thumb
          ? el("img", { src: im.item.thumb, alt: im.name, loading: "lazy" })
          : el("div", { className: "gal-noimg", text: state.gal.itemsLoading ? "…" : "no preview" });
        var open = el("button", { type: "button", className: "gal-tile", title: im.name,
          on: { click: function () { state.gal.view = { tradeId: tradeId, name: im.name }; renderAll(); } } }, [pic]);
        open.setAttribute("aria-label", "Enlarge " + im.name);
        var cap = el("div", { className: "gal-cap" }, [
          el("b", { text: "#" + (im.n || "?") + (im.tag ? " " + im.tag : "") }),
          document.createTextNode(im.saved ? " · " + LC.longDate(im.saved) : "")
        ]);
        var fig = el("figure", null, [open, cap]);
        if (im.note) fig.appendChild(el("div", { className: "gal-note", text: im.note, title: im.note }));
        grid.appendChild(fig);
      });
      box.appendChild(grid);
    }
    rec.holder.appendChild(box);
  }

  function galleryViewer(imgs, name) {
    var i = Math.max(0, imgs.map(function (x) { return x.name; }).indexOf(name));
    var im = imgs[i];
    var wrap = el("div", { className: "gal-view" });
    var nav = el("div", { className: "gal-nav" });
    var go = function (j) { state.gal.view = { tradeId: state.lc.tradeId, name: imgs[j].name }; renderAll(); };
    nav.appendChild(el("button", { type: "button", text: "← All", on: { click: function () { state.gal.view = null; renderAll(); } } }));
    var older = el("button", { type: "button", text: "‹ Older", on: { click: function () { go(i + 1); } } }); older.disabled = i >= imgs.length - 1;
    var newer = el("button", { type: "button", text: "Newer ›", on: { click: function () { go(i - 1); } } }); newer.disabled = i <= 0;
    nav.appendChild(older); nav.appendChild(newer);
    nav.appendChild(el("button", { type: "button", text: "Open ↗", title: "Open in the browser (OneDrive)",
      on: { click: function () { openExternal(im.link); } } }));
    wrap.appendChild(nav);
    var img = el("img", { className: "gal-big", alt: im.name, src: (im.item && (im.item.large || im.item.thumb)) || "" });
    wrap.appendChild(img);
    if (im.item && im.item.id) {
      // swap in the full-size picture once its (short-lived) download link arrives
      SN.fullSize(im.item.id).then(function (u) { if (u && img.isConnected) img.src = u; }).catch(function () { /* keep the large thumbnail */ });
    }
    wrap.appendChild(el("div", { className: "gal-cap" }, [
      el("b", { text: im.name }),
      document.createTextNode((im.saved ? " · saved " + LC.longDate(im.saved) : "") + (im.source ? " · " + im.source : ""))
    ]));
    if (im.note) wrap.appendChild(el("div", { className: "gal-note full", text: im.note }));
    return wrap;
  }

  // ---------------------------------------------------------------- snapshots (OneDrive Chart Images)
  var CAMERA_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ' +
    'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 7h4l2-3h6l2 3h4v13H3z"/><circle cx="12" cy="13" r="4"/></svg>';

  function snapshotControls(rec, slot) {
    var wrap = el("span", { className: "lc-snap" });
    var btn = el("button", { type: "button", className: "lc-snap-btn", title: "Save this chart as an image in OneDrive › " + state.settings.snapshotFolder });
    btn.innerHTML = CAMERA_SVG + "<span>Save snapshot</span>";
    var saved = el("span", { className: "lc-saved" });
    wrap.appendChild(btn); wrap.appendChild(saved);
    rec.snapSaved = saved;
    showSavedCount(saved, state.lc.tradeId);
    btn.addEventListener("click", function () { openSaveRow(rec, slot); });
    if (!SN.authSupported()) {
      btn.disabled = true;
      btn.title = "Saving needs Excel's built-in sign-in (Excel for Windows 2409+, or Excel on the web with the workbook in OneDrive).";
    } else if (!state.snap.saved[state.lc.tradeId]) {
      var id = state.lc.tradeId;
      SN.existing(id, state.settings.snapshotFolder).then(function (list) {
        state.snap.saved[id] = list;
        if (rec.snapSaved && state.lc.tradeId === id) showSavedCount(rec.snapSaved, id);
      }).catch(function () { /* not signed in yet, or folder missing: the count stays empty until a save */ });
    }
    return wrap;
  }
  function showSavedCount(span, id) {
    var list = state.snap.saved[id];
    span.innerHTML = "";
    if (!list || !list.length) return;
    var last = list[list.length - 1];
    span.appendChild(document.createTextNode(list.length + " saved · "));
    span.appendChild(el("a", { href: "#", text: "latest", title: last.name,
      on: { click: function (e) { e.preventDefault(); openExternal(last.webUrl); } } }));
  }
  function openSaveRow(rec, slot) {
    var box = rec.holder.querySelector(".lc");
    if (!box || box.querySelector(".lc-saverow")) return;
    var note = el("input", { type: "text", className: "lc-note-in", maxLength: 200,
      placeholder: "Note for this snapshot (optional), e.g. “2nd roll — up and out to 27C”", "aria-label": "Snapshot note" });
    var go = el("button", { type: "button", className: "primary", text: "Save" });
    var cancel = el("button", { type: "button", text: "Cancel" });
    var row = el("div", { className: "lc-saverow" }, [note, go, cancel]);
    box.insertBefore(row, box.children[1] || null);
    note.focus();
    var cancelled = false;
    cancel.addEventListener("click", function () {
      // Also works while saving: the row goes and the pane is free again. A save already past sign-in
      // still finishes in the background and reports itself in the status bar.
      if (state.snap.saving) { cancelled = true; state.snap.saving = false; setStatus("Save cancelled."); }
      row.remove();
    });
    note.addEventListener("keydown", function (e) { if (e.key === "Enter") go.click(); if (e.key === "Escape") cancel.click(); });
    go.addEventListener("click", function () {
      if (state.snap.saving) return;
      state.snap.saving = true;
      go.disabled = note.disabled = true;
      go.textContent = "Saving…";
      saveSnapshot(slot, note.value, function () { return cancelled; }).then(function () { row.remove(); }, function () {
        go.disabled = note.disabled = false; go.textContent = "Save";
      }).then(function () { if (!cancelled) state.snap.saving = false; });
    });
  }
  function saveSnapshot(slot, note, isCancelled) {
    isCancelled = isCancelled || function () { return false; };
    var model = lifecycleModel(slot);
    if (!model) return Promise.reject(new Error("no trade"));
    var savedAt = new Date();
    var label = "Saved " + savedAt.toLocaleString() + " · Ledger Charts " + VERSION;
    setStatus("Saving snapshot of " + model.id + "…");
    return SN.renderImage(model, { LedgerLifecycle: LC, LightweightCharts: window.LightweightCharts, theme: effectiveTheme(),
                                   note: String(note || "").trim(), savedLabel: label })
      .then(function (png) {
        return SN.save(model, png, { folder: state.settings.snapshotFolder, note: note, workbook: workbookName(),
                                     version: VERSION, savedAt: savedAt.toISOString() });
      })
      .then(function (r) {
        state.gal.items = null;          // the gallery picks the new image up on its next draw
        var list = (state.snap.saved[model.id] || []).concat([{ name: r.name, webUrl: r.webUrl }]);
        state.snap.saved[model.id] = list;
        Object.keys(state.slotEls).forEach(function (id) { var x = state.slotEls[id]; if (x.snapSaved) showSavedCount(x.snapSaved, model.id); });
        setStatus("Saved " + r.name + " to " + state.settings.snapshotFolder + (r.captionError ? " (caption file failed: " + r.captionError + ")" : "") + ".",
                  !!r.captionError);
        return r;
      })
      .catch(function (e) {
        if (!isCancelled()) setStatus("Snapshot not saved: " + SN.describe(e) + " — ⚙ › OneDrive sign-in › Test sign-in shows details.", true);
        throw e;
      });
  }
  function workbookName() {
    try { var u = Office.context.document.url || ""; return decodeURIComponent(u.split(/[\\/]/).pop()); } catch (e) { return ""; }
  }

  /** The model sent to the pop-out: thinned if very long so the message stays small. */
  function popoutModel() {
    if (!state.lc.index || !state.lc.index.kpi || !state.lc.tradeId) return null;
    var m = LC.buildModel(state.lc.index, state.lc.tradeId, { contextDays: 14 });
    if (!m) return null;
    var thin = function (arr, max) {
      if (arr.length <= max) return arr;
      var step = Math.ceil(arr.length / max), out = [];
      for (var i = 0; i < arr.length; i += step) out.push(arr[i]);
      if (out[out.length - 1] !== arr[arr.length - 1]) out.push(arr[arr.length - 1]);
      return out;
    };
    m.bars = thin(m.bars, 260); m.pnl = thin(m.pnl, 260); m.risk = thin(m.risk, 260);
    return m;
  }

  function updateOpenButton() {
    $("openTvBtn").disabled = !state.focus;
    $("openTvBtn").title = state.focus ? "Open " + state.focus.full + " on tradingview.com" : "";
    var inp = $("focusInput");
    if (document.activeElement !== inp) inp.value = state.focus ? state.focus.display : "";
  }

  // ================================================================ focus symbol
  function layoutUsesFocus() {
    return activeLayout().slots.some(function (s) { var e = W.get(s.widget); return e && W.isLinked(e, s) && (e.bind === "symbol" || e.bind === "news"); });
  }

  function setFocus(r, label, warn) {
    var changed = !state.focus || state.focus.tv !== r.tv;
    state.focus = r;
    state.focusLabel = label;
    if (changed) renderAll(); else updateOpenButton();
    var detail = r.display + (r.tv !== r.display ? " → " + r.tv : "") + " · " + label + (r.note ? " · " + r.note : "");
    setStatus((state.settings.pinned ? "Pinned · " : "") + detail, warn || /unmapped/.test(r.note));
  }

  function opts(strict) {
    return { overrides: state.overrides, aliases: state.aliases, exchanges: state.exchanges, strict: !!strict };
  }

  /** Stocks in the list / focus with no known exchange (strict widgets can't show them). */
  function missingExchanges() {
    var seen = {}, out = [];
    state.list.concat(state.focus ? [state.focus] : []).forEach(function (r) {
      if (r.kind === "equity" && !r.q && !seen[r.display]) { seen[r.display] = true; out.push(r.display); }
    });
    return out.sort();
  }

  // ================================================================ workbook reads
  function loadSymbolMaps() {
    if (!state.inExcel) return Promise.resolve();
    return Excel.run(function (context) {
      var names = MAP_TABLES.concat(ALIAS_TABLES);
      var tables = names.map(function (n) {
        var t = context.workbook.tables.getItemOrNullObject(n);
        t.load("isNullObject");
        return t;
      });
      return context.sync().then(function () {
        var pick = function (list) {
          for (var i = 0; i < list.length; i++) {
            var t = tables[names.indexOf(list[i])];
            if (!t.isNullObject) { var rg = t.getRange(); rg.load("values"); return { name: list[i], range: rg }; }
          }
          return null;
        };
        var map = pick(MAP_TABLES), alias = pick(ALIAS_TABLES);
        return context.sync().then(function () {
          state.mapTable = map ? map.name : "";
          state.aliasTable = alias ? alias.name : "";
          state.overrides = map ? S.mapFromTable(map.range.values, "Symbol", "TV Symbol") : new Map();
          state.exchanges = map ? S.mapFromTable(map.range.values, "Symbol", "Exchange") : new Map();
          state.aliases = alias ? S.mapFromTable(alias.range.values, "Old Symbol", "New Symbol") : new Map();
        });
      });
    }).catch(function (e) { setStatus("Could not read symbol map tables: " + errText(e), true); });
  }

  function parseSources(text) {
    return String(text || "").split(/[,;\n]+/).map(function (s) { return s.trim(); }).filter(Boolean)
      .map(function (s) {
        var m = /^([^\[\]]+?)\s*(?:\[([^\]]+)\])?$/.exec(s);
        return m ? { table: m[1].trim(), column: (m[2] || "Symbol").trim() } : null;
      }).filter(Boolean);
  }
  function fmtSource(s) { return s.column === "Symbol" ? s.table : s.table + "[" + s.column + "]"; }

  function readPositionGroups() {
    var sources = parseSources(state.settings.sources);
    return Excel.run(function (context) {
      var cols = sources.map(function (src) {
        var c = context.workbook.tables.getItemOrNullObject(src.table).columns.getItemOrNullObject(src.column);
        c.load("isNullObject");
        return { src: src, col: c };
      });
      return context.sync().then(function () {
        var bodies = cols.map(function (x) {
          if (x.col.isNullObject) return null;
          var b = x.col.getDataBodyRange();
          b.load("values");
          return b;
        });
        return context.sync().then(function () {
          var groups = [], found = [], missing = [];
          cols.forEach(function (x, i) {
            if (!bodies[i]) { missing.push(fmtSource(x.src)); return; }
            found.push(fmtSource(x.src));
            groups.push({ name: SOURCE_LABELS[x.src.table.toLowerCase()] || x.src.table,
                          values: bodies[i].values.map(function (row) { return row[0]; }) });
          });
          return { groups: groups, found: found, missing: missing };
        });
      });
    });
  }

  /** Resolve groups, de-duplicate across groups, sort, cap the total. */
  function finishGroups(rawGroups) {
    var seen = {}, total = 0, kept = 0, max = state.settings.maxSymbols;
    var groups = rawGroups.map(function (g) {
      var items = S.resolveMany(g.values, opts(false)).filter(function (r) {
        if (seen[r.tv]) return false;
        seen[r.tv] = true;
        return true;
      });
      if (g.sort) items.sort(function (a, b) { return a.display.localeCompare(b.display); });
      total += items.length;
      var room = Math.max(0, max - kept);
      items = items.slice(0, room);
      kept += items.length;
      return { name: g.name, items: items };
    });
    return { groups: groups, total: total, kept: kept };
  }

  function refreshList() {
    var useWatchlist = state.settings.listSource === "watchlist" || !state.inExcel;
    var p;
    if (useWatchlist) {
      p = Promise.resolve({ groups: [{ name: "Watchlist", values: S.parseWatchlist(state.settings.watchlist) }], found: ["watchlist"], missing: [] });
    } else {
      p = readPositionGroups().then(function (res) {
        res.groups.forEach(function (g) { g.sort = true; });
        return res;
      });
    }
    return p.then(function (res) {
      var fin = finishGroups(res.groups);
      state.groups = fin.groups.filter(function (g) { return g.items.length; });
      state.list = [];
      state.groups.forEach(function (g) { state.list = state.list.concat(g.items); });
      state.listSig = JSON.stringify(state.groups.map(function (g) { return [g.name, g.items.map(function (r) { return r.tv + "/" + r.q; })]; }));
      var note = (useWatchlist ? "Watchlist" : "Positions") + " · " + fin.kept + " symbol" + (fin.kept === 1 ? "" : "s");
      if (fin.total > fin.kept) note += " (first " + fin.kept + " of " + fin.total + ")";
      if (res.missing.length) note += " · not in this workbook: " + res.missing.join(", ");
      if (!state.inExcel && state.settings.listSource === "positions") note += " · positions need Excel";
      state.listNote = note;
    }).catch(function (e) {
      state.listNote = "Could not read positions: " + errText(e);
    });
  }

  function readSelection() {
    return Excel.run(function (context) {
      var sel = context.workbook.getSelectedRange();
      sel.load("rowIndex,values");
      var tables = state.canReadTables ? sel.getTables(false) : null;
      if (tables) tables.load("items/name");
      return context.sync().then(function () {
        var cellValue = sel.values && sel.values[0] ? sel.values[0][0] : "";
        // A Trade Identifier typed in a plain cell or a PivotTable row label still selects the trade.
        var fallback = { raw: cellValue, strict: true, label: "selected cell", tradeId: String(cellValue || "").trim() };
        if (!tables || !tables.items.length) return fallback;
        var t = tables.items[0];
        var header = t.getHeaderRowRange();
        header.load("values");
        var body = t.getDataBodyRange();
        body.load("rowIndex,rowCount");
        return context.sync().then(function () {
          var names = header.values[0].map(function (h) { return String(h).trim().toLowerCase(); });
          var rowOff = sel.rowIndex - body.rowIndex;
          if (rowOff < 0 || rowOff >= body.rowCount) return fallback;
          var colIdx = -1, colName = "";
          for (var i = 0; i < SYMBOL_HEADERS.length && colIdx < 0; i++) {
            colIdx = names.indexOf(SYMBOL_HEADERS[i]);
            if (colIdx >= 0) colName = header.values[0][colIdx];
          }
          var tradeIdx = names.indexOf("trade identifier");
          if (colIdx < 0 && tradeIdx < 0) return fallback;
          var cell = colIdx >= 0 ? body.getCell(rowOff, colIdx) : null;
          var tcell = tradeIdx >= 0 ? body.getCell(rowOff, tradeIdx) : null;
          if (cell) cell.load("values");
          if (tcell) tcell.load("values");
          return context.sync().then(function () {
            var tid = tcell ? String(tcell.values[0][0] || "").trim() : "";
            if (!cell) return { raw: cellValue, strict: true, label: "selected cell", tradeId: tid, tradeLabel: t.name };
            return { raw: cell.values[0][0], strict: false, label: t.name + " › " + colName, tradeId: tid, tradeLabel: t.name };
          });
        });
      });
    });
  }

  function syncSelection(force) {
    if (!state.inExcel) return Promise.resolve();
    if (state.settings.pinned && !force) return Promise.resolve();
    var seq = ++state.selectionSeq;
    return readSelection().then(function (sel) {
      if (seq !== state.selectionSeq) return;                // a newer selection already won
      // Trade lifecycle follows a selected Trade Identifier (only one that is really a trade).
      if (sel && sel.tradeId && lifecycleFollows() && state.lc.index && state.lc.index.kpi &&
          (state.lc.index.chains.has(sel.tradeId) || state.lc.index.ledger.has(sel.tradeId)) &&
          LC.buildModel(state.lc.index, sel.tradeId, {})) {
        if (setTrade(sel.tradeId, "selected in " + (sel.tradeLabel || "Excel"))) renderAll();
      } else if (sel && sel.tradeId && galleryFollows() &&
                 // a Trade Identifier column (any table) always counts; a plain cell only if it's a known trade
                 (sel.tradeLabel || knownTrade(sel.tradeId))) {
        if (setTrade(sel.tradeId, "selected in " + (sel.tradeLabel || "Excel"))) { state.gal.view = null; renderAll(); }
      }
      var r = sel ? S.resolve(sel.raw, opts(sel.strict)) : null;
      if (!r) {
        if (!state.focus) setStatus("Select a row in a ledger table (or a ticker cell) — " + state.listNote);
        else setStatus("No symbol in this selection — still showing " + state.focus.display + ".");
        return;
      }
      setFocus(r, sel.label);
      maybeSafetyCheck();
    }).catch(function (e) {
      if (seq === state.selectionSeq) setStatus("Could not read the selection: " + errText(e), true);
    });
  }

  function onSelectionChanged() {
    if (state.settings.pinned) return Promise.resolve();
    clearTimeout(state.selectionTimer);
    state.selectionTimer = setTimeout(function () { syncSelection(false); }, 250);   // debounce arrow-key travel
    return Promise.resolve();
  }

  // ================================================================ keep in step with the workbook
  /** Re-resolve the focus with the current maps (e.g. after an Exchange was added). */
  function reResolveFocus() {
    if (!state.focus) return;
    var again = S.resolve(state.focus.input, opts(false));
    if (again) state.focus = again;
  }

  /**
   * Reload maps + list from the workbook. Re-renders only if something actually changed,
   * so the safety check never makes widgets flicker.
   */
  function reloadFromWorkbook(reason) {
    if (!state.inExcel) return Promise.resolve();
    state.lastCheck = Date.now();
    var before = state.listSig + "|" + (state.focus ? state.focus.tv + "/" + state.focus.q : "");
    return loadSymbolMaps().then(refreshList).then(function () {
      reResolveFocus();
      var after = state.listSig + "|" + (state.focus ? state.focus.tv + "/" + state.focus.q : "");
      if (after === before) return;
      renderAll();
      setStatus("Updated from the workbook (" + reason + ") · " + state.listNote);
    });
  }

  function onTableChanged() {
    clearTimeout(state.reloadTimer);
    state.reloadTimer = setTimeout(function () { reloadFromWorkbook("table changed"); }, RELOAD_DEBOUNCE_MS);
    return Promise.resolve();
  }

  /** Safety net for changes that raise no event (e.g. a table that was missing when the pane opened). */
  function maybeSafetyCheck() {
    if (!state.inExcel || Date.now() - state.lastCheck < SAFETY_CHECK_MS) return;
    reloadFromWorkbook("periodic check");
  }

  /** (Re)register change events on the position tables and the map/alias tables. */
  function watchTables() {
    if (!state.inExcel || !Office.context.requirements.isSetSupported("ExcelApi", "1.7")) return Promise.resolve();
    var old = state.tableHandlers;
    state.tableHandlers = [];
    var removeOld = old.length
      ? Promise.all(old.map(function (h) {
          return Excel.run(h.context, function (ctx) { h.remove(); return ctx.sync(); }).catch(function () { /* already gone */ });
        }))
      : Promise.resolve();
    return removeOld.then(function () {
      var names = parseSources(state.settings.sources).map(function (x) { return x.table; });
      [state.mapTable, state.aliasTable].forEach(function (n) { if (n) names.push(n); });
      names = names.filter(function (n, i) { return names.indexOf(n) === i; });
      return Excel.run(function (context) {
        var ts = names.map(function (n) { var t = context.workbook.tables.getItemOrNullObject(n); t.load("isNullObject"); return t; });
        return context.sync().then(function () {
          ts.forEach(function (t) { if (!t.isNullObject) state.tableHandlers.push(t.onChanged.add(onTableChanged)); });
          return context.sync();
        });
      });
    }).catch(function (e) { setStatus("Could not watch tables for changes: " + errText(e), true); });
  }

  // ================================================================ pop-out window
  function scheduleBroadcast() {
    if (POPOUT || !state.dialog) return;
    clearTimeout(state.broadcastTimer);
    state.broadcastTimer = setTimeout(broadcast, 80);
  }

  function broadcast() {
    if (!state.dialog) return;
    var payload = { type: "state", focus: state.focus, focusLabel: state.focusLabel, list: state.list,
                    groups: state.groups, theme: effectiveTheme(), layouts: state.layouts, note: state.listNote,
                    lifecycle: popoutModel() };
    try { state.dialog.messageChild(JSON.stringify(payload)); } catch (e) { /* window closing */ }
  }

  function openPopout() {
    if (state.dialog) { setStatus("The pop-out is already open — close it to open another."); return; }
    var url = window.location.href.split(/[?#]/)[0] + "?popout=1";
    Office.context.ui.displayDialogAsync(url, { height: 70, width: 55, displayInIframe: false, promptBeforeOpen: false }, function (res) {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        setStatus("Could not open the pop-out: " + (res.error && res.error.message), true);
        return;
      }
      var dlg = res.value;
      state.dialog = dlg;
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, onPopoutMessage);
      dlg.addEventHandler(Office.EventType.DialogEventReceived, function () {
        state.dialog = null;                      // closed by the user (or the pane is going away)
        setStatus("Pop-out closed.");
      });
      setStatus("Pop-out opened — it follows the same symbol and list.");
    });
  }

  function onPopoutMessage(arg) {
    var m;
    try { m = JSON.parse(arg.message); } catch (e) { return; }
    if (m.type === "ready") broadcast();
    else if (m.type === "lifecycle") {          // the pop-out shows Trade lifecycle: make sure the data is loaded
      if (state.lc.index) broadcast(); else loadLifecycleData().then(broadcast);
    }
    else if (m.type === "open") openExternal(m.url);
    else if (m.type === "focus") {
      var r = S.resolve(m.symbol, opts(false));
      if (!r) return;
      if (m.pin) { state.settings.pinned = true; saveSettings(); updatePin(); }
      setFocus(r, m.label || "pop-out");
    }
  }

  // pop-out side --------------------------------------------------
  function sendToPane(obj) {
    try { Office.context.ui.messageParent(JSON.stringify(obj)); } catch (e) { setStatus("Lost contact with the pane.", true); }
  }

  function onPaneMessage(arg) {
    var m;
    try { m = JSON.parse(arg.message); } catch (e) { return; }
    if (m.type !== "state") return;
    state.focus = m.focus; state.focusLabel = m.focusLabel || "";
    state.list = m.list || []; state.groups = m.groups || [];
    state.themeOverride = m.theme === "dark" ? "dark" : "light";
    state.lc.model = m.lifecycle || null;
    try { var l = W.sanitizeLayouts(m.layouts || []); if (l.length) state.layouts = l; } catch (e) { /* keep current */ }
    renderLayoutSelect();
    renderAll();
    setStatus("Pop-out · " + (state.focus ? state.focus.display + " · " + state.focusLabel : "no symbol") + " · " + (m.note || ""));
  }

  // ================================================================ clicks inside widgets
  function openExternal(url) {
    if (!url) return;
    try {
      if (window.Office && Office.context && Office.context.ui && Office.context.ui.openBrowserWindow) {
        Office.context.ui.openBrowserWindow(url);
        return;
      }
    } catch (e) { /* fall through */ }
    window.open(url, "_blank", "noopener");
  }

  function onWidgetLink(e) {
    // Never let a widget navigate the task pane itself away from the add-in.
    e.preventDefault();
    var d = e.detail || {};
    var sym = d.context && d.context.symbol;
    if (POPOUT) {   // the pane owns the focus: ask it, and let it open links in the browser
      if (sym) sendToPane({ type: "focus", symbol: sym, label: "clicked in pop-out " + String((d.context && d.context.widget) || "widget").replace(/^tv-/, "") });
      else sendToPane({ type: "open", url: d.href });
      return;
    }
    var r = sym ? S.resolve(sym, opts(false)) : null;
    if (r && layoutUsesFocus()) {
      setFocus(r, "clicked in " + String((d.context && d.context.widget) || "widget").replace(/^tv-/, ""));
    } else {
      openExternal(d.href);
    }
  }

  // ================================================================ full refresh
  function refreshEverything() {
    return refreshList().then(function () {
      renderAll();
      if (state.inExcel && !state.settings.pinned) return syncSelection(true);
      if (!state.focus) {
        if (state.list.length) state.focus = state.list[0];
        renderAll();
      }
      setStatus(state.listNote + (state.focus ? " · focus " + state.focus.display : ""));
    });
  }

  // ================================================================ layout editor
  var HEIGHTS = [["fill", "Fill"], ["auto", "Auto"], [160, "160"], [220, "220"], [300, "300"], [380, "380"], [480, "480"], [600, "600"], [800, "800"]];

  function el(tag, props, children) {
    var e = document.createElement(tag);
    if (props) Object.keys(props).forEach(function (k) {
      if (k === "text") e.textContent = props[k];
      else if (k === "on") Object.keys(props.on).forEach(function (ev) { e.addEventListener(ev, props.on[ev]); });
      else if (k in e && k !== "list") e[k] = props[k];
      else e.setAttribute(k, props[k]);
    });
    (children || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }

  function changed() {   // any layout edit
    saveLayouts();
    renderAll();
    renderEditor();
  }

  function renderLayoutSelect() {
    var sel = $("layoutSel");
    sel.innerHTML = "";
    state.layouts.forEach(function (l) { sel.appendChild(el("option", { value: l.id, text: l.name })); });
    sel.value = activeLayout().id;
  }

  function renderEditor() {
    if ($("editor").hidden) return;
    var layout = activeLayout();
    $("layoutName").value = layout.name;
    $("delLayoutBtn").disabled = state.layouts.length < 2;
    var list = $("slotList");
    list.innerHTML = "";
    layout.slots.forEach(function (slot, i) {
      var entry = W.get(slot.widget);
      var hSel = el("select", { title: "Height", on: { change: function () {
        var v = hSel.value; slot.height = (v === "fill" || v === "auto") ? v : parseInt(v, 10); changed(); } } });
      HEIGHTS.forEach(function (o) { hSel.appendChild(el("option", { value: String(o[0]), text: o[1] })); });
      var hv = String(slot.height);
      if (!Array.prototype.some.call(hSel.options, function (o) { return o.value === hv; })) hSel.appendChild(el("option", { value: hv, text: hv }));
      hSel.value = hv;

      var link = null;
      if (entry.bind !== "none") {
        var cb = el("input", { type: "checkbox", checked: slot.link !== false, on: { change: function () { slot.link = cb.checked; changed(); } } });
        var what = W.linkLabel(entry);
        link = el("label", { className: "check",
          title: "On: this widget follows the " + what + ". Off: it keeps its own symbol(s) (set in ⚙, or TradingView's default)." },
          [cb, document.createTextNode("Follow " + what)]);
      }
      var open = state.editorOpenSlot === slot.id;
      var head = el("div", { className: "slot-head" }, [
        el("span", { className: "name", text: entry.name }),
        hSel, link,
        el("button", { type: "button", className: "icon", title: "Widget settings", text: "⚙", "aria-expanded": String(open),
          on: { click: function () { state.editorOpenSlot = open ? null : slot.id; renderEditor(); } } }),
        el("button", { type: "button", className: "icon", title: "Move up", text: "↑", disabled: i === 0,
          on: { click: function () { move(layout.slots, i, -1); changed(); } } }),
        el("button", { type: "button", className: "icon", title: "Move down", text: "↓", disabled: i === layout.slots.length - 1,
          on: { click: function () { move(layout.slots, i, 1); changed(); } } }),
        el("button", { type: "button", className: "icon", title: "Remove", text: "✕",
          on: { click: function () { layout.slots.splice(i, 1); changed(); } } })
      ]);
      var li = el("li", null, [head]);
      if (open) li.appendChild(entry.kind === "wc" ? wcSettings(entry, slot)
                             : entry.id === "trade-snapshots" ? gallerySettings(entry, slot)
                             : entry.kind === "native" ? lifecycleSettings(entry, slot) : legacySettings(entry, slot));
      list.appendChild(li);
    });
  }

  function move(arr, i, d) { var j = i + d; if (j < 0 || j >= arr.length) return; var t = arr[i]; arr[i] = arr[j]; arr[j] = t; }

  function boundAttrs(entry, slot) {
    if (!W.isLinked(entry, slot)) return [];
    return { symbol: ["symbol"], news: ["symbol"], symbols: ["symbols"], sectors: ["symbol-sectors", "mode"] }[entry.bind] || [];
  }

  function wcSettings(entry, slot) {
    var box = el("div");
    slot.attrs = slot.attrs || {};
    if (entry.presets) {
      var ps = el("select", { on: { change: function () {
        var p = entry.presets[ps.value]; if (!p) return;
        Object.keys(p).forEach(function (k) { slot.attrs[k] = p[k]; });
        changed(); } } });
      ps.appendChild(el("option", { value: "", text: "Apply a preset…" }));
      Object.keys(entry.presets).forEach(function (n) { ps.appendChild(el("option", { value: n, text: n })); });
      box.appendChild(ps);
    }
    var grid = el("div", { className: "attr-grid" });
    var bound = boundAttrs(entry, slot);
    var eff = W.buildAttributes(entry, slot, { focus: null, list: [], groups: [], theme: "auto" }).attrs;
    entry.attrs.concat(["transparent", "symbol-url"]).forEach(function (name) {
      grid.appendChild(el("span", { className: "k", text: name }));
      if (bound.indexOf(name) >= 0) { grid.appendChild(el("span", { className: "bound", text: "from ledger" })); return; }
      if (W.isBooleanAttr(name)) {
        var cb = el("input", { type: "checkbox", checked: name in eff, on: { change: function () {
          slot.attrs[name] = cb.checked ? "" : null; changed(); } } });
        grid.appendChild(cb);
        return;
      }
      var listId = "dl-" + name;
      if (W.SUGGEST[name] && !document.getElementById(listId)) {
        var dl = el("datalist", { id: listId });
        W.SUGGEST[name].forEach(function (v) { dl.appendChild(el("option", { value: v })); });
        document.body.appendChild(dl);
      }
      var inp = el("input", { type: "text", spellcheck: false, value: name in slot.attrs && slot.attrs[name] !== null ? slot.attrs[name] : "",
        placeholder: name in entry.defaults ? entry.defaults[name] : "",
        on: { change: function () {
          var v = inp.value.trim();
          if (v === "") delete slot.attrs[name]; else slot.attrs[name] = v;
          changed(); } } });
      if (W.SUGGEST[name]) inp.setAttribute("list", listId);
      grid.appendChild(inp);
    });
    box.appendChild(grid);
    box.appendChild(el("p", { className: "hint" }, [document.createTextNode("Blank = TradingView default. "),
      el("a", { href: entry.doc, target: "_blank", rel: "noopener", text: "Design it in TradingView's constructor" }),
      document.createTextNode(", then use “Import embed code”.")]));
    return box;
  }

  function gallerySettings(entry, slot) {
    slot.config = slot.config || {};
    var box = el("div", { className: "attr-grid" });
    var cols = el("select", { on: { change: function () { slot.config.columns = parseInt(cols.value, 10); changed(); } } });
    [1, 2, 3, 4].forEach(function (n) { cols.appendChild(el("option", { value: String(n), text: n + (n === 1 ? " column" : " columns") })); });
    cols.value = String(slot.config.columns || entry.defaults.columns);
    box.appendChild(el("span", { className: "k", text: "Thumbnails per row" })); box.appendChild(cols);
    return el("div", null, [box, el("p", { className: "hint",
      text: "Pictures come from OneDrive (signed in through Excel); notes and dates from this workbook's qChartImages table. Works in FT and KPI. Follow on: selecting a row with a Trade Identifier switches the trade." })]);
  }

  function lifecycleSettings(entry, slot) {
    slot.config = slot.config || {};
    var box = el("div", { className: "attr-grid" });
    var days = el("select", { on: { change: function () { slot.config.contextDays = parseInt(days.value, 10); changed(); } } });
    [7, 14, 30, 60, 90].forEach(function (d) { days.appendChild(el("option", { value: String(d), text: d + " days" })); });
    days.value = String(slot.config.contextDays || entry.defaults.contextDays);
    var acts = el("input", { type: "checkbox", checked: slot.config.showActions !== false,
      on: { change: function () { slot.config.showActions = acts.checked; changed(); } } });
    box.appendChild(el("span", { className: "k", text: "Context before / after" })); box.appendChild(days);
    box.appendChild(el("span", { className: "k", text: "Ledger action list" })); box.appendChild(acts);
    var wrap = el("div", null, [box, el("p", { className: "hint",
      text: "Drawn from KPI's own tables (vwTradeChains, vwLedger, vwPositionPairs, vwTradeChainSnapshots, vwOptionRiskSnapshots, factWiseDailyHistory). Follow on: selecting a row with a Trade Identifier switches the trade." })]);
    return wrap;
  }

  function legacySettings(entry, slot) {
    var box = el("div");
    var ta = el("textarea", { rows: 5, spellcheck: false, value: JSON.stringify(slot.config || {}, null, 1) });
    var msg = el("div", { className: "err" });
    var btn = el("button", { type: "button", text: "Apply JSON", on: { click: function () {
      try { var v = JSON.parse(ta.value || "{}"); if (typeof v !== "object" || Array.isArray(v)) throw new Error("Expected an object."); slot.config = v; changed(); }
      catch (e) { msg.textContent = errText(e); } } } });
    box.appendChild(el("p", { className: "hint", text: entry.name + " is an iframe widget: extra settings are JSON. symbol / symbols / theme / size come from the pane." }));
    box.appendChild(ta); box.appendChild(btn); box.appendChild(msg);
    return box;
  }

  function fillAddWidgetSelect() {
    var sel = $("addWidgetSel");
    sel.innerHTML = "";
    W.categories().forEach(function (c) {
      var g = el("optgroup", { label: c.name });
      c.widgets.forEach(function (w) { g.appendChild(el("option", { value: w.id, text: w.name + (w.kind === "legacy" ? " (iframe)" : w.id === "trade-lifecycle" ? " (KPI)" : "") })); });
      sel.appendChild(g);
    });
  }

  function newLayoutId() { var i = 1; while (state.layouts.some(function (l) { return l.id === "l" + i; })) i++; return "l" + i; }

  // ================================================================ UI wiring
  function bindUi() {
    renderLayoutSelect();
    fillAddWidgetSelect();

    $("layoutSel").addEventListener("change", function () {
      if (POPOUT) {
        state.popoutLayout = $("layoutSel").value;
        writeJson(POPOUT_KEY, { layout: state.popoutLayout });
        renderAll();
        return;
      }
      state.settings.activeLayout = $("layoutSel").value;
      saveSettings();
      state.editorOpenSlot = null;
      renderAll();
      renderEditor();
    });

    $("focusInput").addEventListener("keydown", function (e) {
      if (e.key !== "Enter") return;
      if (POPOUT) { sendToPane({ type: "focus", symbol: $("focusInput").value, label: "typed in pop-out", pin: true }); $("focusInput").blur(); return; }
      var r = S.resolve($("focusInput").value, opts(false));
      if (!r) { setStatus("“" + $("focusInput").value + "” is not a symbol.", true); return; }
      state.settings.pinned = true;
      saveSettings();
      updatePin();
      setFocus(r, "typed");
      $("focusInput").blur();
    });

    $("pinBtn").addEventListener("click", function () {
      state.settings.pinned = !state.settings.pinned;
      saveSettings();
      updatePin();
      if (!state.settings.pinned) syncSelection(true);
      else if (state.focus) setStatus("Pinned · " + state.focus.display);
    });

    $("refreshBtn").addEventListener("click", function () {
      setStatus("Reloading…");
      var lcWasLoaded = !!state.lc.index || !!state.lc.error;
      state.lc.error = "";
      loadSymbolMaps().then(refreshEverything).then(function () {
        state.gal.items = null; state.gal.itemsError = "";
        if (state.gal.rows !== null) loadGalleryRows("reload");
        if (lcWasLoaded || layoutHasLifecycle()) return loadLifecycleData("reload");
      });
    });

    $("openTvBtn").addEventListener("click", function () {
      if (!state.focus) return;
      if (POPOUT) sendToPane({ type: "open", url: S.tradingViewUrl(state.focus) });
      else openExternal(S.tradingViewUrl(state.focus));
    });
    $("popBtn").addEventListener("click", openPopout);
    $("helpBtn").addEventListener("click", function () {
      openExternal(window.location.href.split(/[?#]/)[0].replace(/[^/]*$/, "") + "README.html");
    });

    $("editBtn").addEventListener("click", function () { togglePanel("editor"); });
    $("settingsBtn").addEventListener("click", function () { togglePanel("settings"); });

    // editor
    $("layoutName").addEventListener("change", function () {
      var v = $("layoutName").value.trim();
      if (v) { activeLayout().name = v.slice(0, 40); saveLayouts(); renderLayoutSelect(); }
    });
    $("newLayoutBtn").addEventListener("click", function () {
      var l = { id: newLayoutId(), name: "New layout", slots: [] };
      state.layouts.push(l);
      state.settings.activeLayout = l.id;
      saveSettings(); saveLayouts(); renderLayoutSelect(); renderAll(); renderEditor();
    });
    $("dupLayoutBtn").addEventListener("click", function () {
      var src = activeLayout();
      var copy = JSON.parse(JSON.stringify(src));
      copy.id = newLayoutId();
      copy.name = (src.name + " copy").slice(0, 40);
      copy.slots.forEach(function (s) { s.id = W.newSlot(s.widget).id; });
      state.layouts.push(copy);
      state.settings.activeLayout = copy.id;
      saveSettings(); saveLayouts(); renderLayoutSelect(); renderAll(); renderEditor();
    });
    $("delLayoutBtn").addEventListener("click", function () {
      if (state.layouts.length < 2) return;
      var id = activeLayout().id;
      state.layouts = state.layouts.filter(function (l) { return l.id !== id; });
      state.settings.activeLayout = state.layouts[0].id;
      saveSettings(); saveLayouts(); renderLayoutSelect(); renderAll(); renderEditor();
    });
    $("addWidgetBtn").addEventListener("click", function () {
      var slot = W.newSlot($("addWidgetSel").value);
      activeLayout().slots.push(slot);
      state.editorOpenSlot = slot.id;
      changed();
    });
    $("embedBtn").addEventListener("click", function () {
      try {
        var p = W.parseEmbedCode($("embedInput").value);
        var slot = W.newSlot(p.widget);
        if (p.attrs) {
          slot.attrs = p.attrs;
          var entry = W.get(p.widget);
          // A snippet with its own symbol(s) stays fixed to them; otherwise feed it from the ledger.
          if (entry.bind !== "none" && (p.attrs.symbol || p.attrs.symbols || p.attrs["symbol-sectors"])) slot.link = false;
        } else slot.config = p.config;
        if (p.config && (p.config.symbol || p.config.symbols)) slot.link = false;
        activeLayout().slots.push(slot);
        $("embedInput").value = "";
        state.editorOpenSlot = slot.id;
        changed();
        setStatus("Imported " + W.get(p.widget).name + (slot.link === false ? " (keeps its own symbols — tick Linked to follow the ledger)" : "") + ".");
      } catch (e) { setStatus(errText(e), true); }
    });

    // settings
    var s = state.settings;
    $("setTheme").value = s.theme;
    $("setListSource").value = s.listSource;
    $("setMax").value = s.maxSymbols;
    $("setSources").value = s.sources;
    $("setWatchlist").value = s.watchlist;
    $("setSnapFolder").value = s.snapshotFolder;
    function bindSetting(id, key, transform, needsList) {
      $(id).addEventListener("change", function () {
        state.settings[key] = transform ? transform($(id).value) : $(id).value;
        saveSettings();
        if (needsList) refreshList().then(function () { renderAll(); setStatus(state.listNote); });
        else renderAll();
      });
    }
    bindSetting("setTheme", "theme");
    bindSetting("setListSource", "listSource", null, true);
    bindSetting("setMax", "maxSymbols", function (v) { var n = clampInt(v, 1, 60, DEFAULTS.maxSymbols); $("setMax").value = n; return n; }, true);
    bindSetting("setSources", "sources", null, true);
    $("setSources").addEventListener("change", function () { watchTables(); });
    bindSetting("setWatchlist", "watchlist", null, true);
    $("authTestBtn").addEventListener("click", function () {
      var out = $("authTestOut");
      out.hidden = false; out.value = "Testing Excel's sign-in…";
      $("authTestBtn").disabled = true;
      SN.diagnose().then(function (t) { out.value = t; }, function (e) { out.value = "Test failed: " + SN.describe(e); })
        .then(function () { $("authTestBtn").disabled = false; out.select(); });
    });
    bindSetting("setSnapFolder", "snapshotFolder", function (v) {
      var f = SN ? SN.normalizeFolder(v) : v; $("setSnapFolder").value = f; state.snap.saved = {}; return f;
    });

    $("missingExBtn").addEventListener("click", function () {
      var m = missingExchanges();
      $("missingExOut").hidden = false;
      $("missingExOut").value = m.length
        ? "Symbol\tExchange\n" + m.map(function (x) { return x + "\t"; }).join("\n")
        : "Every stock in the list and focus already has an exchange.";
      $("missingExOut").select();
      setStatus(m.length ? m.length + " stock" + (m.length === 1 ? "" : "s") + " need an exchange — paste these rows into tableTVSymbolMap and fill the Exchange column."
                         : "No missing exchanges.");
    });

    $("exportLayoutsBtn").addEventListener("click", function () {
      $("layoutsJson").value = JSON.stringify(state.layouts);
      $("layoutsJson").select();
    });
    $("importLayoutsBtn").addEventListener("click", function () {
      try {
        var l = W.sanitizeLayouts(JSON.parse($("layoutsJson").value));
        if (!l.length) throw new Error("No layouts found.");
        state.layouts = l;
        state.settings.activeLayout = l[0].id;
        saveSettings(); saveLayouts(); renderLayoutSelect(); renderAll(); renderEditor();
        setStatus("Imported " + l.length + " layout" + (l.length === 1 ? "" : "s") + ".");
      } catch (e) { setStatus("Could not import layouts: " + errText(e), true); }
    });
    $("resetLayoutsBtn").addEventListener("click", function () {
      state.layouts = W.defaultLayouts();
      state.settings.activeLayout = state.layouts[0].id;
      saveSettings(); saveLayouts(); renderLayoutSelect(); renderAll(); renderEditor();
      setStatus("Default layouts restored.");
    });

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
            setStatus(auto.checked ? "This workbook will open the pane automatically (after you save the workbook)."
                                   : "Auto-open removed (save the workbook to keep the change).");
          }
        });
      });
    } else auto.disabled = true;

    $("slots").addEventListener("tv-link-open", onWidgetLink);
    $("versionInfo").textContent = "Ledger Charts " + VERSION +
      (state.inExcel ? (state.canReadTables ? "" : " · table-aware selection needs ExcelApi 1.9") : " · running outside Excel");
    updatePin();
  }

  function updatePin() { $("pinBtn").setAttribute("aria-pressed", String(!!state.settings.pinned)); }

  var PANEL_BTN = { editor: "editBtn", settings: "settingsBtn" };
  function togglePanel(id) {
    var other = id === "editor" ? "settings" : "editor";
    $(other).hidden = true;
    $(PANEL_BTN[other]).setAttribute("aria-expanded", "false");
    var p = $(id);
    p.hidden = !p.hidden;
    $(PANEL_BTN[id]).setAttribute("aria-expanded", String(!p.hidden));
    if (id === "editor") renderEditor();
  }

  // ================================================================ startup
  function start(info) {
    if (POPOUT) return startPopout(info);
    state.inExcel = !!(info && window.Office && info.host === Office.HostType.Excel);
    state.canReadTables = state.inExcel && Office.context.requirements.isSetSupported("ExcelApi", "1.9");
    // messageChild (pane -> pop-out) needs DialogApi 1.2.
    state.canPopOut = state.inExcel && Office.context.requirements.isSetSupported("DialogApi", "1.2");
    bindUi();
    $("popBtn").hidden = !state.canPopOut;
    var ready = Promise.resolve();
    if (state.inExcel) {
      ready = loadSymbolMaps().then(function () {
        return Excel.run(function (context) {
          context.workbook.onSelectionChanged.add(onSelectionChanged);
          return context.sync();
        });
      }).then(watchTables).catch(function (e) { setStatus("Startup issue: " + errText(e), true); });
      document.addEventListener("visibilitychange", function () { if (!document.hidden) maybeSafetyCheck(); });
    }
    ready.then(refreshEverything).then(function () { state.lastCheck = Date.now(); });
  }

  function startPopout(info) {
    document.documentElement.classList.add("popout");
    state.inExcel = false;
    bindUi();
    ["editBtn", "settingsBtn", "refreshBtn", "popBtn", "pinBtn", "helpBtn"].forEach(function (id) { $(id).hidden = true; });
    $("focusInput").title = "Type a symbol and press Enter (the pane pins it)";
    setStatus("Connecting to the pane…");
    if (!(window.Office && Office.context && Office.context.ui && Office.context.ui.addHandlerAsync)) {
      setStatus("Open the pop-out from the Ledger Charts pane in Excel.", true);
      return;
    }
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onPaneMessage, function () {
      sendToPane({ type: "ready" });
    });
  }

  if (window.Office && typeof Office.onReady === "function") {
    Office.onReady(start);
  } else {
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", function () { start(null); });
    else start(null);
  }

  window.__ledgerCharts = { state: state, renderAll: renderAll, refreshEverything: refreshEverything, popout: POPOUT,
    loadLifecycleData: loadLifecycleData, setTrade: function (id) { if (setTrade(id, "test")) renderAll(); },
    setFocusText: function (t) {
    var r = S.resolve(t, opts(false)); if (r) setFocus(r, "test"); } };
})();
