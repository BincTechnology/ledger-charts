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
  var VERSION = "2.1.1";
  var SETTINGS_KEY = "ledgerCharts.settings.v2";
  var LAYOUTS_KEY = "ledgerCharts.layouts.v2";
  var V1_KEY = "ledgerCharts.settings.v1";
  var POPOUT_KEY = "ledgerCharts.popout.v2";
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
    activeLayout: "chart"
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
    popoutLayout: (readJsonEarly(POPOUT_KEY) || {}).layout || ""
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
    if (raw) { try { var l = W.sanitizeLayouts(raw); if (l.length) return l; } catch (e) { /* fall through */ } }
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
      if (!keep[id]) { state.slotEls[id].wrap.remove(); delete state.slotEls[id]; }
    });

    if (!layout.slots.length) {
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
        if (moving) { rec.el = null; rec.kind = ""; rec.key = ""; rec.holder.innerHTML = ""; }
      }
      pos++;
      var h = slot.height;
      rec.wrap.className = "slot " + (h === "fill" ? "fill" : h === "auto" ? "auto" : "fixed");
      rec.wrap.style.height = (typeof h === "number") ? h + "px" : "";

      if (entry.kind === "wc") renderWc(rec, entry, slot, c);
      else renderLegacy(rec, entry, slot, c);
    });
    updateOpenButton();
    scheduleBroadcast();
  }

  function showMsg(rec, text) {
    rec.wrap.classList.add("has-msg");   // a message needs no widget-sized box
    if (rec.kind === "msg" && rec.key === text) return;
    rec.holder.innerHTML = "";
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
    if (!rec.el || rec.kind !== "wc" || rec.el.tagName.toLowerCase() !== entry.tag) {
      rec.holder.innerHTML = "";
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
    if (rec.kind === "legacy" && rec.key === key) return;   // unchanged: don't reload the iframe
    rec.holder.innerHTML = "";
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
          if (rowOff < 0 || rowOff >= body.rowCount) return fallback;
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

  function syncSelection(force) {
    if (!state.inExcel) return Promise.resolve();
    if (state.settings.pinned && !force) return Promise.resolve();
    var seq = ++state.selectionSeq;
    return readSelection().then(function (sel) {
      if (seq !== state.selectionSeq) return;                // a newer selection already won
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
                    groups: state.groups, theme: effectiveTheme(), layouts: state.layouts, note: state.listNote };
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
      if (open) li.appendChild(entry.kind === "wc" ? wcSettings(entry, slot) : legacySettings(entry, slot));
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
      c.widgets.forEach(function (w) { g.appendChild(el("option", { value: w.id, text: w.name + (w.kind === "legacy" ? " (iframe)" : "") })); });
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
      loadSymbolMaps().then(refreshEverything);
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

  window.__ledgerCharts = { state: state, renderAll: renderAll, refreshEverything: refreshEverything, popout: POPOUT, setFocusText: function (t) {
    var r = S.resolve(t, opts(false)); if (r) setFocus(r, "test"); } };
})();
