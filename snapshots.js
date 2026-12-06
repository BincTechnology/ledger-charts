/*
 * Ledger Charts — chart snapshots saved to OneDrive (Chart Images folder).
 *
 *   - Signs in through Excel itself (Microsoft's nested app authentication, MSAL.js): no separate
 *     login, no password or secret in the add-in. Needs NestedAppAuth 1.1 (Excel for Windows 2409+,
 *     Excel on the web with the workbook in OneDrive/SharePoint).
 *   - Writes only into the configured folder (default "Fraxional Trading/Trading Ledgers/Chart Images"),
 *     never overwrites (Graph conflictBehavior=fail) and never deletes.
 *   - Each image <Trade Identifier>-<n>.png gets a caption file <Trade Identifier>-<n>.json beside it,
 *     so FT and KPI can show what an image is without reading each other.
 *
 * Pure helpers (names, numbering, captions, Graph paths) are unit-tested without a browser.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.LedgerSnapshots = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // App registration "Ledger Charts" in the Binc Technology LLC tenant (single tenant).
  // Neither value is a secret: they identify the app, as in any single-page app.
  var CLIENT_ID = "122c6c5c-c03e-49e8-a0cc-50e2860bc90b";
  var TENANT_ID = "71939abb-58b1-4705-b075-e442fbebc5ee";
  var SCOPES = ["Files.ReadWrite"];
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var DEFAULT_FOLDER = "Fraxional Trading/Trading Ledgers/Chart Images";
  var MAX_TRIES = 5;          // numbering races (two saves at once): try the next number this many times
  var IMAGE_EXT = /\.(png|jpe?g)$/i;

  // ------------------------------------------------------------------ names
  /**
   * The file-name form of a Trade Identifier. OneDrive forbids " * : < > ? / \ | in names, and futures
   * identifiers start with "/" (e.g. "/MCLJ6 NPUT 2026.01.30"), so each of those becomes "_".
   * The folder-listing query (qChartImages, FT and KPI) maps every "_" back to "/": no Trade
   * Identifier contains "_" (checked against all 961 on 2026-12-05), and "/" is the only
   * forbidden character that occurs (futures "/MCLJ6 …", spreads "VIX VCDS/VPCS …").
   */
  function fileKey(tradeId) {
    // Spacing inside the identifier is kept as is (qChartImages maps names back exactly);
    // only leading/trailing spaces and trailing dots go, which OneDrive doesn't allow.
    return String(tradeId || "").trim().replace(/["*:<>?\/\\|]/g, "_").replace(/[. ]+$/, "");
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

  /**
   * Images already saved for a trade, from a folder listing (names). Matches the existing convention
   * "<id>-<n>.<png|jpg>" and tagged variants such as "<id> TV-<n>.JPG" (TradingView screenshots).
   * Returns [{ name, n }] sorted by n.
   */
  function imagesFor(tradeId, names) {
    var re = new RegExp("^" + escapeRe(fileKey(tradeId)) + "(?: [A-Za-z]{1,12})?-(\\d+)\\.(png|jpe?g)$", "i");
    return (names || []).map(function (name) { var m = re.exec(name); return m ? { name: name, n: +m[1] } : null; })
      .filter(Boolean).sort(function (a, b) { return a.n - b.n; });
  }
  /** Next free number for a trade: one more than the highest used by any of its images. */
  function nextNumber(tradeId, names) {
    var used = imagesFor(tradeId, names);
    return used.length ? used[used.length - 1].n + 1 : 1;
  }
  function imageName(tradeId, n) { return fileKey(tradeId) + "-" + n + ".png"; }
  function captionName(tradeId, n) { return fileKey(tradeId) + "-" + n + ".json"; }

  /** "a/b c/d" → "a/b%20c/d" (each segment encoded, slashes kept), for Graph's path addressing. */
  function encodePath(path) {
    return String(path).split("/").filter(function (s) { return s !== ""; }).map(encodeURIComponent).join("/");
  }
  function normalizeFolder(folder) {
    var f = String(folder || "").trim().replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
    return f || DEFAULT_FOLDER;
  }

  /** The caption file: what the image shows, where its data came from, and the note typed when saving. */
  function caption(model, opts) {
    opts = opts || {};
    var asOf = [model.bars.length ? model.bars[model.bars.length - 1].t : "", model.pnl.length ? model.pnl[model.pnl.length - 1].t : ""]
      .sort().pop() || null;
    return {
      schema: "ledger-charts.snapshot/1",
      tradeIdentifier: model.id,
      number: opts.n,
      image: imageName(model.id, opts.n),
      savedAt: opts.savedAt || new Date().toISOString(),
      note: String(opts.note || "").trim(),
      view: "Trade lifecycle", window: { from: model.from, to: model.to, contextDays: model.contextDays },
      dataAsOf: asOf,
      trade: { symbol: model.symbol, strategy: model.strategy, account: model.account, open: model.open,
               close: model.close, status: model.isOpen ? "Open" : "Closed", netPnl: model.netPnl, result: model.result,
               managed: model.managed },
      events: model.events.map(function (e) { return { date: e.t, kind: e.kind, net: e.net, legs: e.rows }; }),
      workbook: opts.workbook || "",
      app: "Ledger Charts " + (opts.version || "")
    };
  }

  // ------------------------------------------------------------------ image
  /**
   * Draw the trade off-screen at a fixed size, so every snapshot looks the same whatever the pane's
   * width, and add a header (trade, strategy, numbers) and a footer (legend, note, when saved) so the
   * image explains itself when opened from a Journal link.
   * env: { LedgerLifecycle, LightweightCharts, theme, note, savedLabel }
   * Resolves to a PNG Blob.
   */
  function renderImage(model, env) {
    var L = env.LedgerLifecycle, W = 1400, CH = 720, HEAD = 92, FOOT = 46;
    var host = document.createElement("div");
    host.style.cssText = "position:fixed;left:-10000px;top:0;width:" + W + "px;height:" + CH + "px;";
    document.body.appendChild(host);
    var drawn;
    try {
      drawn = L.drawChart(host, model, { LightweightCharts: env.LightweightCharts, theme: env.theme });
    } catch (e) { host.remove(); return Promise.reject(e); }
    // Lightweight Charts paints on the next animation frame. A hidden pane gets no animation frames,
    // so a timer stands in after 150 ms (takeScreenshot then paints from the chart's current state).
    return new Promise(function (resolve) {
      var done = false, fin = function () { if (!done) { done = true; resolve(); } };
      requestAnimationFrame(function () { requestAnimationFrame(fin); });
      setTimeout(fin, 150);
    })
      .then(function () {
        var shot = drawn.screenshot();
        var scale = shot.width / W || 1;
        var c = document.createElement("canvas");
        c.width = shot.width; c.height = shot.height + Math.round((HEAD + FOOT) * scale);
        var g = c.getContext("2d");
        var pal = L.palette(env.theme);
        g.fillStyle = pal.bg; g.fillRect(0, 0, c.width, c.height);
        g.scale(scale, scale);
        var font = "Segoe UI, -apple-system, Roboto, Helvetica, Arial, sans-serif";
        var s = L.summary(model);
        g.fillStyle = pal.fg; g.font = "600 24px " + font; g.textBaseline = "top";
        g.fillText(s.title, 16, 12);
        g.fillStyle = pal.muted; g.font = "15px " + font;
        g.fillText(s.subtitle + "   ·   " + L.longDate(model.from) + " → " + L.longDate(model.to), 16, 42);
        var x = 16;
        s.stats.forEach(function (st) {
          g.fillStyle = pal.muted; g.font = "14px " + font; g.fillText(st[0], x, 66); x += g.measureText(st[0]).width + 6;
          g.fillStyle = st[0] === "Net P&L" && model.netPnl !== null ? (model.netPnl >= 0 ? pal.up : pal.down) : pal.fg;
          g.font = "600 14px " + font; g.fillText(st[1], x, 66); x += g.measureText(st[1]).width + 22;
        });
        g.setTransform(1, 0, 0, 1, 0, 0);
        g.drawImage(shot, 0, Math.round(HEAD * scale));
        g.scale(scale, scale);
        var y = HEAD + CH + 8;
        x = 16; g.font = "13px " + font;
        legendItems(model, L, pal).forEach(function (it) {
          g.fillStyle = it.color;
          if (it.block) g.fillRect(x, y + 4, 14, 7); else g.fillRect(x, y + 6, 14, 2);
          x += 18; g.fillStyle = pal.muted; g.fillText(it.text, x, y); x += g.measureText(it.text).width + 16;
        });
        g.fillStyle = pal.muted; g.font = "12px " + font;
        var foot = (env.note ? "Note: " + env.note + "   ·   " : "") + (env.savedLabel || "") +
                   "   ·   Chart: TradingView Lightweight Charts";
        g.fillText(foot, 16, y + 20);
        drawn.destroy(); host.remove();
        return new Promise(function (resolve, reject) {
          c.toBlob(function (b) { if (b) resolve(b); else reject(new Error("Could not encode the image.")); }, "image/png");
        });
      }, function (e) { drawn.destroy(); host.remove(); throw e; });
  }
  function legendItems(model, L, pal) {
    var out = [];
    if (model.bars.length) { out.push({ color: pal.close, text: model.symbol + " close" }); out.push({ color: pal.bar, text: "daily range" }); }
    if (model.legs.some(function (l) { return l.kind === "option" && l.side === "short"; })) out.push({ color: pal.short, text: "short strike" });
    if (model.legs.some(function (l) { return l.kind === "option" && l.side === "long"; })) out.push({ color: pal.long, text: "long strike" });
    if (model.legs.some(function (l) { return l.kind !== "option"; })) out.push({ color: pal.stock, text: "entry price" });
    if (model.pnl.length) out.push({ color: pal.up, text: "cum net P&L (cash)" });
    L.summary(model).riskStates.forEach(function (st) { out.push({ color: L.RISK_COLORS[st] || pal.muted, text: st, block: true }); });
    if (model.priceNote) out.push({ color: pal.muted, text: "(" + model.priceNote + ")" });
    return out;
  }

  // ------------------------------------------------------------------ sign-in (Excel brokers it)
  var pca = null, pcaPromise = null;
  var LOG_MAX = 200, authLog = [];          // MSAL's own log (no personal data), for "Test sign-in"
  function logLine(level, message) {
    authLog.push(new Date().toISOString().slice(11, 19) + " " + ["E", "W", "I", "V", "T"][level] + " " + message);
    if (authLog.length > LOG_MAX) authLog.splice(0, authLog.length - LOG_MAX);
  }
  /** Is Excel's sign-in bridge (nested app authentication) actually present on this page? */
  function bridgePresent() { return typeof window !== "undefined" && window.nestedAppAuthBridge !== undefined; }
  /** A sign-in error as one readable line: MSAL code, Entra AADSTS code and correlation id when present. */
  function describe(e) {
    if (!e) return "unknown error";
    var parts = [];
    if (e.errorCode) parts.push(e.errorCode);
    var msg = String(e.errorMessage || e.message || e);
    var aad = /AADSTS\d+[^.\r\n]*/.exec(msg);
    parts.push(aad ? aad[0] : msg.split(/\r?\n/)[0].slice(0, 240));
    if (e.subError) parts.push("sub-error " + e.subError);
    if (e.correlationId) parts.push("correlation " + e.correlationId);
    return parts.join(" · ");
  }
  /** Reject if `p` hasn't settled in `ms` (a sign-in that never answers must not leave Save spinning). */
  function within(p, ms, what) {
    return new Promise(function (resolve, reject) {
      var t = setTimeout(function () { reject(new Error(what + " didn't answer within " + Math.round(ms / 1000) + " s — try again.")); }, ms);
      p.then(function (v) { clearTimeout(t); resolve(v); }, function (e) { clearTimeout(t); reject(e); });
    });
  }
  function authSupported() {
    try { return !!(window.Office && Office.context && Office.context.requirements &&
                    Office.context.requirements.isSetSupported("NestedAppAuth", "1.1") && window.msal &&
                    window.msal.createNestablePublicClientApplication); }
    catch (e) { return false; }
  }
  function client() {
    if (pca) return Promise.resolve(pca);
    if (!authSupported()) return Promise.reject(new Error("Saving snapshots needs Excel's built-in sign-in (Excel for Windows 2409 or later, or Excel on the web with the workbook in OneDrive)."));
    if (!pcaPromise) {
      var M = window.msal;
      pcaPromise = within(M.createNestablePublicClientApplication({
        auth: { clientId: CLIENT_ID, authority: "https://login.microsoftonline.com/" + TENANT_ID },
        cache: { cacheLocation: "localStorage" },
        system: { loggerOptions: { logLevel: M.LogLevel ? M.LogLevel.Verbose : 3, piiLoggingEnabled: false,
                                   loggerCallback: function (level, message, containsPii) { if (!containsPii) logLine(level, message); } } }
      }), 20000, "Excel's sign-in").then(function (p) {
        // createNestablePublicClientApplication quietly falls back to an ordinary browser sign-in when
        // Excel's bridge isn't there. That route can't work inside the Excel pane, so refuse it clearly.
        if (!bridgePresent()) {
          var err = new Error("Excel didn't provide its sign-in bridge to the pane (nested app authentication isn't active here).");
          err.errorCode = "naa_bridge_missing";
          throw err;
        }
        pca = p; return p;
      }).catch(function (e) { pcaPromise = null; throw e; });
    }
    return pcaPromise;
  }
  /** An access token for Microsoft Graph. interactive=false never shows a window (used for counts). */
  function token(interactive) {
    return client().then(function (p) {
      var req = { scopes: SCOPES };
      return within(p.acquireTokenSilent(req), 20000, "Excel's sign-in").catch(function (e) {
        if (!interactive) throw e;
        return within(p.acquireTokenPopup(req), 180000, "The sign-in window");
      });
    }).then(function (r) { return r.accessToken; });
  }

  /**
   * "Test sign-in": what the pane can see about Excel's sign-in, then one silent token attempt
   * (no window). Resolves to plain text to copy into a support note.
   */
  /** Forget the signed-in client, so the next sign-in starts fresh (e.g. after fixing the app registration). */
  function resetClient() { pca = null; pcaPromise = null; }

  function diagnose() {
    resetClient();
    var lines = [], t0 = Date.now();
    function add(k, v) { lines.push(k + ": " + v); }
    add("Time (UTC)", new Date().toISOString());
    add("Pane", location.origin + location.pathname);
    add("Office", (function () { try { return Office.context.diagnostics.platform + " " + Office.context.diagnostics.version; } catch (e) { return "n/a"; } })());
    add("NestedAppAuth 1.1", (function () { try { return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"); } catch (e) { return "n/a"; } })());
    add("MSAL", window.msal ? (window.msal.version || "loaded") : "not loaded");
    add("App (client) id", CLIENT_ID);
    add("Authority", "https://login.microsoftonline.com/" + TENANT_ID);
    add("Expected NAA redirect", "brk-multihub://" + location.host);
    add("Scopes", SCOPES.join(" "));
    add("Bridge before init", bridgePresent());
    return client().then(function (p) {
      add("Bridge after init", bridgePresent());
      var acct = null; try { acct = p.getActiveAccount() || (p.getAllAccounts() || [])[0] || null; } catch (e) { /* none */ }
      add("Account from Excel", acct ? (acct.username || "(no name)") + " · tenant " + (acct.tenantId || "?") : "none");
      return within(p.acquireTokenSilent({ scopes: SCOPES }), 20000, "Silent sign-in");
    }).then(function (r) {
      add("Silent token", "OK · expires " + (r.expiresOn ? new Date(r.expiresOn).toISOString() : "?") + " · scopes " + (r.scopes || []).join(" "));
    }, function (e) {
      add("Result", "FAILED · " + describe(e));
    }).then(function () {
      add("Took", ((Date.now() - t0) / 1000).toFixed(1) + " s");
      return lines.join("\n") + "\n\n--- MSAL log (no personal data) ---\n" + authLog.slice(-60).join("\n");
    });
  }

  // ------------------------------------------------------------------ Microsoft Graph
  function graphError(res, what) {
    return res.text().then(function (t) {
      var msg = ""; try { msg = JSON.parse(t).error.message; } catch (e) { msg = t.slice(0, 200); }
      var err = new Error(what + ": " + (res.status === 404 ? "folder not found — check the snapshot folder under ⚙" :
                                         res.status === 401 || res.status === 403 ? "OneDrive refused access (" + res.status + ") — " + msg :
                                         res.status + " " + msg));
      err.status = res.status;
      throw err;
    });
  }
  /** Names (and links) of everything in the folder. */
  function listFolder(folder, tok, fetchFn) {
    fetchFn = fetchFn || fetch;
    var url = GRAPH + "/me/drive/root:/" + encodePath(normalizeFolder(folder)) + ":/children?$select=name,webUrl&$top=999";
    var all = [];
    function page(u) {
      return fetchFn(u, { headers: { Authorization: "Bearer " + tok } }).then(function (res) {
        if (!res.ok) return graphError(res, "Listing the snapshot folder");
        return res.json().then(function (j) {
          (j.value || []).forEach(function (f) { all.push({ name: f.name, webUrl: f.webUrl }); });
          return j["@odata.nextLink"] ? page(j["@odata.nextLink"]) : all;
        });
      });
    }
    return page(url);
  }
  /** Create a new file; fails (409) rather than overwrite. Resolves to the new item (name, webUrl). */
  function createFile(folder, name, body, type, tok, fetchFn) {
    fetchFn = fetchFn || fetch;
    var url = GRAPH + "/me/drive/root:/" + encodePath(normalizeFolder(folder) + "/" + name) + ":/content?@microsoft.graph.conflictBehavior=fail";
    return fetchFn(url, { method: "PUT", headers: { Authorization: "Bearer " + tok, "Content-Type": type }, body: body })
      .then(function (res) { return res.ok ? res.json() : graphError(res, "Saving " + name); });
  }
  function folderUrl(folder, tok, fetchFn) {
    fetchFn = fetchFn || fetch;
    return fetchFn(GRAPH + "/me/drive/root:/" + encodePath(normalizeFolder(folder)) + "?$select=webUrl", { headers: { Authorization: "Bearer " + tok } })
      .then(function (res) { return res.ok ? res.json().then(function (j) { return j.webUrl; }) : null; });
  }

  /**
   * Save one snapshot: number it after the trade's existing images, upload the PNG (never
   * overwriting: on a clash it moves to the next number), then its caption file.
   * deps (for tests): { token, fetch }
   */
  function save(model, png, opts, deps) {
    deps = deps || {};
    var getToken = deps.token || function () { return token(true); };
    var folder = normalizeFolder(opts.folder);
    return getToken().then(function (tok) {
      return listFolder(folder, tok, deps.fetch).then(function (items) {
        var n = nextNumber(model.id, items.map(function (i) { return i.name; }));
        var tries = 0;
        function attempt() {
          return createFile(folder, imageName(model.id, n), png, "image/png", tok, deps.fetch).catch(function (e) {
            if (e.status === 409 && ++tries < MAX_TRIES) { n++; return attempt(); }
            throw e;
          });
        }
        return attempt().then(function (img) {
          var cap = caption(model, { n: n, note: opts.note, workbook: opts.workbook, version: opts.version, savedAt: opts.savedAt });
          cap.webUrl = img.webUrl || "";
          return createFile(folder, captionName(model.id, n), JSON.stringify(cap, null, 2), "application/json", tok, deps.fetch)
            .then(function () { return { n: n, name: img.name, webUrl: img.webUrl, caption: cap }; },
                  function (e) { return { n: n, name: img.name, webUrl: img.webUrl, caption: cap, captionError: e.message }; });
        });
      });
    });
  }
  /**
   * Every file in the folder with its thumbnail links, in one call (paged). Graph's thumbnail URLs
   * are pre-signed and short-lived, so the gallery uses them directly as image sources.
   * Returns [{ id, name, webUrl, thumb, large }].
   */
  function listWithThumbs(folder, tok, fetchFn) {
    fetchFn = fetchFn || fetch;
    var url = GRAPH + "/me/drive/root:/" + encodePath(normalizeFolder(folder)) +
              ":/children?$select=id,name,webUrl&$expand=thumbnails&$top=200";
    var all = [];
    function page(u) {
      return fetchFn(u, { headers: { Authorization: "Bearer " + tok } }).then(function (res) {
        if (!res.ok) return graphError(res, "Listing the snapshot folder");
        return res.json().then(function (j) {
          (j.value || []).forEach(function (f) {
            var t = (f.thumbnails || [])[0] || {};
            all.push({ id: f.id, name: f.name, webUrl: f.webUrl,
                       thumb: (t.medium || t.small || {}).url || "", large: (t.large || t.medium || {}).url || "" });
          });
          return j["@odata.nextLink"] ? page(j["@odata.nextLink"]) : all;
        });
      });
    }
    return page(url);
  }
  /** A pre-signed, short-lived link to the full-size file (for the gallery's enlarged view). */
  function downloadUrl(itemId, tok, fetchFn) {
    fetchFn = fetchFn || fetch;
    return fetchFn(GRAPH + "/me/drive/items/" + encodeURIComponent(itemId) + "?$select=id,@microsoft.graph.downloadUrl",
                   { headers: { Authorization: "Bearer " + tok } })
      .then(function (res) { return res.ok ? res.json() : graphError(res, "Opening the image"); })
      .then(function (j) { return j["@microsoft.graph.downloadUrl"] || ""; });
  }
  /** Gallery data: the folder's images (silent sign-in only), with thumbnails. */
  function gallery(folder, deps) {
    deps = deps || {};
    var getToken = deps.token || function () { return token(false); };
    return getToken().then(function (tok) {
      return listWithThumbs(folder, tok, deps.fetch).then(function (items) {
        return { items: items.filter(function (i) { return IMAGE_EXT.test(i.name); }), token: tok };
      });
    });
  }
  function fullSize(itemId, deps) {
    deps = deps || {};
    var getToken = deps.token || function () { return token(false); };
    return getToken().then(function (tok) { return downloadUrl(itemId, tok, deps.fetch); });
  }

  /** The trade's saved images (silent: no sign-in window). */
  function existing(tradeId, folder, deps) {
    deps = deps || {};
    var getToken = deps.token || function () { return token(false); };
    return getToken().then(function (tok) {
      return listFolder(folder, tok, deps.fetch).then(function (items) {
        var byName = {}; items.forEach(function (i) { byName[i.name] = i; });
        return imagesFor(tradeId, items.map(function (i) { return i.name; })).map(function (x) { return byName[x.name]; });
      });
    });
  }

  return {
    CLIENT_ID: CLIENT_ID, TENANT_ID: TENANT_ID, SCOPES: SCOPES, DEFAULT_FOLDER: DEFAULT_FOLDER,
    fileKey: fileKey, imagesFor: imagesFor, nextNumber: nextNumber, imageName: imageName, captionName: captionName,
    encodePath: encodePath, normalizeFolder: normalizeFolder, caption: caption,
    renderImage: renderImage, authSupported: authSupported, token: token, diagnose: diagnose, describe: describe, resetClient: resetClient,
    listFolder: listFolder, createFile: createFile, folderUrl: folderUrl, save: save, existing: existing,
    listWithThumbs: listWithThumbs, downloadUrl: downloadUrl, gallery: gallery, fullSize: fullSize
  };
});
