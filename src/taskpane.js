/* global Office, Excel, SC */
/*
 * Stock Connector – task pane.
 * Links live quotes to cells, refreshes them on a schedule and mirrors
 * everything to a "StockConnector" sheet for VLOOKUP.
 */
(function () {
  "use strict";

  const SETTINGS_KEY = "stockconnector.settings.v1"; // localStorage (per computer)
  const LINKS_KEY = "stockconnector.links"; // workbook settings
  const AUTO_OPEN_KEY = "Office.AutoShowTaskpaneWithDocument";
  const SHEET = "StockConnector";
  const HEADERS = ["Symbol", "Price", "Change %", "Change", "Name", "Currency", "Updated", "Source"];
  const LAST_COL = "H";
  const FIELDS = ["price", "pct", "chg"];
  const FIELD_LABEL = { price: "price", pct: "%", chg: "chg" };

  const DEFAULTS = {
    finnhubKey: "",
    twelveKey: "",
    provider: "finnhub",
    autoRefresh: true,
    finnhubIntervalSec: 60,
    twelveIntervalSec: 900,
    finnhubPerMin: 60,
    twelvePerMin: 8,
    marketHoursOnly: true,
    writeSheet: true,
  };

  let settings = loadSettings();
  let links = []; // persisted in the workbook
  const quotes = {}; // link.id -> last result (in memory)
  let pending = null; // link being created/edited
  let editingId = null;

  const limiters = {
    finnhub: new SC.RateLimiter(settings.finnhubPerMin),
    twelvedata: new SC.RateLimiter(settings.twelvePerMin, { minGapMs: 300 }),
  };
  const running = { finnhub: false, twelvedata: false };
  const lastRun = { finnhub: 0, twelvedata: 0 };
  let lastUpdated = null;

  const $ = (id) => document.getElementById(id);
  const hasNames = () => Office.context.requirements.isSetSupported("ExcelApi", "1.4");

  /* =========================================================
   * Startup
   * ======================================================= */

  Office.onReady((info) => {
    if (info.host !== Office.HostType.Excel) {
      $("not-excel").classList.remove("hidden");
      $("add").classList.add("hidden");
      $("list").classList.add("hidden");
      return;
    }
    links = (Office.context.document.settings.get(LINKS_KEY) || []).filter((l) => l && l.symbol);
    bindUi();
    render();
    if (!settings.finnhubKey && !settings.twelveKey) openSettings(true);
    seedFromSheet()
      .catch(() => {})
      .then(() => {
        render();
        refreshAll(false);
      });
    setInterval(tick, 5000);
  });

  /* =========================================================
   * Settings
   * ======================================================= */

  function loadSettings() {
    try {
      return Object.assign({}, DEFAULTS, JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}"));
    } catch (e) {
      return Object.assign({}, DEFAULTS);
    }
  }
  function saveSettings() {
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
    } catch (e) {
      /* storage unavailable */
    }
    limiters.finnhub.setLimit(settings.finnhubPerMin);
    limiters.twelvedata.setLimit(settings.twelvePerMin);
  }
  function keyFor(p) {
    return p === "finnhub" ? settings.finnhubKey : settings.twelveKey;
  }
  function intervalFor(p) {
    const s = p === "finnhub" ? settings.finnhubIntervalSec : settings.twelveIntervalSec;
    return Math.max(15, Number(s) || 60) * 1000;
  }

  function saveLinks() {
    const s = Office.context.document.settings;
    s.set(LINKS_KEY, links);
    s.saveAsync(() => {});
  }

  function openSettings(firstRun) {
    for (const k of Object.keys(DEFAULTS)) {
      const el = $("s-" + k);
      if (!el) continue;
      if (el.type === "checkbox") el.checked = !!settings[k];
      else el.value = settings[k];
    }
    $("d-autoOpen").checked = Office.context.document.settings.get(AUTO_OPEN_KEY) !== false;
    updateEstimate();
    $("settings").classList.remove("hidden");
    if (firstRun) setStatus("Add at least one free API key to get started.", false, true);
  }

  function readSettingsForm() {
    for (const k of Object.keys(DEFAULTS)) {
      const el = $("s-" + k);
      if (!el) continue;
      if (el.type === "checkbox") settings[k] = el.checked;
      else if (el.type === "number") settings[k] = Math.max(Number(el.min) || 1, Number(el.value) || DEFAULTS[k]);
      else settings[k] = el.value.trim();
    }
    saveSettings();
    updateEstimate();
    providerHint();
  }

  function updateEstimate() {
    const n = new Set(links.filter((l) => l.provider === "twelvedata").map((l) => l.symbol + "|" + (l.mic || ""))).size;
    const sec = Number($("s-twelveIntervalSec").value) || settings.twelveIntervalSec;
    const est = SC.estimateDailyCalls(n, sec, 8);
    $("td-estimate").textContent = n
      ? `Twelve Data: ${n} symbol${n > 1 ? "s" : ""} every ${Math.round(sec / 60)} min ≈ ${est} credits per 8-hour trading day (free plan: 800/day).`
      : "";
  }

  /* =========================================================
   * UI wiring
   * ======================================================= */

  function bindUi() {
    $("provider").value = settings.provider;
    providerHint();

    $("btn-settings").onclick = () => {
      if ($("settings").classList.contains("hidden")) openSettings(false);
      else closeSettings();
    };
    $("btn-settings-done").onclick = closeSettings;
    $("settings").addEventListener("change", readSettingsForm);
    $("s-twelveIntervalSec").addEventListener("input", updateEstimate);
    $("d-autoOpen").onchange = (e) => setAutoOpen(e.target.checked);

    $("btn-refresh").onclick = () => refreshAll(true);

    $("provider").onchange = (e) => {
      settings.provider = e.target.value;
      saveSettings();
      providerHint();
      if ($("search").value.trim()) doSearch($("search").value.trim());
    };

    let t = null;
    $("search").addEventListener("input", (e) => {
      clearTimeout(t);
      const q = e.target.value.trim();
      if (!q) return hideResults();
      t = setTimeout(() => doSearch(q), 350);
    });
    $("search").addEventListener("keydown", onSearchKey);
    document.addEventListener("click", (e) => {
      if (!e.target.closest(".search-box")) hideResults();
    });

    document.querySelectorAll(".pick").forEach((b) => {
      b.onclick = () => pickSelection(b.dataset.pick, false);
    });
    $("btn-cancel").onclick = closePending;
    $("btn-link").onclick = commitLink;

    $("sort").onchange = (e) => {
      sortLinks(e.target.value);
      e.target.value = "";
    };

    const ul = $("links");
    ul.addEventListener("click", onListClick);
    ul.addEventListener("dragstart", onDragStart);
    ul.addEventListener("dragover", onDragOver);
    ul.addEventListener("dragleave", clearDropMarks);
    ul.addEventListener("drop", onDrop);
    ul.addEventListener("dragend", () => {
      clearDropMarks();
      ul.querySelectorAll(".dragging").forEach((x) => x.classList.remove("dragging"));
    });
  }

  function closeSettings() {
    readSettingsForm();
    $("settings").classList.add("hidden");
    setStatus("");
    refreshAll(false);
  }

  function providerHint() {
    const p = $("provider").value;
    const hint =
      p === "finnhub"
        ? "US stocks & ETFs. Crypto: use exchange symbols like BINANCE:BTCUSDT."
        : "International stocks, plus pairs like EUR/USD, BTC/USD, XAU/USD (gold).";
    $("provider-hint").textContent = keyFor(p) ? hint : `No ${SC.PROVIDERS[p].label} API key yet – add one in Settings (⚙).`;
  }

  function setAutoOpen(on) {
    const s = Office.context.document.settings;
    s.set(AUTO_OPEN_KEY, !!on);
    s.saveAsync(() => {});
  }

  function setStatus(msg, isError, sticky) {
    const el = $("status");
    el.textContent = msg || "";
    el.classList.toggle("error", !!isError);
    clearTimeout(setStatus._t);
    if (msg && !sticky) setStatus._t = setTimeout(() => (el.textContent = ""), 8000);
  }

  /* =========================================================
   * Search
   * ======================================================= */

  let lastResults = [];
  let activeIdx = -1;
  let searchSeq = 0;

  async function doSearch(q) {
    const p = $("provider").value;
    const key = keyFor(p);
    const ul = $("results");
    const typed = { symbol: q.toUpperCase(), name: "Use as typed", type: "", exchange: "", mic: null, typed: true };
    if (!key) {
      lastResults = [typed];
      return showResults(`Add a ${SC.PROVIDERS[p].label} key in Settings to search.`);
    }
    const seq = ++searchSeq;
    ul.innerHTML = `<li class="r-msg">Searching…</li>`;
    ul.classList.remove("hidden");
    try {
      const res = await SC.PROVIDERS[p].search(q, key, fetchJson);
      if (seq !== searchSeq) return;
      const looksLikeTicker = /^[A-Za-z0-9.:/^=_-]{1,20}$/.test(q);
      lastResults = res.some((r) => r.symbol.toUpperCase() === typed.symbol) || !looksLikeTicker ? res : res.concat([typed]);
      showResults(res.length ? "" : "No matches.");
    } catch (e) {
      if (seq !== searchSeq) return;
      lastResults = [typed];
      showResults(e.status === 401 || e.status === 403 ? "API key was rejected." : "Search failed: " + e.message);
    }
  }

  function showResults(msg) {
    const ul = $("results");
    activeIdx = -1;
    ul.innerHTML =
      lastResults
        .map((r, i) => {
          const meta = [r.name, r.exchange, r.country, r.type].filter(Boolean).join(" · ");
          return `<li data-i="${i}" role="option"><span class="r-sym">${esc(r.symbol)}</span><span class="r-meta">${esc(meta)}</span></li>`;
        })
        .join("") + (msg ? `<li class="r-msg">${esc(msg)}</li>` : "");
    ul.classList.remove("hidden");
    ul.querySelectorAll("li[data-i]").forEach((li) => {
      li.onclick = () => choose(lastResults[+li.dataset.i]);
    });
  }

  function hideResults() {
    $("results").classList.add("hidden");
  }

  function onSearchKey(e) {
    const items = $("results").querySelectorAll("li[data-i]");
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      if (!items.length) return;
      e.preventDefault();
      activeIdx = (activeIdx + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length;
      items.forEach((li, i) => li.classList.toggle("active", i === activeIdx));
    } else if (e.key === "Enter") {
      e.preventDefault();
      const q = e.target.value.trim();
      if (activeIdx >= 0 && lastResults[activeIdx]) choose(lastResults[activeIdx]);
      else if (q) choose({ symbol: q.toUpperCase(), name: "", mic: null });
    } else if (e.key === "Escape") {
      hideResults();
    }
  }

  function choose(r) {
    hideResults();
    $("search").value = "";
    editingId = null;
    pending = {
      provider: $("provider").value,
      symbol: r.symbol,
      mic: r.mic || null,
      name: r.typed ? "" : r.name || "",
      type: r.type || "",
      exchange: r.exchange || "",
    };
    showPending({});
    // Pre-fill: price in the selected cell, % change one to the right.
    pickSelection("price", true);
    if (!pending.name) lookupName(pending);
  }

  // For a ticker typed straight in, fetch its company name to show in the list.
  async function lookupName(p) {
    const key = keyFor(p.provider);
    if (!key) return;
    try {
      const res = await SC.PROVIDERS[p.provider].search(p.symbol, key, fetchJson);
      const hit = res.find((r) => r.symbol.toUpperCase() === p.symbol.toUpperCase());
      if (!hit) return;
      p.name = p.name || hit.name;
      p.exchange = p.exchange || hit.exchange;
      if (pending === p) $("p-name").textContent = [p.name, p.exchange].filter(Boolean).join(" · ");
      const l = links.find((x) => x.symbol === p.symbol && !x.name);
      if (l) {
        l.name = hit.name;
        saveLinks();
        render();
        queueWrite([]);
      }
    } catch (e) {
      /* name is cosmetic */
    }
  }

  /* =========================================================
   * Create / edit a link
   * ======================================================= */

  function showPending(cells) {
    $("p-sym").textContent = pending.symbol;
    $("p-name").textContent = [pending.name, pending.exchange].filter(Boolean).join(" · ");
    for (const f of FIELDS) $("f-" + f).value = (cells[f] && cells[f].addr) || "";
    $("p-error").classList.add("hidden");
    $("btn-link").textContent = editingId ? "Save" : "Link";
    $("pending").classList.remove("hidden");
  }

  function closePending() {
    pending = null;
    editingId = null;
    $("pending").classList.add("hidden");
  }

  async function pickSelection(field, alsoNext) {
    try {
      await Excel.run(async (ctx) => {
        const cell = ctx.workbook.getSelectedRange().getCell(0, 0);
        cell.load("address");
        let next = null;
        if (alsoNext) {
          next = cell.getOffsetRange(0, 1);
          next.load("address");
        }
        await ctx.sync();
        $("f-" + field).value = cell.address;
        if (next && !$("f-pct").value) $("f-pct").value = next.address;
      });
    } catch (e) {
      // No usable selection (e.g. a chart is selected) – leave the fields for typing.
    }
  }

  async function commitLink() {
    if (!pending) return;
    const err = $("p-error");
    err.classList.add("hidden");
    const id = editingId || newId();
    const typed = {};
    for (const f of FIELDS) typed[f] = $("f-" + f).value.trim();

    try {
      const cells = await Excel.run(async (ctx) => {
        const active = ctx.workbook.worksheets.getActiveWorksheet();
        active.load("name");
        await ctx.sync();

        const ranges = {};
        for (const f of FIELDS) {
          if (!typed[f]) continue;
          const p = SC.parseAddress(typed[f]);
          if (!SC.isValidCell(p.cell)) throw userError(`"${typed[f]}" isn't a single cell address.`);
          const sheet = p.sheet || active.name;
          const r = ctx.workbook.worksheets.getItem(sheet).getRange(p.cell);
          r.load("address");
          ranges[f] = r;
        }
        try {
          await ctx.sync();
        } catch (e) {
          throw userError("One of those sheets doesn't exist.");
        }

        const out = {};
        for (const f of FIELDS) {
          const name = `SC_${id}_${f}`;
          if (hasNames()) {
            const existing = ctx.workbook.names.getItemOrNullObject(name);
            existing.load("name");
            await ctx.sync();
            if (!existing.isNullObject) existing.delete();
          }
          if (!ranges[f]) {
            out[f] = null;
            continue;
          }
          if (hasNames()) ctx.workbook.names.add(name, ranges[f], `Stock Connector: ${pending.symbol} ${f}`);
          if (f === "pct") ranges[f].numberFormat = [["0.00%"]];
          out[f] = { addr: ranges[f].address, name: hasNames() ? name : null };
        }
        await ctx.sync();
        return out;
      });

      const link = Object.assign({}, pending, { id, cells });
      const idx = links.findIndex((l) => l.id === id);
      if (idx >= 0) links[idx] = link;
      else links.push(link);
      saveLinks();
      if (links.length === 1 && Office.context.document.settings.get(AUTO_OPEN_KEY) == null) setAutoOpen(true);
      closePending();
      render();
      if (quotes[id] && quotes[id].ok) queueWrite([id]);
      fetchLinks([link], true);
    } catch (e) {
      err.textContent = e.user ? e.message : "Couldn't link those cells: " + e.message;
      err.classList.remove("hidden");
    }
  }

  function editLink(id) {
    const l = links.find((x) => x.id === id);
    if (!l) return;
    editingId = id;
    pending = { provider: l.provider, symbol: l.symbol, mic: l.mic, name: l.name, type: l.type, exchange: l.exchange };
    showPending(l.cells || {});
    $("add").scrollIntoView({ behavior: "smooth" });
  }

  async function removeLink(id) {
    const l = links.find((x) => x.id === id);
    if (!l) return;
    links = links.filter((x) => x.id !== id);
    delete quotes[id];
    saveLinks();
    render();
    if (hasNames()) {
      try {
        await Excel.run(async (ctx) => {
          for (const f of FIELDS) {
            const c = l.cells && l.cells[f];
            if (!c || !c.name) continue;
            const n = ctx.workbook.names.getItemOrNullObject(c.name);
            n.load("name");
            await ctx.sync();
            if (!n.isNullObject) n.delete();
          }
          await ctx.sync();
        });
      } catch (e) {
        /* ignore */
      }
    }
    queueWrite([]);
  }

  async function gotoLink(id) {
    const l = links.find((x) => x.id === id);
    if (!l) return;
    const first = FIELDS.map((f) => l.cells && l.cells[f]).find(Boolean);
    try {
      await Excel.run(async (ctx) => {
        let r;
        if (first) {
          r = rangeFor(ctx, first);
        } else {
          const row = links.indexOf(l) + 2;
          r = ctx.workbook.worksheets.getItem(SHEET).getRange(`A${row}:${LAST_COL}${row}`);
        }
        r.worksheet.activate();
        r.select();
        await ctx.sync();
      });
    } catch (e) {
      setStatus(`Can't find the cell for ${l.symbol} – it may have been deleted. Edit the link to fix it.`, true);
    }
  }

  function rangeFor(ctx, c) {
    if (c.name && hasNames()) return ctx.workbook.names.getItem(c.name).getRange();
    const p = SC.parseAddress(c.addr);
    return ctx.workbook.worksheets.getItem(p.sheet).getRange(p.cell);
  }

  /* =========================================================
   * List rendering, sorting, drag & drop
   * ======================================================= */

  function render() {
    const ul = $("links");
    $("count").textContent = links.length
      ? `${links.length} symbol${links.length > 1 ? "s" : ""} linked`
      : "No symbols linked yet";
    $("empty").classList.toggle("hidden", links.length > 0);

    ul.innerHTML = links
      .map((l) => {
        const q = quotes[l.id];
        const ok = q && q.ok;
        const pct = ok && q.pct != null ? q.pct : null;
        const cls = pct == null ? "" : pct > 0 ? "up" : pct < 0 ? "down" : "";
        const cells = FIELDS.filter((f) => l.cells && l.cells[f])
          .map((f) => `${FIELD_LABEL[f]} ${shortAddr(l.cells[f].addr)}`)
          .join(" · ");
        const name = l.name || (q && q.name) || "";
        return `<li draggable="true" data-id="${l.id}">
          <span class="grip" title="Drag to reorder">⋮⋮</span>
          <div class="l-main">
            <div class="l-row1">
              <span class="l-sym">${esc(l.symbol)}</span>
              <span class="l-price">${ok ? fmtNum(q.price) : "–"}</span>
              <span class="l-pct ${cls}">${pct == null ? "" : (pct > 0 ? "+" : "") + (pct * 100).toFixed(2) + "%"}</span>
            </div>
            <div class="l-row2"><span class="l-name" title="${esc(name)}">${esc(name || "\u00a0")}</span></div>
            <div class="l-cells">${esc(cells ? "→ " + cells : "StockConnector sheet only")}</div>
            ${q && !q.ok ? `<div class="l-err">${esc(q.error)}</div>` : ""}
            ${q && q.ok && q.staleError ? `<div class="l-err">Last update failed: ${esc(q.staleError)}</div>` : ""}
            ${l.broken ? `<div class="l-err">Linked cell missing – edit to fix</div>` : ""}
          </div>
          <div class="l-actions">
            <button data-act="goto" title="Go to linked cell">↗</button>
            <button data-act="edit" title="Change cells">✎</button>
            <button data-act="del" title="Remove">✕</button>
          </div>
        </li>`;
      })
      .join("");

    $("footer").textContent = lastUpdated
      ? `Last update ${new Date(lastUpdated).toLocaleTimeString()}` +
        (settings.autoRefresh ? "" : " · auto-refresh off")
      : "";
  }

  function shortAddr(addr) {
    return String(addr || "").replace(/\$/g, "");
  }

  function onListClick(e) {
    const btn = e.target.closest("button[data-act]");
    if (!btn) return;
    const id = btn.closest("li").dataset.id;
    const act = btn.dataset.act;
    if (act === "goto") gotoLink(id);
    else if (act === "edit") editLink(id);
    else if (act === "del") {
      // Office add-ins can't use confirm(); ask with a second click instead.
      if (btn.classList.contains("confirm")) return removeLink(id);
      btn.classList.add("confirm");
      btn.textContent = "Remove?";
      setTimeout(() => {
        btn.classList.remove("confirm");
        btn.textContent = "✕";
      }, 3000);
    }
  }

  function sortLinks(how) {
    if (!how) return;
    const q = (l) => quotes[l.id] || {};
    const val = {
      symbol: (l) => l.symbol.toUpperCase(),
      name: (l) => (l.name || q(l).name || "").toUpperCase(),
      "pct-desc": (l) => -(q(l).pct ?? -Infinity),
      "pct-asc": (l) => q(l).pct ?? Infinity,
      "price-desc": (l) => -(q(l).price ?? -Infinity),
    }[how];
    links.sort((a, b) => {
      const x = val(a), y = val(b);
      return x < y ? -1 : x > y ? 1 : 0;
    });
    saveLinks();
    render();
    queueWrite([]);
  }

  let dragId = null;
  function onDragStart(e) {
    const li = e.target.closest("li[data-id]");
    if (!li) return;
    dragId = li.dataset.id;
    li.classList.add("dragging");
    e.dataTransfer.effectAllowed = "move";
    e.dataTransfer.setData("text/plain", dragId);
  }
  function onDragOver(e) {
    const li = e.target.closest("li[data-id]");
    if (!li || !dragId) return;
    e.preventDefault();
    clearDropMarks();
    const r = li.getBoundingClientRect();
    li.classList.add(e.clientY < r.top + r.height / 2 ? "drop-before" : "drop-after");
  }
  function clearDropMarks() {
    $("links").querySelectorAll(".drop-before,.drop-after").forEach((x) => x.classList.remove("drop-before", "drop-after"));
  }
  function onDrop(e) {
    const li = e.target.closest("li[data-id]");
    if (!li || !dragId) return;
    e.preventDefault();
    const before = li.classList.contains("drop-before");
    const targetId = li.dataset.id;
    clearDropMarks();
    if (targetId === dragId) return;
    const moving = links.find((l) => l.id === dragId);
    links = links.filter((l) => l.id !== dragId);
    let at = links.findIndex((l) => l.id === targetId);
    if (!before) at += 1;
    links.splice(at, 0, moving);
    dragId = null;
    saveLinks();
    render();
    queueWrite([]);
  }

  /* =========================================================
   * Refreshing quotes
   * ======================================================= */

  function tick() {
    if (!settings.autoRefresh) return;
    for (const p of Object.keys(SC.PROVIDERS)) {
      if (!running[p] && Date.now() - lastRun[p] >= intervalFor(p)) runProvider(p, false);
    }
  }

  function refreshAll(manual) {
    for (const p of Object.keys(SC.PROVIDERS)) runProvider(p, manual);
  }

  function fetchLinks(subset, manual) {
    for (const p of Object.keys(SC.PROVIDERS)) {
      const mine = subset.filter((l) => l.provider === p);
      if (mine.length) runProvider(p, manual, mine);
    }
  }

  async function runProvider(p, manual, subset) {
    if (running[p]) return;
    const now = Date.now();
    const candidates = (subset || links).filter((l) => l.provider === p);
    const due = candidates.filter((l) => manual || SC.shouldRefresh(l, quotes[l.id], settings.marketHoursOnly, now));
    if (!subset) lastRun[p] = now;
    if (!due.length) return;

    const key = keyFor(p);
    if (!key) {
      due.forEach((l) => (quotes[l.id] = { ok: false, error: `No ${SC.PROVIDERS[p].label} API key (see Settings)` }));
      render();
      return;
    }

    // Deduplicate: several links can share a symbol.
    const groups = new Map();
    for (const l of due) {
      const k = l.symbol + "|" + (l.mic || "");
      if (!groups.has(k)) groups.set(k, { symbol: l.symbol, mic: l.mic || null, ids: [] });
      groups.get(k).ids.push(l.id);
    }

    running[p] = true;
    setBusy();
    try {
      await SC.PROVIDERS[p].quote([...groups.values()], key, fetchJson, limiters[p], (item, res) => {
        const fetchedAt = Date.now();
        for (const id of item.ids) {
          const prev = quotes[id];
          if (res.ok) quotes[id] = Object.assign({ fetchedAt }, res);
          // Keep the last good price if a single fetch fails, but show the error.
          else if (prev && prev.ok) quotes[id] = Object.assign({}, prev, { staleError: res.error });
          else quotes[id] = { ok: false, error: res.error, fetchedAt };
          const link = links.find((l) => l.id === id);
          if (res.ok && link && !link.name && res.name) {
            link.name = res.name;
            saveLinks();
          }
        }
        if (res.ok) lastUpdated = fetchedAt;
        queueWrite(res.ok ? item.ids : []);
      });
    } catch (e) {
      if (e.status === 429) setStatus(`${SC.PROVIDERS[p].label}: rate limit reached – will try again next cycle.`, true);
      else if (e.status === 401 || e.status === 403) setStatus(`${SC.PROVIDERS[p].label}: API key rejected.`, true, true);
      else setStatus(`${SC.PROVIDERS[p].label}: ${e.message}`, true);
    } finally {
      running[p] = false;
      setBusy();
      render();
    }
  }

  function setBusy() {
    $("btn-refresh").classList.toggle("spinning", running.finnhub || running.twelvedata);
  }

  async function fetchJson(url) {
    let r;
    try {
      r = await fetch(url, { cache: "no-store" });
    } catch (e) {
      throw new Error("Network error – are you online?");
    }
    let body = null;
    try {
      body = await r.json();
    } catch (e) {
      /* not JSON */
    }
    if (!r.ok) {
      const e = new Error((body && (body.error || body.message)) || `HTTP ${r.status}`);
      e.status = r.status;
      throw e;
    }
    return body;
  }

  /* =========================================================
   * Writing to Excel (serialised, batched)
   * ======================================================= */

  const writeSet = new Set();
  let writeTimer = null;
  let writeChain = Promise.resolve();

  function queueWrite(ids) {
    ids.forEach((id) => writeSet.add(id));
    clearTimeout(writeTimer);
    writeTimer = setTimeout(() => {
      const batch = [...writeSet];
      writeSet.clear();
      render();
      writeChain = writeChain
        .then(() => writeCells(batch))
        .then(() => writeSheet())
        .catch((e) => console.error("Stock Connector write failed", e));
    }, 300);
  }

  function targetsFor(ids) {
    const out = [];
    for (const id of ids) {
      const l = links.find((x) => x.id === id);
      const q = quotes[id];
      if (!l || !q || !q.ok) continue;
      for (const f of FIELDS) {
        const c = l.cells && l.cells[f];
        if (!c) continue;
        const v = f === "price" ? q.price : f === "pct" ? q.pct : q.change;
        if (v == null) continue;
        out.push({ l, f, c, v });
      }
    }
    return out;
  }

  async function writeCells(ids) {
    const targets = targetsFor(ids);
    if (!targets.length) return;
    let changed = false;
    try {
      // Fast path: everything in one round trip.
      await Excel.run(async (ctx) => {
        const rs = targets.map((t) => {
          const r = rangeFor(ctx, t.c);
          r.values = [[t.v]];
          r.load("address");
          return r;
        });
        await ctx.sync();
        rs.forEach((r, i) => {
          const t = targets[i];
          if (t.c.addr !== r.address) {
            t.c.addr = r.address; // follows the cell if rows/columns were inserted
            changed = true;
          }
          if (t.l.broken) {
            t.l.broken = false;
            changed = true;
          }
        });
      });
    } catch (e) {
      // Something is broken (deleted sheet/cell). Write one by one to isolate it.
      for (const t of targets) {
        try {
          await Excel.run(async (ctx) => {
            const r = rangeFor(ctx, t.c);
            r.values = [[t.v]];
            await ctx.sync();
          });
        } catch (err) {
          if (!t.l.broken) {
            t.l.broken = true;
            changed = true;
          }
        }
      }
    }
    if (changed) {
      saveLinks();
      render();
    }
  }

  async function writeSheet() {
    if (!settings.writeSheet) return;
    await Excel.run(async (ctx) => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name");
      await ctx.sync();
      let ws = wss.items.find((w) => w.name === SHEET);
      if (!ws) {
        ws = wss.add(SHEET);
        const h = ws.getRange(`A1:${LAST_COL}1`);
        h.values = [HEADERS];
        h.format.font.bold = true;
      }
      const used = ws.getUsedRange();
      used.load("rowCount");
      await ctx.sync();

      const rows = links.map((l) => {
        const q = quotes[l.id] || {};
        const has = q.ok || q.price != null;
        return [
          l.symbol,
          has ? q.price : "",
          has && q.pct != null ? q.pct : "",
          has && q.change != null ? q.change : "",
          l.name || q.name || "",
          q.currency || "",
          has && q.fetchedAt ? SC.toExcelDate(q.fetchedAt) : "",
          SC.PROVIDERS[l.provider] ? SC.PROVIDERS[l.provider].label : l.provider,
        ];
      });
      const n = rows.length;
      if (used.rowCount > n + 1) {
        ws.getRange(`A${n + 2}:${LAST_COL}${used.rowCount}`).clear("Contents");
      }
      if (n) {
        const body = ws.getRange(`A2:${LAST_COL}${n + 1}`);
        body.values = rows;
        ws.getRange(`C2:C${n + 1}`).numberFormat = rows.map(() => ["0.00%"]);
        ws.getRange(`D2:D${n + 1}`).numberFormat = rows.map(() => ["0.00"]);
        ws.getRange(`G2:G${n + 1}`).numberFormat = rows.map(() => ["yyyy-mm-dd hh:mm:ss"]);
      }
      await ctx.sync();
    });
  }

  // On open, read the StockConnector sheet so the pane shows the last known
  // prices immediately (and the sheet isn't blanked before the first fetch).
  async function seedFromSheet() {
    if (!links.length) return;
    await Excel.run(async (ctx) => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name");
      await ctx.sync();
      const ws = wss.items.find((w) => w.name === SHEET);
      if (!ws) return;
      const r = ws.getRange(`A2:${LAST_COL}${links.length + 1}`);
      r.load("values");
      await ctx.sync();
      const bySymbol = {};
      r.values.forEach((row) => {
        if (row[0] && typeof row[1] === "number") bySymbol[String(row[0])] = row;
      });
      for (const l of links) {
        const row = bySymbol[l.symbol];
        if (!row || quotes[l.id]) continue;
        quotes[l.id] = {
          ok: true,
          price: row[1],
          pct: typeof row[2] === "number" ? row[2] : null,
          change: typeof row[3] === "number" ? row[3] : null,
          name: row[4] || "",
          currency: row[5] || "",
          fetchedAt: typeof row[6] === "number" ? (row[6] - 25569) * 86400000 + new Date().getTimezoneOffset() * 60000 : 0,
          seeded: true,
        };
      }
    });
  }

  /* =========================================================
   * Utilities
   * ======================================================= */

  function newId() {
    return Math.random().toString(36).slice(2, 8) + Date.now().toString(36).slice(-4);
  }
  function userError(msg) {
    const e = new Error(msg);
    e.user = true;
    return e;
  }
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }
  function fmtNum(n) {
    if (n == null) return "–";
    const abs = Math.abs(n);
    const d = abs >= 10 ? 2 : 4;
    return n.toLocaleString(undefined, { minimumFractionDigits: d, maximumFractionDigits: d });
  }
})();
