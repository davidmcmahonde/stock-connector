/*
 * Stock Connector – core logic (no Office dependencies).
 * Loaded by the task pane in the browser and by the Node tests.
 */
(function (root) {
  "use strict";

  const enc = encodeURIComponent;

  /* ---------- Cell addresses ---------- */

  // "Sheet1!B2", "'My Sheet'!$B$2", "B2" -> { sheet, cell }
  function parseAddress(addr) {
    const s = String(addr || "").trim();
    const i = s.lastIndexOf("!");
    if (i < 0) return { sheet: null, cell: s.replace(/\$/g, "").toUpperCase() };
    let sheet = s.slice(0, i);
    if (sheet.length > 1 && sheet.startsWith("'") && sheet.endsWith("'")) {
      sheet = sheet.slice(1, -1).replace(/''/g, "'");
    }
    return { sheet, cell: s.slice(i + 1).replace(/\$/g, "").toUpperCase() };
  }

  function formatAddress(sheet, cell) {
    const needsQuote = /[^A-Za-z0-9_]/.test(sheet) || /^\d/.test(sheet);
    const sh = needsQuote ? "'" + sheet.replace(/'/g, "''") + "'" : sheet;
    return sh + "!" + String(cell).replace(/\$/g, "");
  }

  function isValidCell(cell) {
    return /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(String(cell || ""));
  }

  /* ---------- Market hours ---------- */

  // Regular NYSE/NASDAQ session (9:30–16:00 New York time, Mon–Fri) plus a
  // 5-minute grace period so the closing price is captured. Holidays are not
  // modelled – on a holiday it simply re-fetches an unchanged price.
  function usMarketOpen(now) {
    const fmt = new Intl.DateTimeFormat("en-US", {
      timeZone: "America/New_York",
      weekday: "short",
      hour: "numeric",
      minute: "numeric",
      hourCycle: "h23",
    });
    const p = {};
    fmt.formatToParts(now || new Date()).forEach((x) => (p[x.type] = x.value));
    if (p.weekday === "Sat" || p.weekday === "Sun") return false;
    const mins = (parseInt(p.hour, 10) % 24) * 60 + parseInt(p.minute, 10);
    return mins >= 9 * 60 + 30 && mins < 16 * 60 + 5;
  }

  function isAlwaysOpen(link) {
    // Finnhub crypto symbols look like "BINANCE:BTCUSDT";
    // Twelve Data forex/crypto/metals look like "EUR/USD", "BTC/USD", "XAU/USD".
    const s = String(link.symbol || "");
    if (link.provider === "finnhub") return s.includes(":");
    return s.includes("/");
  }

  const CLOSED_RECHECK_MS = 30 * 60 * 1000;

  // Should this link be fetched on an automatic refresh?
  function shouldRefresh(link, lastQuote, marketHoursOnly, nowMs) {
    if (!marketHoursOnly) return true;
    if (isAlwaysOpen(link)) return true;
    if (link.provider === "finnhub") return usMarketOpen(new Date(nowMs));
    // Twelve Data tells us per instrument whether its exchange is open.
    // If it was closed last time, only re-check every 30 minutes.
    if (lastQuote && lastQuote.ok && lastQuote.marketOpen === false) {
      return nowMs - (lastQuote.fetchedAt || 0) >= CLOSED_RECHECK_MS;
    }
    return true;
  }

  /* ---------- Rate limiting ---------- */

  class RateLimiter {
    constructor(perMinute, opts) {
      opts = opts || {};
      this.perMinute = Math.max(1, perMinute | 0);
      this.minGapMs = opts.minGapMs == null ? 120 : opts.minGapMs;
      this.now = opts.now || (() => Date.now());
      this.sleep = opts.sleep || ((ms) => new Promise((r) => setTimeout(r, ms)));
      this.log = [];
      this.last = 0;
    }
    setLimit(n) {
      this.perMinute = Math.max(1, n | 0);
    }
    async take(k) {
      k = Math.max(1, Math.min(k | 0, this.perMinute));
      for (;;) {
        const t = this.now();
        this.log = this.log.filter((x) => t - x < 60000);
        const gap = this.last + this.minGapMs - t;
        if (this.log.length + k <= this.perMinute && gap <= 0) {
          for (let i = 0; i < k; i++) this.log.push(t);
          this.last = t;
          return;
        }
        let wait = gap > 0 ? gap : 0;
        if (this.log.length + k > this.perMinute) {
          const need = this.log.length + k - this.perMinute; // entries that must expire
          wait = Math.max(wait, 60000 - (t - this.log[need - 1]) + 50);
        }
        await this.sleep(wait);
      }
    }
  }

  /* ---------- Helpers ---------- */

  function num(v) {
    if (v === null || v === undefined || v === "") return null;
    const n = typeof v === "number" ? v : parseFloat(v);
    return Number.isFinite(n) ? n : null;
  }

  function chunk(arr, size) {
    const out = [];
    for (let i = 0; i < arr.length; i += size) out.push(arr.slice(i, i + size));
    return out;
  }

  function rateError(msg) {
    const e = new Error(msg || "API rate limit reached");
    e.status = 429;
    return e;
  }

  /* ---------- Finnhub ---------- */

  function parseFinnhubQuote(d) {
    if (!d || typeof d.c !== "number") {
      return { ok: false, error: (d && d.error) || "No data" };
    }
    if (d.c === 0 && !d.t) return { ok: false, error: "Unknown symbol" };
    return {
      ok: true,
      price: d.c,
      change: num(d.d),
      pct: num(d.dp) == null ? null : num(d.dp) / 100,
      currency: "USD",
      marketOpen: null,
      time: d.t ? d.t * 1000 : null,
    };
  }

  const finnhub = {
    id: "finnhub",
    label: "Finnhub",
    keyUrl: "https://finnhub.io/register",
    defaultPerMin: 60,
    defaultIntervalSec: 60,
    async search(q, key, fetchJson) {
      const d = await fetchJson(
        `https://finnhub.io/api/v1/search?q=${enc(q)}&exchange=US&token=${enc(key)}`
      );
      return (d && d.result ? d.result : []).slice(0, 15).map((r) => ({
        symbol: r.symbol,
        name: r.description || "",
        type: r.type || "",
        exchange: "US",
        mic: null,
      }));
    },
    // items: [{symbol, mic}] (deduplicated); onResult(item, result)
    async quote(items, key, fetchJson, limiter, onResult) {
      for (const it of items) {
        await limiter.take(1);
        let res;
        try {
          const d = await fetchJson(
            `https://finnhub.io/api/v1/quote?symbol=${enc(it.symbol)}&token=${enc(key)}`
          );
          res = parseFinnhubQuote(d);
        } catch (e) {
          if (e.status === 429) throw e;
          res = { ok: false, error: e.message || "Request failed" };
        }
        onResult(it, res);
      }
    },
  };

  /* ---------- Twelve Data ---------- */

  function parseTwelveQuote(q) {
    if (!q) return { ok: false, error: "No data" };
    if (q.code === 429) throw rateError(q.message);
    if (q.status === "error") return { ok: false, error: q.message || "Error" };
    const price = num(q.close);
    if (price == null) return { ok: false, error: "No price" };
    const pct = num(q.percent_change);
    const ts = num(q.last_quote_at) || num(q.timestamp);
    return {
      ok: true,
      price,
      change: num(q.change),
      pct: pct == null ? null : pct / 100,
      currency: q.currency || "",
      name: q.name || "",
      marketOpen: typeof q.is_market_open === "boolean" ? q.is_market_open : null,
      time: ts ? ts * 1000 : null,
    };
  }

  const twelvedata = {
    id: "twelvedata",
    label: "Twelve Data",
    keyUrl: "https://twelvedata.com/register",
    defaultPerMin: 8,
    defaultIntervalSec: 900,
    async search(q, key, fetchJson) {
      const d = await fetchJson(
        `https://api.twelvedata.com/symbol_search?symbol=${enc(q)}&outputsize=15&apikey=${enc(key)}`
      );
      return (d && d.data ? d.data : []).map((r) => ({
        symbol: r.symbol,
        name: r.instrument_name || "",
        type: r.instrument_type || "",
        exchange: r.exchange || "",
        country: r.country || "",
        currency: r.currency || "",
        // US listings resolve fine without an exchange code and can be batched.
        mic: r.country === "United States" ? null : r.mic_code || null,
      }));
    },
    async quote(items, key, fetchJson, limiter, onResult) {
      const batchable = items.filter((i) => !i.mic);
      const single = items.filter((i) => i.mic);
      const size = Math.max(1, Math.min(limiter.perMinute, 120));

      for (const c of chunk(batchable, size)) {
        await limiter.take(c.length);
        let d;
        try {
          d = await fetchJson(
            `https://api.twelvedata.com/quote?symbol=${c.map((i) => enc(i.symbol)).join(",")}&apikey=${enc(key)}`
          );
        } catch (e) {
          if (e.status === 429) throw e;
          c.forEach((i) => onResult(i, { ok: false, error: e.message || "Request failed" }));
          continue;
        }
        if (d && d.code === 429) throw rateError(d.message);
        if (c.length === 1) {
          onResult(c[0], parseTwelveQuote(d));
        } else if (d && d.status === "error" && !(c[0].symbol in d)) {
          c.forEach((i) => onResult(i, { ok: false, error: d.message || "Error" }));
        } else {
          c.forEach((i) => onResult(i, parseTwelveQuote(d && d[i.symbol])));
        }
      }

      for (const it of single) {
        await limiter.take(1);
        let res;
        try {
          const d = await fetchJson(
            `https://api.twelvedata.com/quote?symbol=${enc(it.symbol)}&mic_code=${enc(it.mic)}&apikey=${enc(key)}`
          );
          res = parseTwelveQuote(d);
        } catch (e) {
          if (e.status === 429) throw e;
          res = { ok: false, error: e.message || "Request failed" };
        }
        onResult(it, res);
      }
    },
  };

  const PROVIDERS = { finnhub, twelvedata };

  // Rough credits per day an automatic refresh schedule will use.
  function estimateDailyCalls(symbolCount, intervalSec, hoursPerDay) {
    if (!symbolCount || !intervalSec) return 0;
    return Math.round(symbolCount * ((hoursPerDay * 3600) / intervalSec));
  }

  // JS timestamp (ms) -> Excel serial date in local time
  function toExcelDate(ms) {
    const d = new Date(ms);
    return (ms - d.getTimezoneOffset() * 60000) / 86400000 + 25569;
  }

  const api = {
    parseAddress,
    formatAddress,
    isValidCell,
    usMarketOpen,
    isAlwaysOpen,
    shouldRefresh,
    RateLimiter,
    PROVIDERS,
    parseFinnhubQuote,
    parseTwelveQuote,
    estimateDailyCalls,
    toExcelDate,
    chunk,
  };

  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.SC = api;
})(typeof self !== "undefined" ? self : this);
