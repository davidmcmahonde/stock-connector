const test = require("node:test");
const assert = require("node:assert/strict");
const SC = require("../src/core.js");

test("parseAddress / formatAddress", () => {
  assert.deepEqual(SC.parseAddress("Sheet1!$B$2"), { sheet: "Sheet1", cell: "B2" });
  assert.deepEqual(SC.parseAddress("'My ''Pf'' 2027'!c10"), { sheet: "My 'Pf' 2027", cell: "C10" });
  assert.deepEqual(SC.parseAddress("d4"), { sheet: null, cell: "D4" });
  assert.equal(SC.formatAddress("My 'Pf'", "B2"), "'My ''Pf'''!B2");
  assert.equal(SC.formatAddress("Sheet1", "$B$2"), "Sheet1!B2");
  assert.ok(SC.isValidCell("XFD1048576"));
  assert.ok(!SC.isValidCell("B2:C3"));
  assert.ok(!SC.isValidCell("B0"));
});

test("usMarketOpen", () => {
  // Mon 14 Dec 2026: 15:00 UTC = 10:00 New York (EST)
  assert.equal(SC.usMarketOpen(new Date("2026-12-14T15:00:00Z")), true);
  assert.equal(SC.usMarketOpen(new Date("2026-12-14T14:00:00Z")), false); // 09:00 NY
  assert.equal(SC.usMarketOpen(new Date("2026-12-14T21:03:00Z")), true); // 16:03 grace
  assert.equal(SC.usMarketOpen(new Date("2026-12-14T21:10:00Z")), false);
  assert.equal(SC.usMarketOpen(new Date("2026-12-12T15:00:00Z")), false); // Saturday
  // Summer time: 13:30 UTC = 09:30 EDT
  assert.equal(SC.usMarketOpen(new Date("2027-06-14T13:30:00Z")), true);
});

test("shouldRefresh", () => {
  const sat = Date.parse("2026-12-12T15:00:00Z");
  const fin = { provider: "finnhub", symbol: "AAPL" };
  assert.equal(SC.shouldRefresh(fin, null, true, sat), false);
  assert.equal(SC.shouldRefresh(fin, null, false, sat), true);
  assert.equal(SC.shouldRefresh({ provider: "finnhub", symbol: "BINANCE:BTCUSDT" }, null, true, sat), true);
  const td = { provider: "twelvedata", symbol: "SAP", mic: "XETR" };
  assert.equal(SC.shouldRefresh(td, null, true, sat), true); // unknown -> fetch once
  const closed = { ok: true, marketOpen: false, fetchedAt: sat - 5 * 60000 };
  assert.equal(SC.shouldRefresh(td, closed, true, sat), false);
  assert.equal(SC.shouldRefresh(td, { ...closed, fetchedAt: sat - 31 * 60000 }, true, sat), true);
  assert.equal(SC.shouldRefresh({ provider: "twelvedata", symbol: "EUR/USD" }, closed, true, sat), true);
});

test("RateLimiter waits once the per-minute budget is spent", async () => {
  let t = 0;
  const waits = [];
  const rl = new SC.RateLimiter(3, {
    minGapMs: 0,
    now: () => t,
    sleep: async (ms) => {
      waits.push(ms);
      t += ms;
    },
  });
  await rl.take(1);
  await rl.take(1);
  await rl.take(1);
  assert.equal(waits.length, 0);
  await rl.take(1);
  assert.equal(waits.length, 1);
  assert.ok(t >= 60000, "4th call must wait for the window");
  await rl.take(5); // clamped to 3
  assert.ok(t >= 120000);
});

function mockFetch(routes) {
  const calls = [];
  const fn = async (url) => {
    calls.push(url);
    for (const [re, body] of routes) {
      if (re.test(url)) {
        if (body instanceof Error) throw body;
        return typeof body === "function" ? body(url) : body;
      }
    }
    throw new Error("unexpected " + url);
  };
  fn.calls = calls;
  return fn;
}
const freeLimiter = () => new SC.RateLimiter(1000, { minGapMs: 0, sleep: async () => {} });

test("Finnhub quote + search", async () => {
  const f = mockFetch([
    [/quote\?symbol=AAPL/, { c: 250.5, d: 2.5, dp: 1.008, h: 0, l: 0, o: 0, pc: 248, t: 1765000000 }],
    [/quote\?symbol=NOPE/, { c: 0, d: null, dp: null, h: 0, l: 0, o: 0, pc: 0, t: 0 }],
    [/search\?q=apple/, { count: 1, result: [{ description: "APPLE INC", displaySymbol: "AAPL", symbol: "AAPL", type: "Common Stock" }] }],
  ]);
  const out = {};
  await SC.PROVIDERS.finnhub.quote([{ symbol: "AAPL" }, { symbol: "NOPE" }], "k", f, freeLimiter(), (i, r) => (out[i.symbol] = r));
  assert.equal(out.AAPL.price, 250.5);
  assert.ok(Math.abs(out.AAPL.pct - 0.01008) < 1e-9);
  assert.equal(out.NOPE.ok, false);
  const s = await SC.PROVIDERS.finnhub.search("apple", "k", f);
  assert.equal(s[0].symbol, "AAPL");
  assert.ok(f.calls[2].includes("exchange=US"));
});

test("Finnhub 429 aborts the cycle", async () => {
  const e = new Error("limit");
  e.status = 429;
  const f = mockFetch([[/quote/, e]]);
  await assert.rejects(SC.PROVIDERS.finnhub.quote([{ symbol: "AAPL" }], "k", f, freeLimiter(), () => {}), /limit/);
});

test("Twelve Data batch, single-with-mic and errors", async () => {
  const f = mockFetch([
    [
      /quote\?symbol=AAPL,EUR%2FUSD,BAD&/,
      {
        AAPL: { symbol: "AAPL", name: "Apple Inc", currency: "USD", close: "250.10", change: "1.10", percent_change: "0.44177", is_market_open: false },
        "EUR/USD": { symbol: "EUR/USD", name: "Euro / US Dollar", currency: "USD", close: "1.0845", change: "-0.002", percent_change: "-0.1840", is_market_open: true },
        BAD: { code: 404, message: "symbol not found", status: "error" },
      },
    ],
    [/quote\?symbol=SAP&mic_code=XETR/, { symbol: "SAP", name: "SAP SE", currency: "EUR", close: "231.40", change: "-3.2", percent_change: "-1.364", is_market_open: true }],
  ]);
  const out = {};
  await SC.PROVIDERS.twelvedata.quote(
    [{ symbol: "AAPL" }, { symbol: "EUR/USD" }, { symbol: "BAD" }, { symbol: "SAP", mic: "XETR" }],
    "k",
    f,
    freeLimiter(),
    (i, r) => (out[i.symbol] = r)
  );
  assert.equal(out.AAPL.price, 250.1);
  assert.equal(out.AAPL.marketOpen, false);
  assert.ok(Math.abs(out["EUR/USD"].pct + 0.00184) < 1e-9);
  assert.equal(out.BAD.ok, false);
  assert.equal(out.SAP.currency, "EUR");
  assert.equal(f.calls.length, 2);
});

test("Twelve Data chunks batches by credits per minute", async () => {
  const f = mockFetch([[/quote/, (url) => {
    const syms = decodeURIComponent(url.match(/symbol=([^&]+)/)[1]).split(",");
    if (syms.length === 1) return { close: "1", percent_change: "0" };
    return Object.fromEntries(syms.map((s) => [s, { close: "1", percent_change: "0" }]));
  }]]);
  const rl = new SC.RateLimiter(8, { minGapMs: 0, sleep: async () => {} });
  rl.now = (() => { let t = 0; rl.sleep = async (ms) => { t += ms; }; return () => t; })();
  const items = Array.from({ length: 19 }, (_, i) => ({ symbol: "S" + i }));
  let n = 0;
  await SC.PROVIDERS.twelvedata.quote(items, "k", f, rl, (i, r) => r.ok && n++);
  assert.equal(n, 19);
  assert.equal(f.calls.length, 3); // 8 + 8 + 3
});

test("Twelve Data body-level 429 and bad key", async () => {
  const f429 = mockFetch([[/quote/, { code: 429, message: "You have run out of API credits", status: "error" }]]);
  await assert.rejects(SC.PROVIDERS.twelvedata.quote([{ symbol: "A" }, { symbol: "B" }], "k", f429, freeLimiter(), () => {}), /credits/);
  const fKey = mockFetch([[/quote/, { code: 401, message: "apikey is incorrect", status: "error" }]]);
  const out = [];
  await SC.PROVIDERS.twelvedata.quote([{ symbol: "A" }, { symbol: "B" }], "k", fKey, freeLimiter(), (i, r) => out.push(r));
  assert.equal(out.length, 2);
  assert.ok(out.every((r) => !r.ok && /apikey/.test(r.error)));
});

test("Twelve Data search drops MIC for US listings", async () => {
  const f = mockFetch([[/symbol_search/, { data: [
    { symbol: "AAPL", instrument_name: "Apple Inc", exchange: "NASDAQ", mic_code: "XNGS", country: "United States", instrument_type: "Common Stock" },
    { symbol: "SAP", instrument_name: "SAP SE", exchange: "XETR", mic_code: "XETR", country: "Germany", instrument_type: "Common Stock" },
  ] }]]);
  const r = await SC.PROVIDERS.twelvedata.search("x", "k", f);
  assert.equal(r[0].mic, null);
  assert.equal(r[1].mic, "XETR");
});

test("toExcelDate round-trips a known date", () => {
  const ms = new Date(2026, 11, 14, 12, 0, 0).getTime(); // local noon
  const serial = SC.toExcelDate(ms);
  assert.ok(Math.abs(serial - 46370.5) < 1e-6, serial); // 2026-12-14 = 46370
});
