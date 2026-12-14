# Stock Connector for Excel

A self-hosted Excel add-in that links live stock, ETF, currency, crypto and metal prices to cells and keeps them up to date. 

- Search by ticker or company name, then choose the cells for **price**, **% change** and **change**. Select a cell first and the price lands there, with % change in the next cell to the right.
- Values refresh automatically on an interval you set, optionally only while markets are open.
- Linked cells are tracked with named ranges, so they follow the data when you insert rows or columns.
- You can sort the list, drag to reorder it, and use ↗ to jump to a linked cell.
- A **StockConnector** sheet lists every symbol (Symbol, Price, Change %, Change, Name, Currency, Updated, Source), so you can use `=VLOOKUP("AAPL",StockConnector!A:C,2,FALSE)` anywhere.
- It works in Excel for Windows, Mac and the web (Excel 2016 or newer / Microsoft 365).

## 1. Get free API keys

| Provider | Good for | Free limits |
|---|---|---|
| [Finnhub](https://finnhub.io/register) | US stocks & ETFs (real time), crypto as `BINANCE:BTCUSDT` | ~60 calls/min |
| [Twelve Data](https://twelvedata.com/register) | International stocks (e.g. SAP on XETRA), `EUR/USD`, `BTC/USD`, gold `XAU/USD` | 8 credits/min, 800/day |

You can use one or both. Keys are entered in the add-in's Settings (⚙) and saved on your computer, not in the workbook.

> On Twelve Data's free plan, keep the refresh interval at about 15 minutes. Settings shows an estimate of how many credits a day you'll use. Both free plans are for personal, non-commercial use.

## 2. Host the files

Excel loads add-ins from an **https** address. There are two ways to provide one.

### Option A: run it on your own computer (quickest)

Requires [Node.js](https://nodejs.org) 18+.

```bash
npm install
npm run certs        # one-time: creates and trusts a localhost HTTPS certificate
npm start            # macOS/Linux  (on Windows: npm run start:win)
```

The add-in is now served at `https://localhost:3000`. It only works while this is running.

### Option B: host it permanently (e.g. GitHub Pages)

1. Push this folder to a GitHub repo and enable **Settings → Pages** (deploy from the main branch).
2. Point the manifest at your site:
   ```bash
   npm run set-url -- https://<your-user>.github.io/<repo>
   ```
3. Commit the updated `manifest.xml`.

Any static HTTPS host works (Netlify, Azure Static Web Apps, your own server). There's no build step.

## 3. Load it into Excel (sideload)

**Excel on the web:** Home → Add-ins → More Add-ins → *My Add-ins* → **Upload My Add-in** → choose `manifest.xml`.

**Windows:**
- The easiest way is `npm run sideload`, which registers the manifest and opens Excel.
- Or use a shared-folder catalog: share a folder that contains `manifest.xml`, add its `\\computer\share` path under File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs (tick *Show in Menu*), restart Excel, then Insert → My Add-ins → **Shared Folder**.

**Mac:** copy `manifest.xml` to
`~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create the `wef` folder if it doesn't exist), restart Excel, then Insert → My Add-ins.

A **Stock Connector** button then appears on the Home tab.

## Using it

1. Open the pane and add your API key(s) under ⚙.
2. Click the cell where a price should go.
3. Type a ticker or name, pick a result and press **Link**. Edit the target cells first if you want them somewhere else, or clear a field to skip it.
4. The pane opens automatically next time you open the workbook. Prices refresh only while the pane is open, which is how Office add-ins work.

Tips:
- Choose Finnhub or Twelve Data in the dropdown next to the search box before you search. Each link remembers its provider.
- If you type a symbol directly and press Enter, it's linked as typed. Use this for symbols search doesn't find, like `BINANCE:ETHUSDT` or `XAG/USD`.
- If a linked cell has been deleted, it shows “Linked cell missing”. Click ✎ to choose a new cell.

## Files

```
manifest.xml          Add-in manifest (Home tab button → task pane)
src/taskpane.html|css|js  The task pane UI and Excel logic
src/core.js           Providers, rate limiting, market hours (no Office dependency)
src/commands.html     Required ribbon function file
src/help.html         Help page linked from the manifest
assets/               Icons
scripts/set-url.js    Rewrites manifest URLs for a new host
test/                 Unit tests: npm test
```

## Adding another data provider

Add an object to `PROVIDERS` in `src/core.js` with `search(q, key, fetchJson)` and `quote(items, key, fetchJson, limiter, onResult)`, plus an option in the provider dropdown and a key field in Settings. The provider's API must allow browser (CORS) requests.
