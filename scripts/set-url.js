#!/usr/bin/env node
// Point every URL in manifest.xml at a new base, e.g.
//   npm run set-url -- https://yourname.github.io/stock-connector
const fs = require("fs");
const path = require("path");

const base = (process.argv[2] || "").replace(/\/+$/, "");
if (!/^https:\/\/[^\s]+$/.test(base)) {
  console.error("Usage: npm run set-url -- https://your-host/path   (must be https)");
  process.exit(1);
}
const file = path.join(__dirname, "..", "manifest.xml");
const xml = fs.readFileSync(file, "utf8");
const out = xml.replace(/https:\/\/[^"<\s]+?(?=\/(assets|src)\/)/g, base);
fs.writeFileSync(file, out);
console.log(`manifest.xml now points at ${base}`);
