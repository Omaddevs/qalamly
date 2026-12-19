// Tells Bing and Yandex (IndexNow) that the site's pages changed: node scripts/indexnow.mjs
// Run after a deploy, once https://qalamly.uz/<key>.txt is live. It reads the addresses from dist-site/sitemap.xml.

import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const KEY = /const INDEXNOW_KEY = "(\w+)"/.exec(readFileSync(join(ROOT, "scripts/build-site.mjs"), "utf8"))[1];
const urlList = [...readFileSync(join(ROOT, "dist-site/sitemap.xml"), "utf8").matchAll(/<loc>([^<]+)<\/loc>/g)].map((m) => m[1]);
const body = JSON.stringify({ host: "qalamly.uz", key: KEY, keyLocation: `https://qalamly.uz/${KEY}.txt`, urlList });

for (const api of ["https://api.indexnow.org/indexnow", "https://yandex.com/indexnow"]) {
  const r = await fetch(api, { method: "POST", headers: { "Content-Type": "application/json; charset=utf-8" }, body });
  console.log(`${api}: ${r.status} ${r.status < 300 ? "ok" : await r.text()}`);
}
