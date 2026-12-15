// Rebuild ribbon icons from the official qalam ai favicon (same file as the web app):
//   node scripts/render-icons.mjs assets-src/brand/qalam-favicon.svg public/assets 16 32 64 80 128
// Needs Google Chrome installed (renders the SVG headlessly).
// Render an SVG to transparent PNGs at exact sizes with headless Chrome (CDP).
import { spawn } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
const [svgPath, outDir, ...sizes] = process.argv.slice(2);
const svg = readFileSync(svgPath, "utf8");
const port = 9334;
const chrome = spawn("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  ["--headless=new", "--disable-gpu", `--remote-debugging-port=${port}`, `--user-data-dir=${process.env.PROFILE ?? "/tmp/qalam-icon-render"}`, "about:blank"], { stdio: "ignore" });
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
let target;
for (let i = 0; i < 50 && !target; i++) { await sleep(200); try { target = (await (await fetch(`http://127.0.0.1:${port}/json`)).json()).find((t) => t.type === "page"); } catch {} }
const ws = new WebSocket(target.webSocketDebuggerUrl);
await new Promise((r) => ws.addEventListener("open", r));
let id = 0; const pending = new Map();
ws.addEventListener("message", (e) => { const m = JSON.parse(e.data); if (m.id && pending.has(m.id)) { pending.get(m.id)(m); pending.delete(m.id); } });
const send = (method, params = {}) => new Promise((r) => { const i = ++id; pending.set(i, r); ws.send(JSON.stringify({ id: i, method, params })); });
await send("Page.enable");
await send("Emulation.setDefaultBackgroundColorOverride", { color: { r: 0, g: 0, b: 0, a: 0 } });
for (const s of sizes.map(Number)) {
  await send("Emulation.setDeviceMetricsOverride", { width: s, height: s, deviceScaleFactor: 1, mobile: false });
  const html = `<html><body style="margin:0;background:transparent">${svg.replace("<svg ", `<svg width="${s}" height="${s}" `)}</body></html>`;
  await send("Page.navigate", { url: "data:text/html;base64," + Buffer.from(html).toString("base64") });
  await sleep(400);
  const shot = await send("Page.captureScreenshot", { format: "png", clip: { x: 0, y: 0, width: s, height: s, scale: 1 } });
  writeFileSync(`${outDir}/icon-${s}.png`, Buffer.from(shot.result.data, "base64"));
}
ws.close(); chrome.kill(); console.log("rendered", sizes.join(","));
