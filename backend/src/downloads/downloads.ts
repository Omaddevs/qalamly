// Files downloaded from the landing, by device. The landing's nginx mirrors each request for a
// download to POST /downloads/hit/:file (deploy/nginx.conf) with the visitor's User-Agent, so direct
// links count as well as the buttons. No IP is kept: a visitor is a hash of the day, IP and
// User-Agent, only to count people apart from downloads.

import type { FastifyInstance } from "fastify";
import { z } from "zod";
import type { Db } from "../db.js";
import { nowIso } from "../db.js";
import { parseUa } from "../lib/client.js";
import { sha256 } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";

/** What a visitor downloads: the manifests, the Windows file and the file that removes it. */
export const DOWNLOAD_FILES = ["word", "excel", "win", "winRemove"] as const;
/** The Windows file at work: it fetches the manifests itself (curl or PowerShell). Not a download. */
export const WIN_RUN = "winRun";
/** The add-in's pane opened inside Word or Excel (the add-in's nginx mirrors taskpane.html). Not a download. */
export const OPEN = "open";
export const DEVICES = ["Windows", "macOS", "Linux", "ChromeOS", "iOS", "Android", "other"] as const;

type File = (typeof DOWNLOAD_FILES)[number] | typeof WIN_RUN | typeof OPEN;

// Link previews, crawlers and scripts other than the Windows file: not people downloading.
const BOT = /bot|crawl|spider|slurp|preview|facebookexternalhit|whatsapp|telegram|vkshare|headless|lighthouse|python|wget|go-http|okhttp|java\/|axios|node-fetch|undici|libwww|httpclient/i;
const SCRIPT = /^curl\/|WindowsPowerShell|PowerShell\//;

/** How a request for `file` counts, or null when it does not. */
export function classify(file: (typeof DOWNLOAD_FILES)[number], ua: string): { file: File; device: string; browser: string | null } | null {
  if (!ua || BOT.test(ua)) return null;
  if (SCRIPT.test(ua)) {
    // The Windows file fetches both manifests: the Word one stands for one run.
    return file === "word" ? { file: WIN_RUN, device: "Windows", browser: null } : null;
  }
  const { os, browser } = parseUa(ua);
  return { file, device: os && (DEVICES as readonly string[]).includes(os) ? os : "other", browser };
}

/** Office adds _host_Info ("Excel|Win32|16.00|en-US") to the pane's address; anything else is not a real opening. */
export function classifyOpen(hostInfo: string, ua: string): { file: File; device: string; browser: string | null } | null {
  if (!/^(Word|Excel|PowerPoint)\b/i.test(hostInfo) || !ua || BOT.test(ua) || SCRIPT.test(ua)) return null;
  const { os, browser } = parseUa(ua);
  return { file: OPEN, device: os && (DEVICES as readonly string[]).includes(os) ? os : "other", browser };
}

const DAY_MS = 24 * 3600_000;
const dayOf = (ms: number) => new Date(ms).toISOString().slice(0, 10);

export function recordDownload(db: Db, secret: string, file: (typeof DOWNLOAD_FILES)[number], ua: string, ip: string): boolean {
  return record(db, secret, classify(file, ua), ua, ip);
}

export function recordOpen(db: Db, secret: string, hostInfo: string, ua: string, ip: string): boolean {
  return record(db, secret, classifyOpen(hostInfo, ua), ua, ip);
}

function record(db: Db, secret: string, hit: { file: File; device: string; browser: string | null } | null, ua: string, ip: string): boolean {
  if (!hit) return false;
  const at = nowIso();
  const day = at.slice(0, 10);
  const visitor = sha256(`${secret}|${day}|${ip}|${ua}`).slice(0, 22);
  db.prepare("INSERT INTO downloads (at, day, file, device, browser, visitor) VALUES (?, ?, ?, ?, ?, ?)")
    .run(at, day, hit.file, hit.device, hit.browser, visitor);
  return true;
}

export interface DeviceRow {
  device: string;
  total: number;
  visitors: number;
  files: Record<string, number>;
}

/** The admin panel's figures for the last `days` days (UTC), and the same span before. */
export function downloadStats(db: Db, days: number) {
  const from = dayOf(Date.now() - (days - 1) * DAY_MS);
  const prevFrom = dayOf(Date.now() - (2 * days - 1) * DAY_MS);
  const today = dayOf(Date.now());
  const fileList = DOWNLOAD_FILES.map((f) => `'${f}'`).join(",");
  const one = <T>(sql: string, ...params: string[]) => db.prepare(sql).get(...params) as T;

  const sums = one<{ total: number; prev: number; today: number; all: number; runs: number; runsAll: number }>(`
    SELECT
      COALESCE(SUM(file IN (${fileList}) AND day >= ?1), 0) AS total,
      COALESCE(SUM(file IN (${fileList}) AND day >= ?2 AND day < ?1), 0) AS prev,
      COALESCE(SUM(file IN (${fileList}) AND day = ?3), 0) AS today,
      COALESCE(SUM(file IN (${fileList})), 0) AS "all",
      COALESCE(SUM(file = '${WIN_RUN}' AND day >= ?1), 0) AS runs,
      COALESCE(SUM(file = '${WIN_RUN}'), 0) AS runsAll
    FROM downloads`, from, prevFrom, today);
  const visitors = one<{ n: number }>(`SELECT COUNT(DISTINCT visitor) AS n FROM downloads WHERE file IN (${fileList}) AND day >= ?`, from).n;

  // From the site to an account, in people a day (the visitor hash changes daily). Steps can be
  // skipped: on a Mac or in the browser nothing runs the Windows file.
  const peopleOf = (where: string) => one<{ n: number }>(`SELECT COUNT(DISTINCT visitor) AS n FROM downloads WHERE ${where} AND day >= ?`, from).n;
  const funnel = {
    downloaded: visitors,
    onPhone: peopleOf(`file IN (${fileList}) AND device IN ('Android', 'iOS')`),
    installed: peopleOf(`file = '${WIN_RUN}'`),
    opened: peopleOf(`file = '${OPEN}'`),
    signedUp: one<{ n: number }>(`SELECT COUNT(*) AS n FROM users WHERE created_at >= ? AND COALESCE(signup_method, '') <> 'admin'`, from).n,
  };

  const byFile = db.prepare(`SELECT file, COUNT(*) AS n FROM downloads WHERE day >= ? GROUP BY file`).all(from) as { file: string; n: number }[];
  const files: Record<string, number> = Object.fromEntries([...DOWNLOAD_FILES, WIN_RUN].map((f) => [f, 0]));
  for (const r of byFile) files[r.file] = r.n;

  const cells = db.prepare(`SELECT device, file, COUNT(*) AS n FROM downloads WHERE day >= ? AND file <> '${OPEN}' GROUP BY device, file`).all(from) as { device: string; file: string; n: number }[];
  const people = new Map((db.prepare(`
    SELECT device, COUNT(DISTINCT visitor) AS n FROM downloads WHERE file IN (${fileList}) AND day >= ? GROUP BY device`)
    .all(from) as { device: string; n: number }[]).map((r) => [r.device, r.n]));
  const rows = new Map<string, DeviceRow>();
  for (const c of cells) {
    const row = rows.get(c.device) ?? { device: c.device, total: 0, visitors: people.get(c.device) ?? 0, files: {} };
    row.files[c.file] = c.n;
    if (c.file !== WIN_RUN) row.total += c.n;
    rows.set(c.device, row);
  }
  const devices = [...rows.values()].sort((a, b) => b.total - a.total || DEVICES.indexOf(a.device as never) - DEVICES.indexOf(b.device as never));

  const perDay = new Map((db.prepare(`
    SELECT day, COUNT(*) AS n FROM downloads WHERE file IN (${fileList}) AND day >= ? GROUP BY day`)
    .all(from) as { day: string; n: number }[]).map((r) => [r.day, r.n]));
  const series: { day: string; value: number }[] = [];
  for (let i = days - 1; i >= 0; i--) {
    const day = dayOf(Date.now() - i * DAY_MS);
    series.push({ day, value: perDay.get(day) ?? 0 });
  }

  return {
    days,
    total: sums.total, prevTotal: sums.prev, today: sums.today, allTime: sums.all, visitors,
    runs: sums.runs, runsAllTime: sums.runsAll,
    files, devices, series, funnel,
  };
}

export async function downloadRoutes(app: FastifyInstance, s: Services): Promise<void> {
  // Called by the landing's nginx (a mirror of the download), never by a page.
  app.post<{ Params: { file: string } }>("/downloads/hit/:file", { config: { rateLimit: { max: 30, timeWindow: "1 minute" } } }, async (req, reply) => {
    const { file } = parseBody(z.object({ file: z.enum(DOWNLOAD_FILES) }), req.params);
    const ua = String(req.headers["user-agent"] ?? "").slice(0, 400);
    recordDownload(s.db, s.config.JWT_SECRET, file, ua, req.ip);
    return reply.code(204).send();
  });

  // Called by the add-in's nginx (a mirror of taskpane.html), with Office's _host_Info in a header.
  app.post("/downloads/open", { config: { rateLimit: { max: 30, timeWindow: "1 minute" } } }, async (req, reply) => {
    const ua = String(req.headers["user-agent"] ?? "").slice(0, 400);
    recordOpen(s.db, s.config.JWT_SECRET, String(req.headers["x-host-info"] ?? "").slice(0, 100), ua, req.ip);
    return reply.code(204).send();
  });
}
