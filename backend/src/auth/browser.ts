// Google sign-in in the user's own browser. Office's dialog window has no cookies of Chrome or
// Safari, so the Google accounts saved there don't show up in it. This flow uses the real browser:
//  1. The pane: POST /auth/browser/start → { id, secret, code, url, expiresAt }. It opens `url` in
//     the browser and shows `code`.
//  2. The browser: GET /auth/browser/:id shows the same code and a Google button, which runs
//     /auth/google?browser=<id> (google.ts). Its callback marks the request done for that account.
//  3. The pane: POST /auth/browser/:id/status { secret } every 2 s → pending | done | failed | expired,
//     then POST /auth/browser/:id/finish { secret } → { accessToken, user }, with the refresh cookie
//     set in the pane (the session belongs to the pane, not to the browser).
// The secret never leaves the pane, so a person who only has the link can't take the session. The
// code on both screens lets the user see that the page belongs to their own pane.

import { randomInt } from "node:crypto";
import type { FastifyInstance, FastifyReply } from "fastify";
import { z } from "zod";
import { isoIn, nowIso, tx } from "../db.js";
import { AppError, errorMessage, type ErrorCode, type Lang } from "../errors.js";
import { randomId, safeEqual, sha256 } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { AUTH_RATE_LIMIT, signIn } from "./routes.js";

const REQUEST_TTL_MS = 10 * 60_000;

type Status = "pending" | "done" | "failed" | "used" | "expired";

interface BrowserRow {
  id: string;
  secret_hash: string;
  code: string;
  lang: string;
  status: Status;
  user_id: string | null;
  error_code: string | null;
  expires_at: string;
}

const asLang = (v: unknown): Lang => (v === "en" || v === "ru" ? v : "uz");

/** The request, with its status brought up to date; undefined if there is none. */
function load(s: Services, id: string): BrowserRow | undefined {
  const row = s.db.prepare("SELECT * FROM browser_requests WHERE id = ?").get(id) as BrowserRow | undefined;
  if (row && (row.status === "pending" || row.status === "done") && row.expires_at < nowIso()) {
    s.db.prepare("UPDATE browser_requests SET status = 'expired' WHERE id = ?").run(id);
    return { ...row, status: "expired" };
  }
  return row;
}

/** A request still waiting for Google, or null. */
export function pendingBrowserRequest(s: Services, id: string): BrowserRow | null {
  const row = load(s, id);
  return row && row.status === "pending" ? row : null;
}

/** Google has said who this is: the pane may now finish the sign-in. */
export function browserDone(s: Services, id: string, userId: string): boolean {
  const r = s.db.prepare("UPDATE browser_requests SET status = 'done', user_id = ? WHERE id = ? AND status = 'pending' AND expires_at > ?")
    .run(userId, id, nowIso());
  return Number(r.changes) > 0;
}

/** The browser sign-in failed: the pane shows why. */
export function browserFailed(s: Services, id: string, code: ErrorCode) {
  s.db.prepare("UPDATE browser_requests SET status = 'failed', error_code = ? WHERE id = ? AND status = 'pending'").run(code, id);
}

// ── The pages shown in the browser ───────────────────────────────────────────

const TEXT: Record<Lang, {
  title: string; lead: string; codeLabel: string; check: string; google: string;
  doneTitle: string; doneLead: string; close: string; failTitle: string;
}> = {
  uz: {
    title: "qalamly ga kirish",
    lead: "Office ichidagi qalamly paneli shu brauzer orqali kirishni soʻradi.",
    codeLabel: "Paneldagi kod",
    check: "Kod qalamly panelidagi kod bilan bir xil boʻlsagina davom eting. Havolani sizga boshqa birov yuborgan boʻlsa, davom etmang.",
    google: "Google bilan davom etish",
    doneTitle: "Kirish bajarildi",
    doneLead: "Office ga qayting: qalamly paneli bir necha soniyada oʻzi kiradi.",
    close: "Bu oynani yopishingiz mumkin.",
    failTitle: "Kirib boʻlmadi",
  },
  en: {
    title: "Sign in to qalamly",
    lead: "The qalamly pane in Office asked to sign in through this browser.",
    codeLabel: "Code in the pane",
    check: "Continue only if the code matches the one in the qalamly pane. If someone else sent you this link, don't continue.",
    google: "Continue with Google",
    doneTitle: "Signed in",
    doneLead: "Go back to Office: the qalamly pane signs in by itself in a few seconds.",
    close: "You can close this window.",
    failTitle: "Couldn't sign in",
  },
  ru: {
    title: "Вход в qalamly",
    lead: "Панель qalamly в Office запросила вход через этот браузер.",
    codeLabel: "Код в панели",
    check: "Продолжайте, только если код совпадает с кодом в панели qalamly. Если ссылку прислал кто-то другой, не продолжайте.",
    google: "Продолжить с Google",
    doneTitle: "Вход выполнен",
    doneLead: "Вернитесь в Office: панель qalamly войдёт сама через несколько секунд.",
    close: "Это окно можно закрыть.",
    failTitle: "Не удалось войти",
  },
};

const escapeHtml = (v: string) =>
  v.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c] as string);

const GOOGLE_MARK = '<svg width="20" height="20" viewBox="0 0 48 48" aria-hidden="true">' +
  '<path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.7 29.2 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 12.9 4 4 12.9 4 24s8.9 20 20 20 20-8.9 20-20c0-1.3-.1-2.4-.4-3.5z"/>' +
  '<path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.7 15.1 19 12 24 12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 16.3 4 9.7 8.3 6.3 14.7z"/>' +
  '<path fill="#4CAF50" d="M24 44c5.2 0 9.9-2 13.4-5.2l-6.2-5.2C29.2 35.1 26.7 36 24 36c-5.2 0-9.6-3.3-11.3-7.9l-6.5 5C9.5 39.6 16.2 44 24 44z"/>' +
  '<path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.2-2.2 4.2-4.1 5.6l6.2 5.2C37 39.2 44 34 44 24c0-1.3-.1-2.4-.4-3.5z"/></svg>';

const STYLE = `
*{box-sizing:border-box}
body{margin:0;min-height:100vh;display:grid;place-items:center;padding:24px;background:#f6f7f4;color:#0f1115;
font:15px/1.55 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,system-ui,sans-serif}
.card{width:100%;max-width:400px;background:#fff;border:1px solid #e6e8e1;border-radius:20px;padding:32px 28px;
box-shadow:0 1px 2px rgba(15,17,21,.04),0 12px 32px rgba(15,17,21,.06);text-align:center}
.mark{font-weight:800;font-size:22px;letter-spacing:-.02em;margin-bottom:22px}
.mark i{display:inline-block;width:9px;height:9px;border-radius:50%;background:#c6f432;margin-left:3px;box-shadow:0 0 0 2px #0f1115 inset}
h1{font-size:21px;line-height:1.3;margin:0 0 8px;letter-spacing:-.01em}
p{margin:0;color:#4b5160}
.code{margin:22px 0 6px;padding:14px 0;border-radius:14px;background:#f4fcdb;border:1px solid #dff58f}
.code small{display:block;font-size:12px;text-transform:uppercase;letter-spacing:.08em;color:#4f6b00;font-weight:600}
.code b{display:block;font:700 34px/1.2 ui-monospace,"SF Mono",Menlo,Consolas,monospace;letter-spacing:.32em;margin-left:.32em}
.check{font-size:13px;margin:12px 0 22px}
.g{display:flex;align-items:center;justify-content:center;gap:10px;width:100%;padding:13px 16px;border-radius:12px;
border:1px solid #d6d9d0;background:#fff;color:#0f1115;font-weight:600;font-size:15px;text-decoration:none}
.g:hover{background:#fafbf8;border-color:#c3c7bb}
.ic{width:56px;height:56px;border-radius:50%;display:grid;place-items:center;margin:0 auto 16px;font-size:28px;font-weight:700}
.ok{background:#f4fcdb;color:#4f6b00}
.bad{background:#fdecec;color:#b42318}
.close{margin-top:14px;font-size:13px;color:#8a8f9c}
`;

function page(reply: FastifyReply, lang: Lang, body: string, status = 200) {
  return reply
    .code(status)
    .header("content-type", "text/html; charset=utf-8")
    .header("cache-control", "no-store")
    .header("referrer-policy", "no-referrer")
    .header("content-security-policy", "default-src 'none'; style-src 'unsafe-inline'; img-src data:; form-action 'none'; frame-ancestors 'none'; base-uri 'none'")
    .send(`<!doctype html><html lang="${lang}"><head><meta charset="utf-8"><title>qalamly</title>
<meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex">
<style>${STYLE}</style></head><body><main class="card"><div class="mark">qalamly<i></i></div>${body}</main></body></html>`);
}

/** The browser's page for a request: the code and the Google button, or why it can't go on. */
export function browserStartPage(reply: FastifyReply, row: BrowserRow) {
  const lang = asLang(row.lang);
  const t = TEXT[lang];
  const href = `/auth/google?browser=${encodeURIComponent(row.id)}&lang=${lang}`;
  return page(reply, lang,
    `<h1>${escapeHtml(t.title)}</h1><p>${escapeHtml(t.lead)}</p>` +
    `<div class="code"><small>${escapeHtml(t.codeLabel)}</small><b>${escapeHtml(row.code)}</b></div>` +
    `<p class="check">${escapeHtml(t.check)}</p>` +
    `<a class="g" href="${escapeHtml(href)}">${GOOGLE_MARK}${escapeHtml(t.google)}</a>`);
}

export function browserDonePage(reply: FastifyReply, lang: Lang) {
  const t = TEXT[lang];
  return page(reply, lang,
    `<div class="ic ok" aria-hidden="true">✓</div><h1>${escapeHtml(t.doneTitle)}</h1><p>${escapeHtml(t.doneLead)}</p>` +
    `<p class="close">${escapeHtml(t.close)}</p>`);
}

export function browserErrorPage(reply: FastifyReply, lang: Lang, code: ErrorCode, params?: Record<string, string | number>) {
  const t = TEXT[lang];
  return page(reply, lang,
    `<div class="ic bad" aria-hidden="true">!</div><h1>${escapeHtml(t.failTitle)}</h1><p>${escapeHtml(errorMessage(code, lang, params))}</p>` +
    `<p class="close">${escapeHtml(t.close)}</p>`, 400);
}

// ── Routes ───────────────────────────────────────────────────────────────────

const secretBody = z.object({ secret: z.string().min(20).max(100) });
const startBody = z.object({ lang: z.enum(["uz", "en", "ru"]).optional() });

export async function browserRoutes(app: FastifyInstance, s: Services) {
  const googleOn = () => !!(s.config.GOOGLE_CLIENT_ID && s.config.GOOGLE_CLIENT_SECRET);

  /** The pane's own request, if the secret is right; otherwise it doesn't exist. */
  const own = (id: string, secret: string): BrowserRow => {
    const row = load(s, id);
    if (!row || !safeEqual(sha256(secret), row.secret_hash)) throw new AppError("SIGNIN_EXPIRED", 410);
    return row;
  };

  app.post("/auth/browser/start", { config: AUTH_RATE_LIMIT }, async (req) => {
    if (!googleOn()) throw new AppError("GOOGLE_NOT_CONFIGURED", 503);
    const body = parseBody(startBody, req.body ?? {});
    const id = randomId(18);
    const secret = randomId(32);
    const code = String(randomInt(0, 10_000)).padStart(4, "0");
    const expiresAt = isoIn(REQUEST_TTL_MS);
    s.db.prepare("INSERT INTO browser_requests (id, secret_hash, code, lang, status, created_at, expires_at) VALUES (?, ?, ?, ?, 'pending', ?, ?)")
      .run(id, sha256(secret), code, body.lang ?? "uz", nowIso(), expiresAt);
    return { id, secret, code, url: `${s.config.publicUrl}/auth/browser/${id}`, expiresAt };
  });

  app.get<{ Params: { id: string } }>("/auth/browser/:id", async (req, reply) => {
    const row = load(s, req.params.id);
    if (!row) return browserErrorPage(reply, asLang(req.headers["accept-language"]?.slice(0, 2)), "SIGNIN_EXPIRED");
    const lang = asLang(row.lang);
    if (row.status === "done" || row.status === "used") return browserDonePage(reply, lang);
    if (row.status !== "pending") return browserErrorPage(reply, lang, row.status === "failed" && row.error_code ? row.error_code as ErrorCode : "SIGNIN_EXPIRED");
    if (!googleOn()) return browserErrorPage(reply, lang, "GOOGLE_NOT_CONFIGURED");
    return browserStartPage(reply, row);
  });

  // Polled every 2 s while the pane waits.
  app.post<{ Params: { id: string } }>("/auth/browser/:id/status", { config: { rateLimit: { max: 120, timeWindow: "1 minute" } } }, async (req) => {
    const row = own(req.params.id, parseBody(secretBody, req.body).secret);
    if (row.status === "failed") {
      const code = (row.error_code ?? "GOOGLE_FAILED") as ErrorCode;
      return { status: "failed", error: { code, message: errorMessage(code, asLang(row.lang)) } };
    }
    return { status: row.status === "used" ? "expired" : row.status };
  });

  app.post<{ Params: { id: string } }>("/auth/browser/:id/finish", { config: AUTH_RATE_LIMIT }, async (req, reply) => {
    const row = own(req.params.id, parseBody(secretBody, req.body).secret);
    if (row.status !== "done" || !row.user_id) throw new AppError("SIGNIN_EXPIRED", 410);
    const user = tx(s.db, () => {
      // Used exactly once, even if two finishes race.
      const used = s.db.prepare("UPDATE browser_requests SET status = 'used' WHERE id = ? AND status = 'done'").run(row.id);
      if (Number(used.changes) === 0) throw new AppError("SIGNIN_EXPIRED", 410);
      return s.users.byId(row.user_id as string);
    });
    if (!user) throw new AppError("SIGNIN_EXPIRED", 410);
    return signIn(s, req, reply, user);
  });
}
