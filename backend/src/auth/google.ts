// Google sign-in for the add-in. The task pane opens GET /auth/google?mode&lang&client=office
// in an Office dialog. We redirect to Google (authorization code + PKCE + state), Google
// comes back to /auth/google/callback, and the final page hands the session to the task pane
// with Office.context.ui.messageParent: { accessToken, user } or { error: { code, message } }.
// The add-in accepts messages only from this server's origin (src/services/office/dialog.ts).

import { createHash } from "node:crypto";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { isoIn, nowIso } from "../db.js";
import { AppError, errorMessage, langOf, type ErrorCode, type Lang } from "../errors.js";
import { randomId } from "../lib/crypto.js";
import type { Services } from "../services.js";
import { isProduct } from "../billing/products.js";
import { browserDone, browserDonePage, browserErrorPage, browserFailed, pendingBrowserRequest } from "./browser.js";
import { deviceClientOf } from "./devices.js";
import { assertNotBlocked } from "./guard.js";
import { clientOf, signIn } from "./routes.js";
import type { UserRow } from "./users.js";

const AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth";
const TOKEN_URL = "https://oauth2.googleapis.com/token";
const USERINFO_URL = "https://openidconnect.googleapis.com/v1/userinfo";
const STATE_TTL_MS = 10 * 60_000;

interface GoogleProfile {
  sub: string;
  email?: string;
  email_verified?: boolean;
  name?: string;
  picture?: string;
}

const asLang = (v: unknown): Lang => (v === "en" || v === "ru" ? v : "uz");

const DONE_TEXT: Record<Lang, { ok: string; close: string }> = {
  uz: { ok: "Kirish bajarildi.", close: "Bu oynani yopishingiz mumkin." },
  en: { ok: "Signed in.", close: "You can close this window." },
  ru: { ok: "Вход выполнен.", close: "Это окно можно закрыть." },
};

const escapeHtml = (s: string) =>
  s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c] as string);

/**
 * The page shown at the end of the dialog: it sends `payload` to the task pane and nothing
 * else. The task pane (e.g. https://localhost:3000) is another origin than this server, so the
 * message names it as targetOrigin (DialogApi 1.2). If Office can't deliver it, the page says
 * what happened instead of staying blank.
 */
function dialogPage(reply: FastifyReply, payload: unknown, lang: Lang, parentOrigin: string | null) {
  const nonce = randomId(16);
  // Data inside a <script>: JSON-encode twice (a string literal) and escape "<" so it can't close the tag.
  const js = (v: unknown) => JSON.stringify(v).replace(/</g, "\\u003c");
  const message = JSON.stringify(payload);
  const err = (payload as { error?: { message?: string } }).error;
  const visible = err?.message ?? DONE_TEXT[lang].ok;
  return reply
    .header("content-type", "text/html; charset=utf-8")
    .header("cache-control", "no-store")
    // Office.js loads more of itself from Microsoft's CDN and talks to the Office host.
    .header(
      "content-security-policy",
      `default-src 'none'; script-src 'nonce-${nonce}' 'unsafe-eval' https://appsforoffice.microsoft.com https://*.microsoft.com; ` +
        "connect-src https:; img-src https: data:; style-src 'unsafe-inline'; frame-src https:; base-uri 'none'",
    )
    // Office on the web talks to the dialog through window.opener: don't cut it off.
    .header("cross-origin-opener-policy", "unsafe-none")
    .send(`<!doctype html><html lang="${lang}"><head><meta charset="utf-8"><title>qalamly</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<script nonce="${nonce}" src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script></head>
<body style="margin:0;font:15px -apple-system,system-ui,sans-serif;color:#1f2328;display:grid;place-items:center;height:100vh;text-align:center">
<div id="m" style="visibility:hidden;max-width:340px;line-height:1.5"><b>${escapeHtml(visible)}</b><br><span style="color:#6b7280">${escapeHtml(DONE_TEXT[lang].close)}</span></div>
<script nonce="${nonce}">
(function () {
  var message = ${js(message)};
  var target = ${js(parentOrigin)};
  function show() { document.getElementById("m").style.visibility = "visible"; }
  setTimeout(show, 2500);
  if (typeof Office === "undefined") return show();
  Office.onReady(function () {
    try {
      var ui = Office.context && Office.context.ui;
      if (!ui) return show();
      if (target && Office.context.requirements.isSetSupported("DialogApi", "1.2")) ui.messageParent(message, { targetOrigin: target });
      else ui.messageParent(message);
    } catch (e) { show(); }
  });
})();
</script></body></html>`);
}

function dialogError(reply: FastifyReply, code: ErrorCode, lang: Lang, parentOrigin: string | null, err?: AppError) {
  const message = errorMessage(code, lang, err?.params);
  return dialogPage(reply, { error: { code, message, ...(err?.data ? { data: err.data } : {}) } }, lang, parentOrigin);
}

export async function googleRoutes(app: FastifyInstance, s: Services) {
  const { GOOGLE_CLIENT_ID: clientId, GOOGLE_CLIENT_SECRET: clientSecret } = s.config;
  const redirectUri = `${s.config.publicUrl}/auth/google/callback`;

  /** Only an allowed add-in origin may receive the session. */
  const allowedOrigin = (o: unknown) => (typeof o === "string" && s.config.corsOrigins.includes(o) ? o : null);

  app.get<{ Querystring: { mode?: string; lang?: string; origin?: string; app?: string; device?: string; platform?: string; browser?: string } }>("/auth/google", async (req, reply) => {
    const lang = asLang(req.query.lang);
    // Started from the browser page of auth/browser.ts, not from an Office dialog.
    const browser = req.query.browser !== undefined ? pendingBrowserRequest(s, String(req.query.browser)) : null;
    if (req.query.browser !== undefined && !browser) return browserErrorPage(reply, lang, "SIGNIN_EXPIRED");
    const parent = browser ? null : allowedOrigin(req.query.origin);
    if (!clientId || !clientSecret) {
      return browser ? browserErrorPage(reply, lang, "GOOGLE_NOT_CONFIGURED") : dialogError(reply, "GOOGLE_NOT_CONFIGURED", lang, parent);
    }
    const mode = req.query.mode === "signup" ? "signup" : "login";
    const state = randomId(24);
    const verifier = randomId(48);
    // The dialog is a plain browser window: the add-in names its app and device in the query instead of headers.
    const device = deviceClientOf({ ...req, headers: { ...req.headers, "x-qalam-device": req.query.device, "x-qalam-app": req.query.app } } as FastifyRequest);
    const platform = /^(PC|Mac|OfficeOnline|iOS|Android|Universal)$/.test(req.query.platform ?? "") ? req.query.platform as string : null;
    s.db.prepare("INSERT INTO oauth_states (state, mode, lang, code_verifier, expires_at, parent_origin, app, device_id, platform, browser_id) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)")
      .run(state, mode, lang, verifier, isoIn(STATE_TTL_MS), parent, device.app, device.deviceId, platform, browser?.id ?? null);
    const url = new URL(AUTH_URL);
    url.search = new URLSearchParams({
      client_id: clientId,
      redirect_uri: redirectUri,
      response_type: "code",
      scope: "openid email profile",
      state,
      code_challenge: createHash("sha256").update(verifier).digest("base64url"),
      code_challenge_method: "S256",
      prompt: "select_account",
    }).toString();
    return reply.redirect(url.toString());
  });

  app.get<{ Querystring: { state?: string; code?: string; error?: string } }>("/auth/google/callback", async (req, reply) => {
    /** The browser flow: Google names the account, and the pane that waits finishes the sign-in. */
    const browserCallback = async (browserId: string, row: { code_verifier: string; expires_at: string }, lang: Lang) => {
      const fail = (code: ErrorCode, err?: AppError) => {
        browserFailed(s, browserId, code);
        return browserErrorPage(reply, lang, code, err?.params);
      };
      if (row.expires_at < nowIso() || !clientId || !clientSecret || !pendingBrowserRequest(s, browserId)) {
        s.db.prepare("DELETE FROM oauth_states WHERE state = ?").run(req.query.state ?? "");
        return browserErrorPage(reply, lang, "SIGNIN_EXPIRED");
      }
      s.db.prepare("DELETE FROM oauth_states WHERE state = ?").run(req.query.state ?? "");
      // The person pressed "Cancel" at Google: the request stays, so they can try again.
      if (req.query.error || !req.query.code) return browserErrorPage(reply, lang, "GOOGLE_FAILED");
      try {
        const profile = await fetchProfile(s, req, req.query.code, row.code_verifier, clientId, clientSecret, redirectUri);
        const user = matchUser(s, profile, req);
        assertNotBlocked(user);
        if (!browserDone(s, browserId, user.id)) return browserErrorPage(reply, lang, "SIGNIN_EXPIRED");
        return browserDonePage(reply, lang);
      } catch (err) {
        if (err instanceof AppError) return fail(err.code, err);
        req.log.error({ err }, "google sign-in (browser) failed");
        return fail("GOOGLE_FAILED");
      }
    };

    const row = req.query.state
      ? (s.db.prepare("SELECT * FROM oauth_states WHERE state = ?").get(req.query.state) as
          { mode: string; lang: string; code_verifier: string; expires_at: string; parent_origin: string | null;
            app: string | null; device_id: string | null; platform: string | null; browser_id: string | null } | undefined)
      : undefined;
    const lang = asLang(row?.lang ?? langOf(req.headers));
    const parent = row?.parent_origin ?? null;
    if (row?.browser_id) return browserCallback(row.browser_id, row, lang);
    if (!row || row.expires_at < nowIso() || !clientId || !clientSecret) return dialogError(reply, "GOOGLE_FAILED", lang, parent);
    s.db.prepare("DELETE FROM oauth_states WHERE state = ?").run(req.query.state ?? "");
    if (req.query.error || !req.query.code) return dialogError(reply, "GOOGLE_FAILED", lang, parent);

    try {
      const profile = await fetchProfile(s, req, req.query.code, row.code_verifier, clientId, clientSecret, redirectUri);
      const user = matchUser(s, profile, req);
      const session = await signIn(s, req, reply, user, {
        ...clientOf(req), app: isProduct(row.app) ? row.app : "word", deviceId: row.device_id, platform: row.platform,
      });
      return dialogPage(reply, session, lang, parent);
    } catch (err) {
      if (err instanceof AppError) return dialogError(reply, err.code, lang, parent, err);
      req.log.error({ err }, "google sign-in failed");
      return dialogError(reply, "GOOGLE_FAILED", lang, parent);
    }
  });
}

async function fetchProfile(
  s: Services, req: FastifyRequest, code: string, verifier: string, clientId: string, clientSecret: string, redirectUri: string,
): Promise<GoogleProfile> {
  const tokenRes = await s.fetch(TOKEN_URL, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      code, client_id: clientId, client_secret: clientSecret, redirect_uri: redirectUri,
      grant_type: "authorization_code", code_verifier: verifier,
    }),
    signal: AbortSignal.timeout(10_000),
  });
  const tokens = (await tokenRes.json()) as { access_token?: string };
  if (!tokenRes.ok || !tokens.access_token) {
    req.log.warn({ status: tokenRes.status }, "google token exchange failed");
    throw new AppError("GOOGLE_FAILED", 502);
  }
  const infoRes = await s.fetch(USERINFO_URL, {
    headers: { authorization: `Bearer ${tokens.access_token}` },
    signal: AbortSignal.timeout(10_000),
  });
  const profile = (await infoRes.json()) as GoogleProfile;
  if (!infoRes.ok || !profile.sub) throw new AppError("GOOGLE_FAILED", 502);
  return profile;
}

/**
 * Find the account for a Google profile (by Google id, then verified e-mail), or create one. Google
 * has proved who this is, so the tab chosen does not matter: people new to qalamly often press "Kirish".
 */
function matchUser(s: Services, p: GoogleProfile, req: FastifyRequest): UserRow {
  const email = p.email && p.email_verified ? p.email.toLowerCase() : null;
  const byGoogle = s.users.byGoogle(p.sub);
  if (byGoogle) return byGoogle;
  const byEmail = email ? s.users.byLogin({ kind: "email", value: email }) : undefined;
  if (byEmail) return s.users.link(byEmail.id, { google_sub: p.sub, avatar_url: p.picture ?? null, name: p.name ?? null });
  return s.users.create({ email, google_sub: p.sub, name: p.name ?? null, avatar_url: p.picture ?? null }, { method: "google", ...clientOf(req) });
}
