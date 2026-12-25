// Sign-in with a login (e-mail or +998 phone) and password, token refresh and sign-out.
// Same contract as backend/README.md: every success answers { accessToken, user } and sets
// the refresh cookie.

import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { z } from "zod";
import { isProduct, type Product } from "../billing/products.js";
import { AppError, langOf, type Lang } from "../errors.js";
import { hashPassword, verifyPassword } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
import { deviceClientOf, deviceLabel, type DeviceClient } from "./devices.js";
import { assertNotBlocked } from "./guard.js";
import { REFRESH_COOKIE } from "./sessions.js";
import { toPublic, parseLogin, type UserRow } from "./users.js";

const credentials = z.object({
  login: z.string().max(254),
  password: z.string().max(200),
});
const registration = credentials.extend({ name: z.string().trim().max(80).optional() });

/** Strict limit on the endpoints that check passwords or send codes. */
export const AUTH_RATE_LIMIT = { rateLimit: { max: 10, timeWindow: "1 minute" } };

export const clientOf = (req: FastifyRequest) => ({ userAgent: req.headers["user-agent"], ip: req.ip });

/**
 * Start a session for `user` on this device: set the refresh cookie and answer { accessToken, user }.
 * Past the account's device limit: DEVICE_LIMIT (409) with the devices to choose from instead.
 */
export async function signIn(s: Services, req: FastifyRequest, reply: FastifyReply, user: UserRow, client: DeviceClient = deviceClientOf(req)) {
  assertNotBlocked(user);
  s.devices.admit(user, client);
  s.db.prepare("UPDATE users SET last_seen_at = ? WHERE id = ?").run(new Date().toISOString(), user.id);
  const session = s.sessions.create(user.id, client);
  setRefreshCookie(s, reply, session.token);
  return { accessToken: await s.sessions.accessToken(user.id, session.family), user: toPublic(user, s.subs.all(user.id)) };
}

/** Exchange the refresh cookie for a new one (and an access token), if the device may stay. */
async function refreshSession(s: Services, req: FastifyRequest, reply: FastifyReply) {
  const token = req.cookies[REFRESH_COOKIE];
  if (!token) throw new AppError("NO_SESSION", 401);
  try {
    const row = s.sessions.peek(token);
    const user = s.users.byId(row.user_id);
    if (!user) throw new AppError("NO_SESSION", 401);
    assertNotBlocked(user);
    const client = deviceClientOf(req);
    // A session keeps the app it was started in; older ones take this request's.
    s.devices.admit(user, { ...client, app: isProduct(row.app) ? row.app : client.app }, row.family);
    const next = s.sessions.rotate(token, client);
    setRefreshCookie(s, reply, next.token);
    return { accessToken: await s.sessions.accessToken(user.id, next.family), user: toPublic(user, s.subs.all(user.id)) };
  } catch (err) {
    // Waiting for a device to be removed is not the end of the session.
    if (!(err instanceof AppError && err.code === "DEVICE_LIMIT")) clearRefreshCookie(s, reply);
    throw err;
  }
}

const NOTICE = {
  uz: {
    title: "Hisobingizga yangi qurilmadan kirildi",
    body: (added: string, removed: string) =>
      `${added} qurilmasidan kirildi, shuning uchun ${removed} hisobdan chiqarildi. Agar bu siz boʻlmasangiz, parolingizni almashtiring va bizga yozing.`,
  },
  en: {
    title: "Your account was opened on a new device",
    body: (added: string, removed: string) =>
      `Someone signed in on ${added}, so ${removed} was signed out. If it wasn't you, change your password and write to us.`,
  },
  ru: {
    title: "В аккаунт вошли с нового устройства",
    body: (added: string, removed: string) =>
      `Выполнен вход с устройства ${added}, поэтому ${removed} отключено. Если это были не вы, смените пароль и напишите нам.`,
  },
};

/** Tell the owner a device was removed to let another one in: in the add-in's inbox and on Telegram. */
async function noticeSwap(s: Services, user: UserRow, app: Product, added: string, removed: string[], lang: Lang) {
  const t = NOTICE[lang];
  const note = s.inbox.create({
    audience: "user", userId: user.id, app, kind: "warning",
    title: t.title, body: t.body(added, removed.join(", ")), link: null, expiresAt: null,
  });
  await s.inbox.telegramNote(user, note);
}

export function setRefreshCookie(s: Services, reply: FastifyReply, token: string) {
  // The task pane (localhost:3000 / the add-in host) is another origin than the API,
  // so the cookie must be SameSite=None, which browsers allow only with Secure.
  const secure = s.config.tls !== null || s.config.isProd;
  reply.setCookie(REFRESH_COOKIE, token, {
    httpOnly: true,
    secure,
    sameSite: secure ? "none" : "lax",
    path: "/auth",
    maxAge: Math.floor(s.sessions.refreshTtlMs / 1000),
  });
}

export function clearRefreshCookie(s: Services, reply: FastifyReply) {
  const secure = s.config.tls !== null || s.config.isProd;
  reply.clearCookie(REFRESH_COOKIE, { path: "/auth", httpOnly: true, secure, sameSite: secure ? "none" : "lax" });
}

export async function authRoutes(app: FastifyInstance, s: Services) {
  app.post("/auth/register", { config: AUTH_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(registration, req.body);
    const login = parseLogin(body.login);
    if (body.password.length < 8) throw new AppError("WEAK_PASSWORD", 400);
    if (s.users.byLogin(login)) throw new AppError("ACCOUNT_EXISTS", 409);
    const user = s.users.create({
      [login.kind]: login.value,
      name: body.name || null,
      password_hash: await hashPassword(body.password),
    }, { method: "password", ...clientOf(req) });
    req.log.info({ userId: user.id }, "account created");
    return signIn(s, req, reply, user);
  });

  app.post("/auth/login", { config: AUTH_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(credentials, req.body);
    const user = s.users.byLogin(parseLogin(body.login));
    if (!user) throw new AppError("ACCOUNT_NOT_FOUND", 404);
    if (!user.password_hash) throw new AppError("NO_PASSWORD", 401);
    if (!(await verifyPassword(body.password, user.password_hash))) throw new AppError("BAD_CREDENTIALS", 401);
    return signIn(s, req, reply, user);
  });

  app.post("/auth/refresh", async (req, reply) => refreshSession(s, req, reply));

  // After DEVICE_LIMIT: remove the chosen devices and finish the waiting sign-in (or refresh).
  app.post("/auth/devices/claim", { config: AUTH_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(z.object({ ticket: z.string().min(20).max(100), remove: z.array(z.string().min(1).max(64)).min(1).max(10) }), req.body);
    const client = deviceClientOf(req);
    const claimed = s.devices.claim(body.ticket, body.remove, req.ip, client);
    const user = s.users.byId(claimed.user);
    if (!user) throw new AppError("NO_SESSION", 401);
    req.log.info({ userId: user.id, app: claimed.app, removed: claimed.removed.length }, "device swapped");
    const added = deviceLabel({ app: claimed.app, platform: client.platform, user_agent: client.userAgent ?? null });
    // In the add-in's language (the interface the person chose), not the browser's.
    void noticeSwap(s, user, claimed.app, added, claimed.removed.map(deviceLabel), langOf(req.headers)).catch((err) => req.log.warn({ err }, "device notice failed"));
    if (claimed.family) return refreshSession(s, req, reply);
    return signIn(s, req, reply, user, { ...client, app: claimed.app });
  });

  app.post("/auth/logout", async (req, reply) => {
    const token = req.cookies[REFRESH_COOKIE];
    if (token) s.sessions.revoke(token);
    clearRefreshCookie(s, reply);
    return reply.code(204).send();
  });
}
