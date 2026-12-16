// Sign-in with a login (e-mail or +998 phone) and password, token refresh and sign-out.
// Same contract as backend/README.md: every success answers { accessToken, user } and sets
// the refresh cookie.

import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { z } from "zod";
import { AppError } from "../errors.js";
import { hashPassword, verifyPassword } from "../lib/crypto.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";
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

/** Start a session for `user`: set the refresh cookie and answer { accessToken, user }. */
export async function signIn(s: Services, req: FastifyRequest, reply: FastifyReply, user: UserRow) {
  assertNotBlocked(user);
  s.db.prepare("UPDATE users SET last_seen_at = ? WHERE id = ?").run(new Date().toISOString(), user.id);
  const refresh = s.sessions.create(user.id, clientOf(req));
  setRefreshCookie(s, reply, refresh);
  return { accessToken: await s.sessions.accessToken(user.id), user: toPublic(user, s.subs.all(user.id)) };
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

  app.post("/auth/refresh", async (req, reply) => {
    const token = req.cookies[REFRESH_COOKIE];
    if (!token) throw new AppError("NO_SESSION", 401);
    try {
      const next = s.sessions.rotate(token, clientOf(req));
      const user = s.users.byId(next.userId);
      if (!user) throw new AppError("NO_SESSION", 401);
      assertNotBlocked(user);
      setRefreshCookie(s, reply, next.token);
      return { accessToken: await s.sessions.accessToken(user.id), user: toPublic(user, s.subs.all(user.id)) };
    } catch (err) {
      clearRefreshCookie(s, reply);
      throw err;
    }
  });

  app.post("/auth/logout", async (req, reply) => {
    const token = req.cookies[REFRESH_COOKIE];
    if (token) s.sessions.revoke(token);
    clearRefreshCookie(s, reply);
    return reply.code(204).send();
  });
}
