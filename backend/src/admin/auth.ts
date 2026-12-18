// Admin sign-in. One password: its scrypt hash lives in app_settings ("admin_auth"); the first one
// comes from ADMIN_PASSWORD and is changed from the panel afterwards. The session is a 12-hour JWT
// in an httpOnly, SameSite=Strict cookie on /admin. Changing the password bumps a version, which
// ends every other admin session. Ten wrong passwords in 15 minutes lock sign-in for a while.

import { createHash } from "node:crypto";
import type { FastifyReply, FastifyRequest } from "fastify";
import { jwtVerify, SignJWT } from "jose";
import { AppError } from "../errors.js";
import { hashPassword, verifyPassword } from "../lib/crypto.js";
import type { Services } from "../services.js";

export const ADMIN_COOKIE = "qalamly_adm";
const COOKIE_PATH = "/admin";
const TTL_H = 12;
const LOCK_AFTER = 10;
const LOCK_WINDOW_MS = 15 * 60_000;
const AUDIENCE = "qalamly-admin";

interface AdminAuth {
  hash: string;
  version: number;
  changedAt?: string;
}

export interface AdminSession {
  issuedAt: number;
  expiresAt: number;
}

export class AdminGate {
  private readonly key: Uint8Array;
  private failures: number[] = [];

  constructor(private readonly s: Services) {
    // Its own key, so a user's access token can never pass as an admin session.
    this.key = createHash("sha256").update(`qalamly-admin:${s.config.JWT_SECRET}`).digest();
  }

  /** The stored password, created from ADMIN_PASSWORD the first time; null when neither is set. */
  async credentials(): Promise<AdminAuth | null> {
    const saved = this.s.settings.get<AdminAuth>("admin_auth");
    if (saved?.hash) return saved;
    if (!this.s.config.ADMIN_PASSWORD) return null;
    const auth: AdminAuth = { hash: await hashPassword(this.s.config.ADMIN_PASSWORD), version: 1 };
    this.s.settings.set("admin_auth", auth);
    return auth;
  }

  /** Minutes until sign-in opens again, or 0. */
  private locked(): number {
    const now = Date.now();
    this.failures = this.failures.filter((t) => now - t < LOCK_WINDOW_MS);
    if (this.failures.length < LOCK_AFTER) return 0;
    return Math.max(1, Math.ceil(((this.failures[0] ?? now) + LOCK_WINDOW_MS - now) / 60_000));
  }

  /** The stored credentials when the password is right; throws (and counts the failure) when not. */
  async verify(password: string): Promise<AdminAuth> {
    const wait = this.locked();
    if (wait) throw new AppError("ADMIN_LOCKED", 429, { minutes: wait });
    const auth = await this.credentials();
    if (!auth) throw new AppError("ADMIN_OFF", 503);
    if (!(await verifyPassword(password, auth.hash))) {
      this.failures.push(Date.now());
      throw new AppError("ADMIN_BAD_PASSWORD", 401);
    }
    this.failures = [];
    return auth;
  }

  async login(password: string, reply: FastifyReply): Promise<void> {
    const auth = await this.verify(password);
    this.setCookie(reply, await this.sign(auth.version));
  }

  async changePassword(current: string, next: string, reply: FastifyReply): Promise<void> {
    const auth = await this.credentials();
    if (!auth || !(await verifyPassword(current, auth.hash))) throw new AppError("ADMIN_BAD_PASSWORD", 400);
    if (next.length < 10 || !/[A-Za-z]/.test(next) || !/\d/.test(next)) {
      throw new AppError("VALIDATION", 400, { details: "kamida 10 belgi, harf va raqam" });
    }
    const version = auth.version + 1;
    this.s.settings.set("admin_auth", { hash: await hashPassword(next), version, changedAt: new Date().toISOString() });
    // Every other admin session ends; this one gets a fresh cookie.
    this.setCookie(reply, await this.sign(version));
  }

  /** The admin session of this request, or UNAUTHORIZED. */
  async require(req: FastifyRequest): Promise<AdminSession> {
    const token = req.cookies[ADMIN_COOKIE];
    if (!token) throw new AppError("UNAUTHORIZED", 401);
    let payload: { v?: unknown; iat?: number; exp?: number };
    try {
      ({ payload } = await jwtVerify(token, this.key, { audience: AUDIENCE, algorithms: ["HS256"] }));
    } catch {
      throw new AppError("UNAUTHORIZED", 401);
    }
    const auth = await this.credentials();
    if (!auth || payload.v !== auth.version) throw new AppError("UNAUTHORIZED", 401);
    return { issuedAt: (payload.iat ?? 0) * 1000, expiresAt: (payload.exp ?? 0) * 1000 };
  }

  logout(reply: FastifyReply): void {
    reply.clearCookie(ADMIN_COOKIE, { path: COOKIE_PATH, httpOnly: true, secure: this.secure, sameSite: "strict" });
  }

  private get secure(): boolean {
    return this.s.config.tls !== null || this.s.config.isProd;
  }

  private sign(version: number): Promise<string> {
    return new SignJWT({ v: version })
      .setProtectedHeader({ alg: "HS256" })
      .setSubject("admin")
      .setAudience(AUDIENCE)
      .setIssuedAt()
      .setExpirationTime(`${TTL_H}h`)
      .sign(this.key);
  }

  private setCookie(reply: FastifyReply, token: string): void {
    // The panel (addin.qalamly.uz) and the API (api.qalamly.uz) are the same site, so Strict works.
    reply.setCookie(ADMIN_COOKIE, token, {
      path: COOKIE_PATH, httpOnly: true, secure: this.secure, sameSite: "strict", maxAge: TTL_H * 3600,
    });
  }
}
