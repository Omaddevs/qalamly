// Bearer authentication for protected routes.

import type { FastifyRequest } from "fastify";
import { nowIso } from "../db.js";
import { AppError } from "../errors.js";
import { clientEnv } from "../lib/client.js";
import type { Services } from "../services.js";
import type { UserRow } from "./users.js";

/** Last activity is written at most this often per user. */
const SEEN_EVERY_MS = 5 * 60_000;

const SESSION = new WeakMap<FastifyRequest, string | null>();

/** The session (device) of a request requireUser let through; null for tokens that name none. */
export const currentSession = (req: FastifyRequest): string | null => SESSION.get(req) ?? null;

/** The signed-in user of this request, from its access token. */
export async function requireUser(s: Services, req: FastifyRequest): Promise<UserRow> {
  const header = req.headers.authorization ?? "";
  const match = /^Bearer\s+(\S+)$/i.exec(header);
  if (!match?.[1]) throw new AppError("UNAUTHORIZED", 401);
  const { userId, issuedAt, family } = await s.sessions.verifyAccessClaims(match[1]);
  const user = s.users.byId(userId);
  if (!user) throw new AppError("UNAUTHORIZED", 401);
  // The admin ended every session: tokens issued before that no longer count.
  if (user.tokens_after != null && issuedAt < user.tokens_after) throw new AppError("UNAUTHORIZED", 401);
  assertNotBlocked(user);
  // The token's session must still run: a removed device stops at once, not when its token expires.
  // (Tokens issued before sessions were named carry none and simply run out.)
  if (family) s.sessions.assertLive(family, user.id);
  SESSION.set(req, family);
  const env = clientEnv(req);
  const firstUse = !!env.app && !user.first_app;
  if (firstUse || !user.last_seen_at || Date.now() - Date.parse(user.last_seen_at) > SEEN_EVERY_MS) {
    // Where the add-in runs: kept only when the request says (older add-ins send nothing).
    s.db.prepare(`
      UPDATE users SET last_seen_at = :now,
        first_app = COALESCE(first_app, :app), first_platform = COALESCE(first_platform, :platform),
        last_app = COALESCE(:app, last_app), last_platform = COALESCE(:platform, last_platform),
        office_version = COALESCE(:version, office_version), timezone = COALESCE(:tz, timezone),
        lang = COALESCE(:lang, lang), country = COALESCE(:country, country)
      WHERE id = :id`).run({
      now: nowIso(), id: user.id, app: env.app, platform: env.platform, version: env.version,
      tz: env.timezone, lang: env.lang, country: env.country,
    });
  }
  return user;
}

/** A blocked account may not sign in or make requests. */
export function assertNotBlocked(user: Pick<UserRow, "blocked_at">): void {
  if (user.blocked_at) throw new AppError("ACCOUNT_BLOCKED", 403);
}
