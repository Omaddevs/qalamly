// Bearer authentication for protected routes.

import type { FastifyRequest } from "fastify";
import { AppError } from "../errors.js";
import type { Services } from "../services.js";
import type { UserRow } from "./users.js";

/** The signed-in user of this request, from its access token. */
export async function requireUser(s: Services, req: FastifyRequest): Promise<UserRow> {
  const header = req.headers.authorization ?? "";
  const match = /^Bearer\s+(\S+)$/i.exec(header);
  if (!match?.[1]) throw new AppError("UNAUTHORIZED", 401);
  const userId = await s.sessions.verifyAccess(match[1]);
  const user = s.users.byId(userId);
  if (!user) throw new AppError("UNAUTHORIZED", 401);
  return user;
}
