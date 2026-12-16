import type { FastifyInstance } from "fastify";
import { requireUser } from "../auth/guard.js";
import { currentPlan, toPublic } from "../auth/users.js";
import type { Services } from "../services.js";

export async function meRoutes(app: FastifyInstance, s: Services) {
  app.get("/me", async (req) => ({ user: toPublic(await requireUser(s, req)) }));

  app.get("/me/subscription", async (req) => {
    const user = await requireUser(s, req);
    return { plan: currentPlan(user), planExpiresAt: user.plan_expires_at, usage: s.quota.state(user) };
  });
}
