import type { FastifyInstance } from "fastify";
import { requireUser } from "../auth/guard.js";
import { planOf, toPublic } from "../auth/users.js";
import { productOf } from "../billing/products.js";
import type { Services } from "../services.js";

export async function meRoutes(app: FastifyInstance, s: Services) {
  app.get("/me", async (req) => {
    const user = await requireUser(s, req);
    return { user: toPublic(user, s.subs.all(user.id)) };
  });

  /** The AI allowance of every app; usage's top-level fields are the app in X-Qalam-App (Word by default). */
  app.get("/me/subscription", async (req) => {
    const user = await requireUser(s, req);
    const plan = planOf(s.subs.all(user.id));
    return { plan: plan.plan, planExpiresAt: plan.expiresAt, usage: s.quota.state(user, productOf(req)) };
  });
}
