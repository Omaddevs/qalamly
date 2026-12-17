import type { FastifyInstance } from "fastify";
import { currentSession, requireUser } from "../auth/guard.js";
import { planOf, toPublic } from "../auth/users.js";
import { PRODUCTS, productOf } from "../billing/products.js";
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

  /** The devices the account is signed in on, each app's device limit, and the swaps left. */
  app.get("/me/devices", async (req) => {
    const user = await requireUser(s, req);
    return {
      devices: s.devices.list(user.id, currentSession(req)),
      limits: Object.fromEntries(PRODUCTS.map((p) => [p, s.devices.limitFor(user, p)])),
      swaps: s.devices.swaps(user.id),
    };
  });

  /** Sign another device out (this one signs out with /auth/logout). */
  app.delete<{ Params: { id: string } }>("/me/devices/:id", async (req) => {
    const user = await requireUser(s, req);
    s.devices.removeOwn(user.id, req.params.id, currentSession(req));
    return { devices: s.devices.list(user.id, currentSession(req)) };
  });
}
