// The HTTP app: security headers, CORS for the add-in, rate limits, one error format, routes.
// buildApp() takes ready services, so tests run it in memory with fakes.

import { readFileSync } from "node:fs";
import cookie from "@fastify/cookie";
import cors from "@fastify/cors";
import helmet from "@fastify/helmet";
import rateLimit from "@fastify/rate-limit";
import Fastify, { type FastifyInstance, type FastifyServerOptions } from "fastify";
import { downloadRoutes } from "./downloads/downloads.js";
import { adminRoutes } from "./admin/routes.js";
import { aiRoutes } from "./ai/routes.js";
import { billingRoutes } from "./billing/payments.js";
import { donationRoutes } from "./billing/donations.js";
import { browserRoutes } from "./auth/browser.js";
import { googleRoutes } from "./auth/google.js";
import { authRoutes } from "./auth/routes.js";
import { TelegramFlow, telegramDisabledRoutes } from "./auth/telegram.js";
import { QalamlyBot } from "./bot/bot.js";
import { AppError, errorMessage, langOf } from "./errors.js";
import { glossaryRoutes } from "./me/glossary.js";
import { historyRoutes } from "./me/history.js";
import { inboxRoutes } from "./inbox/routes.js";
import { meRoutes } from "./me/routes.js";
import { mediaRoutes } from "./media/routes.js";
import { aiKeyWatch } from "./ai/keyWatch.js";
import type { Services } from "./services.js";

const VERSION = "0.1.0";

export interface BuiltApp {
  app: FastifyInstance;
  telegram: TelegramFlow | null;
}

export async function buildApp(s: Services, opts: { logger?: FastifyServerOptions["logger"] } = {}): Promise<BuiltApp> {
  const { config } = s;
  const app = Fastify({
    logger: opts.logger ?? {
      level: config.isProd ? "info" : "debug",
      redact: ["req.headers.authorization", "req.headers.cookie", 'res.headers["set-cookie"]'],
    },
    trustProxy: config.TRUST_PROXY,
    bodyLimit: 1024 * 1024,
    ...(config.tls ? { https: { cert: readFileSync(config.tls.cert), key: readFileSync(config.tls.key) } } : {}),
  }) as unknown as FastifyInstance;
  s.paymentCheck.log = app.log;
  s.inbox.log = app.log;
  if (s.paymentAlerts) s.paymentAlerts.log = app.log;

  await app.register(helmet, {
    // A JSON API: nothing may embed it. The Google dialog page sets its own policy.
    contentSecurityPolicy: { directives: { defaultSrc: ["'none'"], frameAncestors: ["'none'"] } },
    crossOriginResourcePolicy: { policy: "cross-origin" },
  });
  await app.register(cors, {
    origin: (origin, cb) => cb(null, !origin || config.corsOrigins.includes(origin)),
    credentials: true,
    methods: ["GET", "POST", "PUT", "PATCH", "DELETE", "OPTIONS"],
    allowedHeaders: ["Content-Type", "Authorization", "X-Lang", "X-Qalam-App", "X-Qalam-Client", "X-Qalam-Device", "Accept"],
    maxAge: 600,
  });
  await app.register(cookie);
  await app.register(rateLimit, {
    global: true,
    max: 300,
    timeWindow: "1 minute",
    errorResponseBuilder: (_req, ctx) => Object.assign(new AppError("RATE_LIMITED", ctx.statusCode)),
  });

  app.setErrorHandler((err, req, reply) => {
    const lang = langOf(req.headers);
    if (err instanceof AppError) {
      return reply.code(err.status).send({ error: { code: err.code, message: errorMessage(err.code, lang, err.params), ...(err.data ? { data: err.data } : {}) } });
    }
    const status = (err as { statusCode?: number }).statusCode ?? 500;
    if (status === 429) {
      return reply.code(429).send({ error: { code: "RATE_LIMITED", message: errorMessage("RATE_LIMITED", lang) } });
    }
    if (status >= 400 && status < 500) {
      // Fastify's own client errors: bad JSON, body too large, wrong content type.
      return reply.code(status).send({ error: { code: "BAD_REQUEST", message: errorMessage("BAD_REQUEST", lang) } });
    }
    req.log.error({ err }, "unhandled error");
    return reply.code(500).send({ error: { code: "INTERNAL", message: errorMessage("INTERNAL", lang) } });
  });
  app.setNotFoundHandler((req, reply) =>
    reply.code(404).send({ error: { code: "NOT_FOUND", message: errorMessage("NOT_FOUND", langOf(req.headers)) } }));

  app.get("/health", { config: { rateLimit: false } }, async () => {
    s.db.prepare("SELECT 1").get();
    return {
      status: "ok",
      version: VERSION,
      // A key Anthropic refuses, or a spent balance, is no working AI: monitors watching this see it.
      features: { ai: !!s.ai && !aiKeyWatch.problem, aiProblem: aiKeyWatch.problem, telegram: !!s.telegram, google: !!(config.GOOGLE_CLIENT_ID && config.GOOGLE_CLIENT_SECRET) },
    };
  });

  await authRoutes(app, s);
  await googleRoutes(app, s);
  await browserRoutes(app, s);
  let telegram: TelegramFlow | null = null;
  if (s.telegram) {
    telegram = new TelegramFlow(s.db, s.telegram, app.log, new QalamlyBot(s, s.telegram, app.log));
    telegram.routes(app, s);
  } else {
    telegramDisabledRoutes(app);
  }
  await meRoutes(app, s);
  await historyRoutes(app, s);
  await glossaryRoutes(app, s);
  await inboxRoutes(app, s);
  await aiRoutes(app, s);
  await mediaRoutes(app, s);
  await billingRoutes(app, s);
  await donationRoutes(app, s);
  await downloadRoutes(app, s);
  await adminRoutes(app, s);

  return { app, telegram };
}
