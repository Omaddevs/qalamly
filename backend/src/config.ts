// Configuration from the environment, validated once at startup: a bad value stops the
// server with a clear message instead of failing later on a request.

import { existsSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { z } from "zod";

const bool = z
  .enum(["1", "0", "true", "false", "yes", "no"])
  .transform((v) => v === "1" || v === "true" || v === "yes");
const optionalText = z.string().trim().min(1).optional().catch(undefined);

const schema = z.object({
  NODE_ENV: z.enum(["development", "production", "test"]).default("development"),
  HOST: z.string().default("127.0.0.1"),
  PORT: z.coerce.number().int().min(1).max(65535).default(8787),
  /** Public base URL of this server (Google's redirect and the add-in manifest's AppDomain). */
  PUBLIC_URL: z.url().optional(),
  /** Origins allowed to call the API with cookies: the add-in's host. Comma-separated. */
  CORS_ORIGINS: z.string().default("https://localhost:3000"),
  TRUST_PROXY: bool.default(false),

  DATABASE_PATH: z.string().default("./data/qalam.db"),

  /** Signs access tokens. At least 32 characters of randomness (see .env.example). */
  JWT_SECRET: z.string().min(32, "JWT_SECRET must be at least 32 characters"),
  /**
   * Picks each buyer's own last söm (billing/payments.ts payTail), so it must never change: a new
   * one changes every buyer's sum. Kept apart from JWT_SECRET so that one can be rotated freely.
   * Unset: JWT_SECRET (what older installs used; set this to that value before rotating it).
   */
  PAY_TAIL_SECRET: z.preprocess((v) => (v === "" ? undefined : v), z.string().min(32, "PAY_TAIL_SECRET must be at least 32 characters").optional()),
  ACCESS_TOKEN_TTL_MIN: z.coerce.number().int().min(1).max(120).default(15),
  REFRESH_TOKEN_TTL_DAYS: z.coerce.number().int().min(1).max(365).default(30),

  /** HTTPS. In development the Office dev certificate is used when these are not set. */
  TLS_CERT_FILE: optionalText,
  TLS_KEY_FILE: optionalText,

  ANTHROPIC_API_KEY: optionalText,
  ANTHROPIC_MODEL: z.string().default("claude-sonnet-5-5"),
  /** The small model for translation and spelling checks: ≈20× cheaper than Sonnet, measured 2026-12-20 (products.ts). */
  LITE_MODEL: z.string().default("claude-haiku-5-5"),
  /** The small model that reads payment receipts (billing/check.ts). */
  RECEIPT_MODEL: z.string().default("claude-haiku-5-5"),

  TELEGRAM_BOT_TOKEN: optionalText,
  TELEGRAM_BOT_USERNAME: optionalText,

  GOOGLE_CLIENT_ID: optionalText,
  GOOGLE_CLIENT_SECRET: optionalText,

  /** AI units a week (from Monday 00:00 UTC) in each app without a subscription; what each request costs is in me/quota.ts. */
  FREE_WEEKLY_UNITS: z.coerce.number().int().min(0).default(5),

  /** Telegram chat (an admin's or a group's) told about every new payment. Needs the Telegram bot. */
  PAYMENTS_CHAT_ID: optionalText,

  /** The admin panel's first password (changed from the panel afterwards). Unset: the panel is off until set. */
  ADMIN_PASSWORD: optionalText,
});

export type Env = z.infer<typeof schema>;

export interface Config extends Env {
  isProd: boolean;
  corsOrigins: string[];
  publicUrl: string;
  tls: { cert: string; key: string } | null;
}

/** The Office add-in dev certificate (npm run certs:install in the add-in), trusted by Word on this machine. */
function devTls(): { cert: string; key: string } | null {
  const dir = join(homedir(), ".office-addin-dev-certs");
  const cert = join(dir, "localhost.crt");
  const key = join(dir, "localhost.key");
  return existsSync(cert) && existsSync(key) ? { cert, key } : null;
}

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const parsed = schema.safeParse(env);
  if (!parsed.success) {
    const lines = parsed.error.issues.map((i) => `  - ${i.path.join(".") || "env"}: ${i.message}`);
    throw new Error(`Invalid configuration:\n${lines.join("\n")}`);
  }
  const e = parsed.data;
  if (e.NODE_ENV === "production") {
    // The development defaults point at localhost: in production they would fail quietly
    // (Google redirects to localhost, the add-in's origin is refused by CORS).
    const problems: string[] = [];
    const local = (u: string) => /^https?:\/\/(localhost|127\.0\.0\.1|\[::1\])(:|\/|$)/i.test(u.trim());
    if (!e.PUBLIC_URL || !e.PUBLIC_URL.startsWith("https://") || local(e.PUBLIC_URL)) {
      problems.push("PUBLIC_URL: set the server's public https:// address");
    }
    const origins = e.CORS_ORIGINS.split(",").map((s) => s.trim()).filter(Boolean);
    if (!origins.length || origins.some((o) => !o.startsWith("https://") || local(o))) {
      problems.push("CORS_ORIGINS: list the add-in's public https:// origin(s), not localhost");
    }
    if (problems.length) throw new Error(`Invalid configuration for production:\n${problems.map((p) => `  - ${p}`).join("\n")}`);
  }
  const tls = e.TLS_CERT_FILE && e.TLS_KEY_FILE
    ? { cert: e.TLS_CERT_FILE, key: e.TLS_KEY_FILE }
    : e.NODE_ENV === "development" ? devTls() : null;
  const scheme = tls ? "https" : "http";
  const host = e.HOST === "0.0.0.0" || e.HOST === "127.0.0.1" ? "localhost" : e.HOST;
  return {
    ...e,
    isProd: e.NODE_ENV === "production",
    corsOrigins: e.CORS_ORIGINS.split(",").map((s) => s.trim()).filter(Boolean),
    publicUrl: (e.PUBLIC_URL ?? `${scheme}://${host}:${e.PORT}`).replace(/\/+$/, ""),
    tls,
  };
}
