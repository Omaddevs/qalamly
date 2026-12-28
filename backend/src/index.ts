// Entry point: load config, open the database, start the HTTP server and the Telegram bot,
// and shut everything down cleanly on SIGINT / SIGTERM.

import { setDefaultResultOrder } from "node:dns";
import { setDefaultAutoSelectFamilyAttemptTimeout } from "node:net";
import { aiKeyWatch, type KeyState } from "./ai/keyWatch.js";
import { ClaudeAi } from "./ai/service.js";
import { createReceiptReader } from "./billing/check.js";
import { sendExpiryReminders } from "./billing/reminders.js";
import { buildApp } from "./app.js";
import { telegramApi } from "./auth/telegram.js";
import { loadConfig } from "./config.js";
import { openDb, sweep } from "./db.js";
import { makeServices } from "./services.js";

// Outgoing connections (Telegram, Claude, Google). The server has no IPv6, and Node gives each
// address only 250 ms before trying the next: a slow handshake to an IPv4 address then failed as
// ETIMEDOUT ("telegram polling failed", 30 times a day). Try IPv4 first and give it time.
setDefaultResultOrder("ipv4first");
setDefaultAutoSelectFamilyAttemptTimeout(5_000);

async function main() {
  const config = loadConfig();
  const db = openDb(config.DATABASE_PATH);
  const ai = config.ANTHROPIC_API_KEY ? new ClaudeAi(config.ANTHROPIC_API_KEY, config.ANTHROPIC_MODEL, undefined, config.LITE_MODEL) : null;
  const tg = config.TELEGRAM_BOT_TOKEN && config.TELEGRAM_BOT_USERNAME
    ? telegramApi(config.TELEGRAM_BOT_TOKEN, config.TELEGRAM_BOT_USERNAME)
    : null;
  const receipts = config.ANTHROPIC_API_KEY ? createReceiptReader(config.ANTHROPIC_API_KEY, config.RECEIPT_MODEL) : null;
  const services = makeServices(config, db, { ai, telegram: tg, receipts });
  const { app, telegram } = await buildApp(services);

  const stop = new AbortController();
  const bot = telegram?.run(stop.signal);
  const hourly = () => {
    sweep(db);
    sendExpiryReminders(db, tg).catch((err: unknown) => app.log.warn({ err }, "expiry reminders failed"));
  };
  const sweeper = setInterval(hourly, 60 * 60_000);
  hourly();

  if (!ai) app.log.warn("ANTHROPIC_API_KEY is not set: AI endpoints answer AI_NOT_CONFIGURED");
  // A refused API key or credit that ran out stops all AI for everyone: tell the team's chat, and check the key now.
  aiKeyWatch.setNotify((text) => {
    app.log.error({ problem: aiKeyWatch.problem }, "Anthropic AI state changed (key refused, credit out, or working again): see the team chat");
    const chat = services.settings.paymentsChat()?.id;
    if (tg && chat) tg.sendMessage(chat, text).catch((err: unknown) => app.log.warn({ err }, "AI key alarm: Telegram failed"));
  });
  aiKeyWatch.setStore({
    load: () => services.settings.get<KeyState>("ai_key"),
    save: (state) => services.settings.set("ai_key", state),
  });
  if (config.ANTHROPIC_API_KEY) {
    void aiKeyWatch.check(config.ANTHROPIC_API_KEY).then((r) => {
      if (r === "refused") app.log.error("ANTHROPIC_API_KEY is refused by Anthropic: every AI request will fail until it is replaced");
      else if (r === "ok") app.log.info("ANTHROPIC_API_KEY accepted");
    });
  }
  if (!config.PAY_TAIL_SECRET && config.NODE_ENV === "production") app.log.warn("PAY_TAIL_SECRET is not set: payment tails come from JWT_SECRET, so rotating it changes every buyer's sum");
  if (!tg) app.log.info("Telegram bot not configured: Telegram sign-in is off");
  if (!config.tls) app.log.warn("Serving plain HTTP: the add-in in Word needs HTTPS (set TLS_CERT_FILE / TLS_KEY_FILE)");

  await app.listen({ host: config.HOST, port: config.PORT });
  app.log.info(`qalam backend ready at ${config.publicUrl}`);

  let closing = false;
  const shutdown = async (signal: string) => {
    if (closing) return;
    closing = true;
    app.log.info({ signal }, "shutting down");
    stop.abort();
    clearInterval(sweeper);
    const force = setTimeout(() => process.exit(1), 10_000).unref();
    try {
      await app.close();
      await bot;
      db.close();
    } finally {
      clearTimeout(force);
      process.exit(0);
    }
  };
  process.on("SIGINT", () => void shutdown("SIGINT"));
  process.on("SIGTERM", () => void shutdown("SIGTERM"));
}

main().catch((err: unknown) => {
  console.error(err instanceof Error ? err.message : err);
  process.exit(1);
});
