import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { sendExpiryReminders } from "../src/billing/reminders.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const DAY = 24 * 3600_000;
let t: TestApp;
let userId: string;

beforeEach(async () => {
  t = await makeApp();
  const { body } = await register(t.app);
  userId = body.user.id;
});
afterEach(() => t.app.close());

const link = (tg = "5551") => t.s.db.prepare("UPDATE users SET telegram_id = ? WHERE id = ?").run(tg, userId);
const endsIn = (ms: number, product: "word" | "excel" = "word") =>
  t.s.subs.set(userId, product, new Date(Date.now() + ms).toISOString(), 42);
const run = (at = Date.now()) => sendExpiryReminders(t.s.db, t.tg, at);

describe("expiry reminders", () => {
  it("tells a linked buyer 3 days before and again on the last day, once each", async () => {
    link();
    endsIn(2.5 * DAY);
    expect(await run()).toBe(1);
    expect(t.tg.sent.at(-1)).toMatchObject({ chatId: "5551" });
    expect(t.tg.sent.at(-1)?.text).toContain("3 kundan keyin");
    expect(t.tg.sent.at(-1)?.text).toContain("42 AI birlik");
    expect(await run()).toBe(0); // the same stage: not again

    expect(await run(Date.now() + 2 * DAY)).toBe(1); // half a day left
    expect(t.tg.sent.at(-1)?.text).toContain("24 soat ichida");
    expect(await run(Date.now() + 2.2 * DAY)).toBe(0);
  });

  it("reminds again after the subscription is extended", async () => {
    link();
    endsIn(0.5 * DAY);
    expect(await run()).toBe(1);
    t.s.subs.extend(userId, "word", 30, 80);
    expect(await run()).toBe(0); // 30 days away now
    expect(await run(Date.now() + 30 * DAY)).toBe(1);
  });

  it("skips far, ended, unlinked and blocked subscriptions", async () => {
    endsIn(DAY);
    expect(await run()).toBe(0); // no Telegram
    link();
    t.s.subs.set(userId, "excel", new Date(Date.now() - DAY).toISOString(), 0);
    t.s.db.prepare("UPDATE subscriptions SET expires_at = ? WHERE product = 'word'").run(new Date(Date.now() + 10 * DAY).toISOString());
    expect(await run()).toBe(0);
    endsIn(DAY);
    t.s.db.prepare("UPDATE users SET blocked_at = ? WHERE id = ?").run(new Date().toISOString(), userId);
    expect(await run()).toBe(0);
  });

  it("does nothing without a bot", async () => {
    link();
    endsIn(DAY);
    expect(await sendExpiryReminders(t.s.db, null)).toBe(0);
  });
});
