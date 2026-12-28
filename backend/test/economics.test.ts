import { beforeEach, describe, expect, it } from "vitest";
import { costMicros } from "../src/ai/pricing.js";
import { DEFAULT_TIERS, UNIT_COST_SOM } from "../src/billing/products.js";
import { migrate, openDb } from "../src/db.js";
import { AppError } from "../src/errors.js";
import { nextWeekIso, weekStart } from "../src/me/quota.js";
import { makeApp, register, type TestApp } from "./helpers.js";

let t: TestApp;
let auth: Record<string, string>;
let userId: string;
const chat = () => t.app.inject({ method: "POST", url: "/ai/chat", headers: auth, payload: { messages: [{ role: "user", text: "Salom" }] } });
const word = async () => (await t.app.inject({ url: "/me/subscription", headers: auth })).json().usage.products.word;
const day = () => new Date().toISOString().slice(0, 10);
/** Makes the next answers report these output tokens ($10 per 1M). */
const answers = (output: number) => {
  t.ai.chat = async () => ({ text: "Javob", truncated: false, actions: [], usage: { input: 0, output } });
};

beforeEach(async () => {
  t = await makeApp();
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
  userId = body.user.id;
});

describe("the plans always earn", () => {
  it("every unit at its highest cost, after 4% tax", () => {
    for (const p of Object.values(DEFAULT_TIERS)) expect(p.price * 0.96 - p.monthlyUnits * UNIT_COST_SOM).toBeGreaterThan(p.price * 0.1);
  });

  it("prices cached tokens apart", () => {
    expect(costMicros({ input: 1_000, output: 1_000, cacheWrite: 1_000, cacheRead: 1_000 }, "claude-sonnet-5-5")).toBe(2_000 + 10_000 + 2_500 + 100);
    expect(costMicros({ input: 0, output: 1 }, "some-new-model")).toBe(20);
  });
});

describe("settling a request", () => {
  it("a dear request takes more of the subscription, never below zero", async () => {
    t.s.subs.set(userId, "word", "2099-01-01T00:00:00.000Z", 10);
    answers(200_000); // $2 at 12 500 = 25 000 söm = 57 units
    expect((await chat()).statusCode).toBe(200);
    expect((await word()).subscription.unitsLeft).toBe(0);
    t.s.subs.set(userId, "word", "2099-01-01T00:00:00.000Z", 10);
    answers(10_000); // $0.10 = 1 250 söm = 3 units
    await chat();
    expect((await word()).subscription.unitsLeft).toBe(7);
  });

  it("a cheap one takes only its price", async () => {
    answers(1_000);
    await chat();
    expect((await word()).free).toMatchObject({ used: 2, remaining: 4 });
  });

  it("an answer the user stopped keeps its units", async () => {
    const ticket = t.s.quota.take(t.s.users.byId(userId)!, "word", 2);
    t.s.quota.recordEstimate(ticket);
    expect(t.s.quota.freeBudget().spent).toBe(2 * UNIT_COST_SOM);
  });
});

describe("free use", () => {
  it("counts the whole week, not last week, and comes back on Monday", async () => {
    const monday = weekStart();
    const before = new Date(`${monday}T00:00:00.000Z`);
    before.setUTCDate(before.getUTCDate() - 1);
    const add = t.s.db.prepare("INSERT INTO product_usage (user_id, day, product, requests, units) VALUES (?, ?, 'word', 9, ?)");
    add.run(userId, before.toISOString().slice(0, 10), 100); // last Sunday: does not count
    add.run(userId, monday, 2); // this week's Monday (maybe today): counts
    expect((await word()).free).toMatchObject({ used: 2, remaining: 4 });
    expect((await chat()).statusCode).toBe(200);
    expect((await chat()).statusCode).toBe(200);
    const over = await chat();
    expect(over.statusCode).toBe(429);
    expect(over.json().error.code).toBe("QUOTA_EXCEEDED");
    const { free } = await word();
    expect(free.remaining).toBe(0);
    expect(new Date(free.resetsAt).getUTCDay()).toBe(1);
    expect(free.resetsAt).toMatch(/T00:00:00\.000Z$/);
    expect(free.resetsAt).toBe(nextWeekIso());
  });

  it("finds this week's Monday", () => {
    expect(weekStart(new Date("2026-12-19T23:59:00Z"))).toBe("2026-12-14"); // Saturday
    expect(weekStart(new Date("2026-12-20T10:00:00Z"))).toBe("2026-12-14"); // Sunday
    expect(weekStart(new Date("2026-12-21T00:00:00Z"))).toBe("2026-12-21"); // Monday
    expect(nextWeekIso(new Date("2026-12-20T10:00:00Z"))).toBe("2026-12-21T00:00:00.000Z");
  });

  it("pauses for everyone when its budget is spent, but not for subscribers", async () => {
    t.s.db.prepare("INSERT INTO ai_spend (day, product, source, micros) VALUES (?, 'word', 'free', ?)").run(day(), 4_000_000); // 50 000 söm
    expect((await chat()).json().error.code).toBe("FREE_PAUSED");
    t.s.subs.set(userId, "word", "2099-01-01T00:00:00.000Z", 10);
    expect((await chat()).statusCode).toBe(200);
  });

  it("gives units back when the AI is down", async () => {
    t.ai.fail = new AppError("AI_BUSY", 503);
    await chat();
    expect((await word()).free.used).toBe(0);
    expect(t.s.quota.freeBudget().spent).toBe(0);
  });
});

describe("saved plans", () => {
  const plan = (basic: number) => ({ tiers: { basic: { price: 49_000, monthlyUnits: basic }, standard: { price: 99_000, monthlyUnits: 170 }, pro: { price: 199_000, monthlyUnits: 360 } }, freeWeekly: 5 });
  it("get the new units only where the old defaults were unchanged", () => {
    const db = openDb(":memory:");
    db.prepare("INSERT INTO app_settings VALUES ('plans', ?, '')").run(JSON.stringify({ word: plan(80), excel: plan(100) }));
    const v = (db.prepare("PRAGMA user_version").get() as { user_version: number }).user_version;
    // Back to before the plans' new units (the last migration but four): both later unit changes apply.
    db.exec(`DROP TABLE browser_requests; ALTER TABLE oauth_states DROP COLUMN browser_id; DROP TABLE glossary; DROP TABLE daily_chars; DROP TABLE ai_spend; DROP TABLE bot_users; ALTER TABLE payments DROP COLUMN bot_messages; PRAGMA user_version = ${v - 5}`);
    migrate(db);
    const out = JSON.parse((db.prepare("SELECT value FROM app_settings WHERE key = 'plans'").get() as { value: string }).value);
    expect(out.word.tiers).toMatchObject({ basic: { monthlyUnits: 65 }, standard: { monthlyUnits: 160 }, pro: { monthlyUnits: 355 } });
    expect(out.word.freeWeekly).toBe(5);
    expect(out.excel).toEqual(plan(100));
  });
});

describe("a connection that ends early", () => {
  /** Streams a chat over a real socket and closes it: before the first words, or after them. */
  async function cut(afterText: boolean) {
    t.ai.chat = (_input, opts) => new Promise((_resolve, reject) => {
      const signal = (opts as { signal?: AbortSignal }).signal!;
      if (afterText) opts?.onText?.("Ja");
      signal.addEventListener("abort", () => reject(Object.assign(new Error("aborted"), { name: "AbortError" })));
    });
    const base = await t.app.listen({ port: 0, host: "127.0.0.1" });
    const ctrl = new AbortController();
    const res = await fetch(`${base}/ai/chat/stream`, {
      method: "POST", signal: ctrl.signal, headers: { ...auth, "content-type": "application/json" },
      body: JSON.stringify({ messages: [{ role: "user", text: "Salom" }] }),
    });
    const reader = res.body!.getReader();
    let seen = "";
    while (!seen.includes(afterText ? "delta" : ": open")) seen += new TextDecoder().decode((await reader.read()).value);
    ctrl.abort();
    await new Promise((r) => setTimeout(r, 100));
    const used = (await word()).free.used as number;
    await t.app.close();
    return used;
  }

  it("gives the units back when nothing of the answer arrived", async () => {
    expect(await cut(false)).toBe(0);
  });

  it("keeps them once the user was reading the answer", async () => {
    expect(await cut(true)).toBeGreaterThan(0);
  });
});
