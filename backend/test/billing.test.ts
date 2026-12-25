import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { DEFAULT_TIERS, MIN_PERIOD_PROFIT, periodCost, periodPlans, TIERS } from "../src/billing/products.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let admin: string;
let auth: Record<string, string>;
let userId: string;

// A 1×1 PNG: a receipt the server accepts.
const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");
const png = (extra = "") => Buffer.concat([PNG, Buffer.from(extra)]).toString("base64");

const adminSend = (method: "POST" | "PUT", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });
const pay = (payload: object) => t.app.inject({ method: "POST", url: "/billing/payments", headers: auth, payload });
const chat = (headers: Record<string, string> = {}) =>
  t.app.inject({ method: "POST", url: "/ai/chat", headers: { ...auth, ...headers }, payload: { messages: [{ role: "user", text: "Salom" }] } });

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS, PAYMENTS_CHAT_ID: "777" });
  const login = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  const c = login.cookies.find((x) => x.name === "qalamly_adm");
  admin = `qalamly_adm=${c?.value}`;
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
  userId = body.user.id;
});
afterEach(() => t.app.close());

async function withCards() {
  const res = await adminSend("PUT", "/admin/settings/cards", {
    humo: { number: "9860 1234 5678 9012", holder: "Ali Valiyev", enabled: true },
    uzcard: { number: "8600", holder: "", enabled: true },
  });
  expect(res.statusCode).toBe(400); // an incomplete card number
  await adminSend("PUT", "/admin/settings/cards", { humo: { number: "9860 1234 5678 9012", holder: "Ali Valiyev", enabled: true } });
}

describe("free allowance per app", () => {
  // The test server allows 6 free units a day in each app; a short chat costs 2.
  it("Word and Excel each have their own", async () => {
    for (let i = 0; i < 3; i++) expect((await chat()).statusCode).toBe(200);
    const over = await chat();
    expect(over.statusCode).toBe(429);
    expect(over.json().error.code).toBe("QUOTA_EXCEEDED");
    expect(over.json().error.message).toContain("Word");
    expect((await chat({ "x-qalam-app": "excel" })).statusCode).toBe(200);
    const sub = (await t.app.inject({ url: "/me/subscription", headers: auth })).json();
    expect(sub.usage.products.word.free).toMatchObject({ used: 6, remaining: 0 });
    expect(sub.usage.products.excel.free).toMatchObject({ used: 2, remaining: 4 });
    expect(sub.usage.requests).toBe(4);
  });

  it("a formula is always Excel's", async () => {
    await t.app.inject({ method: "POST", url: "/ai/formula", headers: auth, payload: { mode: "write", request: "B ni qoʻsh", lang: "uz" } });
    const sub = (await t.app.inject({ url: "/me/subscription", headers: auth })).json();
    expect(sub.usage.products).toMatchObject({ word: { free: { used: 0 } }, excel: { free: { used: 1 } } });
  });
});

describe("paying by card transfer", () => {
  it("shows prices, cards and the buyer's own sum", async () => {
    await withCards();
    const b = (await t.app.inject({ url: "/billing", headers: auth })).json();
    expect(b.products.map((p: { id: string }) => p.id)).toEqual(["word", "excel", "powerpoint"]);
    expect(b.products[0]).toMatchObject({ periodDays: 30, freeWeekly: 6 });
    expect(b.products[0].tiers).toMatchObject([
      { id: "basic", price: 49_000, monthlyUnits: 65 },
      { id: "standard", price: 99_000, monthlyUnits: 160 },
      { id: "pro", price: 199_000, monthlyUnits: 355 },
    ]);
    expect(b.cards).toEqual([{ id: "humo", number: "9860123456789012", holder: "Ali Valiyev" }]);
    expect(b.tail).toBeGreaterThanOrEqual(1);
    expect(b.tail).toBeLessThanOrEqual(999);
    expect((await t.app.inject({ url: "/billing", headers: auth })).json().tail).toBe(b.tail);
  });

  it("refuses a card that is off and a file that is not a receipt", async () => {
    expect((await pay({ product: "word", method: "humo", receipt: { data: png() } })).json().error.code).toBe("PAY_METHOD_OFF");
    await withCards();
    const txt = await pay({ product: "word", method: "humo", receipt: { data: Buffer.from("salom").toString("base64") } });
    expect(txt.json().error.code).toBe("RECEIPT_TYPE");
  });

  it("a checked receipt turns the app's subscription on; the AI uses its units first", async () => {
    await withCards();
    const res = await pay({ product: "excel", method: "humo", receipt: { data: png() }, note: "Ali V." });
    expect(res.statusCode).toBe(201);
    const p = res.json().payment;
    const tail = (await t.app.inject({ url: "/billing", headers: auth })).json().tail;
    expect(p).toMatchObject({ product: "excel", tier: "basic", status: "pending", amount: 49_000, payAmount: 49_000 + tail, units: 65 });
    expect(t.tg.sent.at(-1)).toMatchObject({ chatId: "777" });
    expect(t.tg.sent.at(-1)?.text).toContain("Excel");
    // The same file again is not a second payment.
    expect((await pay({ product: "excel", method: "humo", receipt: { data: png() } })).json().error.code).toBe("RECEIPT_DUPLICATE");

    const list = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json();
    expect(list.items).toHaveLength(1);
    expect(list.items[0].user.id).toBe(userId);
    const receipt = await t.app.inject({ url: `/admin/payments/${p.id}/receipt`, headers: { cookie: admin } });
    expect(receipt.headers["content-type"]).toBe("image/png");
    expect(receipt.rawPayload.equals(Buffer.from(png(), "base64"))).toBe(true);

    expect((await adminSend("POST", `/admin/payments/${p.id}/approve`)).json().payment.status).toBe("approved");
    expect((await adminSend("POST", `/admin/payments/${p.id}/approve`)).json().error.code).toBe("NOT_PENDING");

    const me = (await t.app.inject({ url: "/me", headers: auth })).json().user;
    expect(me.plan).toBe("pro");
    expect(me.subscriptions.word).toBeNull();
    expect(me.subscriptions.excel).toMatchObject({ active: true, unitsLeft: 65 });

    await chat({ "x-qalam-app": "excel" });
    const sub = (await t.app.inject({ url: "/me/subscription", headers: { ...auth, "x-qalam-app": "excel" } })).json();
    expect(sub.usage.products.excel).toMatchObject({ free: { used: 0 }, subscription: { unitsLeft: 63 }, available: 63 });

    // Paying again while it runs adds the month and its units on top, here for a bigger plan.
    const again = (await pay({ product: "excel", tier: "pro", method: "humo", receipt: { data: png("2") } })).json().payment;
    expect(again).toMatchObject({ tier: "pro", amount: 199_000, units: 355 });
    expect(t.tg.sent.at(-1)?.text).toContain("Pro");
    await adminSend("POST", `/admin/payments/${again.id}/approve`);
    const next = (await t.app.inject({ url: "/me", headers: auth })).json().user.subscriptions.excel;
    expect(next.unitsLeft).toBe(418);
    expect(Math.round((Date.parse(next.expiresAt) - Date.now()) / 86_400_000)).toBe(60);
  });

  it("when the subscription's units run out, no free ones follow: a clear error", async () => {
    await adminSend("POST", `/admin/users/${userId}/subscription`, { action: "set", product: "word", expiresAt: "2099-01-01T00:00:00Z", units: 3 });
    expect((await chat()).statusCode).toBe(200); // subscription: 3 → 1
    const over = await chat();
    expect(over.json().error.code).toBe("SUB_UNITS_EXCEEDED");
  });

  it("gives the units back when the AI fails", async () => {
    await adminSend("POST", `/admin/users/${userId}/subscription`, { action: "set", product: "word", expiresAt: "2099-01-01T00:00:00Z", units: 10 });
    t.ai.fail = new Error("down");
    expect((await chat()).statusCode).toBe(500);
    const me = (await t.app.inject({ url: "/me", headers: auth })).json().user;
    expect(me.subscriptions.word.unitsLeft).toBe(10);
  });

  it("a rejected payment says why; three waiting payments are the most", async () => {
    await withCards();
    const ids: string[] = [];
    for (let i = 0; i < 3; i++) ids.push((await pay({ product: "word", method: "humo", receipt: { data: png(String(i)) } })).json().payment.id);
    expect((await pay({ product: "word", method: "humo", receipt: { data: png("x") } })).json().error.code).toBe("PAYMENTS_PENDING");
    const rej = await adminSend("POST", `/admin/payments/${ids[0]}/reject`, { reason: "Summa tushmagan" });
    expect(rej.json().payment).toMatchObject({ status: "rejected", reason: "Summa tushmagan" });
    const mine = (await t.app.inject({ url: "/billing", headers: auth })).json().payments;
    expect(mine.find((x: { id: string }) => x.id === ids[0])).toMatchObject({ status: "rejected", reason: "Summa tushmagan" });
    expect((await t.app.inject({ url: "/me", headers: auth })).json().user.plan).toBe("free");
  });
});

describe("public price list", () => {
  it("answers without sign-in, with what the admin set", async () => {
    const t = await makeApp();
    const res = await t.app.inject({ method: "GET", url: "/billing/plans" });
    expect(res.statusCode).toBe(200);
    expect(res.headers["cache-control"]).toContain("max-age=300");
    const body = res.json();
    expect(body.periodDays).toBe(30);
    expect(body.products.map((p: { id: string }) => p.id)).toEqual(["word", "excel", "powerpoint"]);
    expect(body.products[0].tiers).toMatchObject([
      { id: "basic", price: 49_000, monthlyUnits: 65 },
      { id: "standard", price: 99_000, monthlyUnits: 160 },
      { id: "pro", price: 199_000, monthlyUnits: 355 },
    ]);
    expect(body.products[0].freeWeekly).toBe(6);
    expect(JSON.stringify(body)).not.toContain("number");
    await t.app.close();
  });
});

describe("daily characters of a subscription", () => {
  const translate = (n: number) => t.app.inject({
    method: "POST", url: "/translate", headers: auth, payload: { texts: ["a".repeat(n)], source: "uz", target: "en" },
  });
  const usage = async () => (await t.app.inject({ url: "/me/subscription", headers: auth })).json().usage.products.word;

  it("translate without units until the day's characters run out, then take units", async () => {
    expect((await usage()).daily).toBeNull();
    t.s.subs.extend(userId, "word", 30, 65);
    for (let i = 0; i < 6; i++) expect((await translate(5_000)).statusCode).toBe(200);
    let u = await usage();
    expect(u.subscription.unitsLeft).toBe(65);
    expect(u.daily.translate).toEqual({ used: 30_000, limit: 30_000 });
    expect(u.daily.spellcheck).toEqual({ used: 0, limit: 30_000 });
    // Over the day's characters: units, as before (5 000 characters → 3).
    expect((await translate(5_000)).statusCode).toBe(200);
    u = await usage();
    expect(u.subscription.unitsLeft).toBe(62);
    expect(u.daily.translate.used).toBe(30_000);
    const ok = await t.app.inject({ method: "POST", url: "/ai/spellcheck", headers: auth, payload: { paragraphs: ["Salom dunyo"] } });
    expect(ok.statusCode).toBe(200);
    expect((await usage()).daily.spellcheck.used).toBe(11);
  });

  it("are given back when the AI fails", async () => {
    t.s.subs.extend(userId, "word", 30, 65);
    t.ai.fail = new Error("down");
    expect((await translate(1_000)).statusCode).not.toBe(200);
    expect((await usage()).daily.translate.used).toBe(0);
  });
});

describe("three months and a year", () => {
  const left = (x: { price: number; units: number; days: number }) => x.price * 0.96 - periodCost(x.units, x.days);

  it("cost what was agreed", () => {
    expect(TIERS.map((t) => periodPlans(DEFAULT_TIERS[t]).map((x) => x.price))).toEqual([
      [49_000, 140_000, 517_000], [99_000, 282_000, 1_045_000], [199_000, 567_000, 2_100_000],
    ]);
    expect(periodPlans(DEFAULT_TIERS.basic)[2]).toEqual({ months: 12, days: 365, units: 780, price: 517_000, save: 12 });
  });

  it("never lose money by the discount, whatever the admin sets", () => {
    for (let price = 5_000; price <= 400_000; price += 5_000) {
      for (let units = 5; units <= 600; units += 5) {
        const [month, ...long] = periodPlans({ price, monthlyUnits: units });
        for (const x of long) {
          expect(x.price).toBeLessThanOrEqual(price * x.months);
          // Either it leaves a profit, or there is no discount at all.
          if (left(x) < MIN_PERIOD_PROFIT) expect(x.price).toBe((month?.price ?? 0) * x.months);
        }
      }
    }
    for (const t of TIERS) for (const x of periodPlans(DEFAULT_TIERS[t])) expect(left(x)).toBeGreaterThan(MIN_PERIOD_PROFIT);
  });

  it("are paid at once and turn the whole period on", async () => {
    await withCards();
    const tail = (await t.app.inject({ url: "/billing", headers: auth })).json().tail;
    const p = (await pay({ product: "word", tier: "basic", months: 12, method: "humo", receipt: { data: png("y") } })).json().payment;
    expect(p).toMatchObject({ amount: 517_000, payAmount: 517_000 + tail, units: 780, days: 365 });
    await adminSend("POST", `/admin/payments/${p.id}/approve`);
    const sub = t.s.subs.get(userId, "word");
    expect(sub?.units_left).toBe(780);
    expect(Math.round((Date.parse(sub?.expires_at ?? "") - Date.now()) / 86_400_000)).toBe(365);
    expect((await pay({ product: "word", tier: "basic", months: 6, method: "humo", receipt: { data: png("z") } })).statusCode).toBe(400);
  });
});
