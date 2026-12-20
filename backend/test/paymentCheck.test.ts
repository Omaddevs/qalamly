import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { autoDecision, cardParts, CHECK_DEFAULTS, cleanReading, evaluate, nameFits, type Reading, type ReceiptReader } from "../src/billing/check.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let admin: string;
let auth: Record<string, string>;

const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");
const png = (extra = "") => Buffer.concat([PNG, Buffer.from(extra)]).toString("base64");
const adminSend = (method: "POST" | "PUT", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });
const pay = (payload: object) => t.app.inject({ method: "POST", url: "/billing/payments", headers: auth, payload });

/** "2026-12-17 10:05" in Tashkent, a minute ago. */
const justNow = () => {
  const d = new Date(Date.now() - 60_000 + 5 * 3600_000);
  return d.toISOString().slice(0, 16).replace("T", " ");
};

/** A fake model: reads every receipt as `over` on top of a clean one for the buyer's sum. */
function reader(over: (sum: number) => Partial<Reading> = () => ({})): ReceiptReader & { calls: number } {
  const r = {
    model: "test",
    calls: 0,
    async read() {
      r.calls++;
      const p = t.s.db.prepare("SELECT pay_amount FROM payments ORDER BY created_at DESC, rowid DESC LIMIT 1").get() as { pay_amount: number };
      const reading = cleanReading({
        is_receipt: true, status: "success", amount: p.pay_amount, currency: "UZS", recipient_card: "9860 **** **** 9012",
        recipient_name: "ALI V.", paid_at: justNow(), transaction_id: `TX-${r.calls}-998877`, tampering: [], confidence: 0.95,
      });
      return { reading: { ...reading, ...over(p.pay_amount) }, model: "test" };
    },
  };
  return r;
}

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS, PAYMENTS_CHAT_ID: "777" });
  const login = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  admin = `qalamly_adm=${login.cookies.find((x) => x.name === "qalamly_adm")?.value}`;
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
  await adminSend("PUT", "/admin/settings/cards", { humo: { number: "9860 1234 5678 9012", holder: "Ali Valiyev", enabled: true } });
});

/** The check is off by default; most tests turn it on. */
const checkOn = () => adminSend("PUT", "/admin/settings/check", { ai: true, auto: true });
afterEach(() => t.app.close());

describe("AI receipt check", () => {
  it("a clean receipt for the exact sum is approved by itself, and the admin can take it back", async () => {
    t.s.paymentCheck.useReader(reader());
    await checkOn();
    expect(CHECK_DEFAULTS.autoMax).toBeGreaterThanOrEqual(199_000 + 999);
    const res = await pay({ product: "excel", method: "humo", receipt: { data: png() } });
    expect(res.json().checking).toBe(true);
    await t.s.paymentCheck.idle();

    const p = (await t.app.inject({ url: "/billing", headers: auth })).json().payments[0];
    expect(p).toMatchObject({ status: "approved", decidedBy: "auto" });
    expect(t.tg.sent.at(-1)?.text).toContain("Avtomatik tasdiqlandi");
    expect(t.tg.sent.at(-1)?.text).toContain("Summa aniq mos");
    let me = (await t.app.inject({ url: "/me", headers: auth })).json().user;
    expect(me.subscriptions.excel).toMatchObject({ active: true, unitsLeft: 65 });

    const listed = (await t.app.inject({ url: "/admin/payments?status=approved", headers: { cookie: admin } })).json().items[0];
    expect(listed.check).toMatchObject({ state: "done", verdict: "exact", auto: { ok: true } });

    const revoked = await adminSend("POST", `/admin/payments/${p.id}/revoke`, { reason: "Pul tushmagan" });
    expect(revoked.json().payment).toMatchObject({ status: "rejected", reason: "Pul tushmagan" });
    me = (await t.app.inject({ url: "/me", headers: auth })).json().user;
    expect(me.subscriptions.excel).toMatchObject({ active: false });
    expect((await adminSend("POST", `/admin/payments/${p.id}/revoke`, { reason: "yana" })).json().error.code).toBe("NOT_APPROVED");
  });

  it("anything doubtful waits for the admin, with the reasons", async () => {
    t.s.paymentCheck.useReader(reader(() => ({ recipientCard: "8600 **** **** 1111" })));
    await checkOn();
    await pay({ product: "word", method: "humo", receipt: { data: png("a") } });
    await t.s.paymentCheck.idle();
    const item = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json().items[0];
    expect(item.status).toBe("pending");
    expect(item.check.auto.ok).toBe(false);
    expect(item.check.flags.find((f: { k: string }) => f.k === "card")).toMatchObject({ level: "bad" });
    expect(t.tg.sent.at(-1)?.text).toContain("BIZNIKI EMAS");
    expect(t.tg.sent.at(-1)?.text).toContain("Yangi toʻlov");
  });

  it("a sum above the admin's limit waits; the admin can turn auto-approval off", async () => {
    t.s.paymentCheck.useReader(reader());
    await checkOn();
    await adminSend("PUT", "/admin/settings/check", { autoMax: 100_000 });
    await pay({ product: "word", tier: "pro", method: "humo", receipt: { data: png("p") } });
    await t.s.paymentCheck.idle();
    let item = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json().items[0];
    expect(item.status).toBe("pending");
    expect(item.check.auto.why.join(" ")).toContain("avto-chegaradan");

    const saved = (await adminSend("PUT", "/admin/settings/check", { auto: false })).json().check;
    expect(saved).toMatchObject({ ai: true, auto: false, autoMax: 100_000 });
    await pay({ product: "excel", method: "humo", receipt: { data: png("q") } });
    await t.s.paymentCheck.idle();
    item = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json().items.find((x: { product: string }) => x.product === "excel");
    expect(item.status).toBe("pending");

    // A recheck reads again and never approves.
    const again = (await adminSend("POST", `/admin/payments/${item.id}/recheck`)).json().payment;
    expect(again).toMatchObject({ status: "pending", check: { state: "done", auto: { ok: false } } });
  });

  it("by default (the check off) the receipt goes straight to the admins, even with a model", async () => {
    const r = reader();
    t.s.paymentCheck.useReader(r);
    const res = await pay({ product: "excel", method: "humo", receipt: { data: png("z") } });
    expect(res.json().checking).toBe(false);
    expect(r.calls).toBe(0);
    expect(t.tg.sent.at(-1)?.text).toContain("Yangi toʻlov");
    const item = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json().items[0];
    expect(item).toMatchObject({ status: "pending", check: null });
  });

  it("a model failure leaves the payment for the admin", async () => {
    t.s.paymentCheck.useReader({ model: "test", read: async () => { throw new Error("down"); } });
    await checkOn();
    await pay({ product: "excel", method: "humo", receipt: { data: png("e") } });
    await t.s.paymentCheck.idle();
    const item = (await t.app.inject({ url: "/admin/payments", headers: { cookie: admin } })).json().items[0];
    expect(item).toMatchObject({ status: "pending", check: { state: "error" } });
    expect(t.tg.sent.at(-1)?.text).toContain("qoʻlda tekshiring");
  });
});

describe("comparing a receipt with its order", () => {
  const o = { amount: 49_000, payAmount: 49_123, card: { number: "9860123456789012", holder: "Ali Valiyev" }, createdAt: new Date().toISOString() };
  const base = cleanReading({ is_receipt: true, status: "success", amount: 49_123, recipient_card: "9860 **** **** 9012", recipient_name: "АЛИ В.", paid_at: justNow(), tampering: [], confidence: 0.9 });
  const stats = { blocked: false, badBefore: 0, userToday: 0, dayTotal: 0 };

  it("reads card masks and names in both alphabets", () => {
    expect(cardParts("9860 **** **** 9012")).toEqual({ last4: "9012", first: "9860" });
    expect(cardParts("•• 9012")).toEqual({ last4: "9012", first: null });
    expect(nameFits("АЛИ В.", "Ali Valiyev")).toBe(true);
    expect(nameFits("BOBUR K.", "Ali Valiyev")).toBe(false);
  });

  it("only the exact sum with all green may pass", () => {
    const ok = evaluate({ o, reading: base });
    expect(ok.verdict).toBe("exact");
    expect(autoDecision({ settings: CHECK_DEFAULTS, check: ok, stats }).ok).toBe(false); // off by default
    const on = { ...CHECK_DEFAULTS, ai: true, auto: true };
    expect(autoDecision({ settings: on, check: ok, stats }).ok).toBe(true);

    const enough = evaluate({ o, reading: { ...base, amount: 49_000 } });
    expect(enough.verdict).toBe("enough");
    expect(autoDecision({ settings: on, check: enough, stats }).ok).toBe(false);

    const edited = evaluate({ o, reading: { ...base, tampering: ["summa boshqa shriftda"] } });
    expect(autoDecision({ settings: on, check: edited, stats }).ok).toBe(false);

    const later = evaluate({ o: { ...o, createdAt: new Date(Date.now() - 3 * 3600_000).toISOString() }, reading: base });
    expect(later.flags.find((f) => f.k === "date")?.level).toBe("bad");

    expect(autoDecision({ settings: on, check: ok, stats: { ...stats, userToday: 2 } }).ok).toBe(false);
    expect(autoDecision({ settings: on, check: ok, stats: { ...stats, badBefore: 1 } }).ok).toBe(false);
  });
});

describe("a receipt used twice", () => {
  const approve = (id: string, payload: object = {}) => adminSend("POST", `/admin/payments/${id}/approve`, payload);
  const pending = async () => (await t.app.inject({ url: "/admin/payments?status=pending", headers: { cookie: admin } })).json().items as { id: string }[];

  it("refuses to approve a second payment with the same transaction number, unless the admin insists", async () => {
    t.s.paymentCheck.useReader(reader(() => ({ txId: "TX 123-456-789" })));
    await adminSend("PUT", "/admin/settings/check", { ai: true, auto: false });
    await pay({ product: "word", method: "humo", receipt: { data: png("a") } });
    await t.s.paymentCheck.idle();
    const [first] = await pending();
    expect((await approve(first!.id)).statusCode).toBe(200);

    // the same transfer, a different file (cropped / saved again)
    await pay({ product: "excel", method: "humo", receipt: { data: png("b") } });
    await t.s.paymentCheck.idle();
    const [second] = await pending();
    const listed = (await t.app.inject({ url: "/admin/payments?status=pending", headers: { cookie: admin } })).json().items[0];
    expect(JSON.stringify(listed.check.flags)).toContain("tranzaksiya raqami avval ishlatilgan");

    const refused = await approve(second!.id);
    expect(refused.statusCode).toBe(409);
    expect(refused.json().error.code).toBe("RECEIPT_TX_USED");
    expect(refused.json().error.message).toContain(first!.id.slice(-6));
    expect((await approve(second!.id, { force: true })).statusCode).toBe(200);
  });

  it("a donation's receipt cannot pay for a subscription", async () => {
    const data = png("donated");
    const d = await t.app.inject({ method: "POST", url: "/donations", headers: auth, payload: { amount: 10_000, method: "humo", receipt: { data } } });
    expect(d.statusCode).toBe(201);
    const res = await pay({ product: "word", method: "humo", receipt: { data } });
    expect(res.statusCode).toBe(409);
    expect(res.json().error.code).toBe("RECEIPT_DUPLICATE");
  });
});
