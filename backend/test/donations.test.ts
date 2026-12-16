import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { tashkentDayStart, tashkentMonthStart, tashkentWeekStart } from "../src/billing/donations.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let admin: string;
let auth: Record<string, string>;
let userId: string;

// A 1×1 PNG: a receipt the server accepts; extra bytes make each one a different file.
const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");
const png = (extra = "") => Buffer.concat([PNG, Buffer.from(extra)]).toString("base64");

const adminCall = (method: "GET" | "POST" | "PUT", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });
const donate = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/donations", headers, payload });
const gift = (over: object = {}) => ({ amount: 15_000, method: "humo", name: "Aziza", message: "Omad!", public: true, receipt: { data: png(Math.random().toString()) }, ...over });

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS, PAYMENTS_CHAT_ID: "777" });
  const login = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  admin = `qalamly_adm=${login.cookies.find((x) => x.name === "qalamly_adm")?.value}`;
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
  userId = body.user.id;
  await adminCall("PUT", "/admin/settings/cards", { humo: { number: "9860 1234 5678 9012", holder: "Ali Valiyev", enabled: true } });
});
afterEach(() => t.app.close());

describe("the public donation info", () => {
  it("shows the cards, presets, an empty goal and wall, without signing in", async () => {
    const res = await t.app.inject({ url: "/donations" });
    expect(res.statusCode).toBe(200);
    const b = res.json();
    expect(b).toMatchObject({
      enabled: true, presets: [5_000, 15_000, 30_000, 50_000, 100_000], min: 1_000, receiptMaxMb: 5,
      methods: [{ id: "humo", number: "9860123456789012", holder: "Ali Valiyev" }],
      goal: { amount: 3_000_000, raised: 0, supporters: 0 }, supporters: 0, wall: [],
    });
  });
});

describe("sending a gift", () => {
  it("needs an account", async () => {
    expect((await donate(gift(), {})).statusCode).toBe(401);
  });

  it("is saved as pending, the team hears about it, the donor sees it", async () => {
    const res = await donate(gift());
    expect(res.statusCode).toBe(201);
    expect(res.json().donation).toMatchObject({ amount: 15_000, status: "pending", name: "Aziza", message: "Omad!", public: true });
    const notice = t.tg.sent.find((m) => m.chatId === "777");
    expect(notice?.text).toContain("Yangi donat");
    expect(notice?.text).toContain("15 000");
    const mine = (await t.app.inject({ url: "/donations/mine", headers: auth })).json();
    expect(mine.donations).toHaveLength(1);
  });

  it("uses the account's name when none is given and cleans the text", async () => {
    const res = await donate(gift({ name: "  ", message: "Salom\n\n  dunyo\u0007" }));
    expect(res.json().donation).toMatchObject({ name: "Ali", message: "Salom dunyo" });
  });

  it("refuses a sum out of range, a card that is off, a non-receipt, the same receipt twice", async () => {
    expect((await donate(gift({ amount: 500 }))).json().error.code).toBe("DONATE_RANGE");
    expect((await donate(gift({ method: "uzcard" }))).json().error.code).toBe("PAY_METHOD_OFF");
    expect((await donate(gift({ receipt: { data: Buffer.from("hello").toString("base64") } }))).json().error.code).toBe("RECEIPT_TYPE");
    const same = gift();
    expect((await donate(same)).statusCode).toBe(201);
    expect((await donate(same)).json().error.code).toBe("RECEIPT_DUPLICATE");
  });

  it("allows only a few waiting at once", async () => {
    for (let i = 0; i < 3; i++) expect((await donate(gift())).statusCode).toBe(201);
    const over = await donate(gift());
    expect(over.statusCode).toBe(429);
    expect(over.json().error.code).toBe("DONATE_PENDING");
  });

  it("is refused while the team has donations switched off", async () => {
    await adminCall("PUT", "/admin/donation-settings", { enabled: false });
    expect((await t.app.inject({ url: "/donations" })).json().enabled).toBe(false);
    expect((await donate(gift())).json().error.code).toBe("DONATE_OFF");
  });
});

describe("the admin's check", () => {
  it("approves with the sum that arrived: goal, wall and totals follow", async () => {
    const { donation } = (await donate(gift())).json();
    const list = (await adminCall("GET", "/admin/donations")).json();
    expect(list.counts.pending).toBe(1);
    expect(list.items[0]).toMatchObject({ id: donation.id, card: { number: "9860123456789012" }, user: { id: userId } });

    const receipt = await adminCall("GET", `/admin/donations/${donation.id}/receipt`);
    expect(receipt.headers["content-type"]).toBe("image/png");

    const ok = await adminCall("POST", `/admin/donations/${donation.id}/approve`, { amount: 14_000 });
    expect(ok.json().donation).toMatchObject({ status: "approved", amount: 14_000 });
    expect((await adminCall("POST", `/admin/donations/${donation.id}/approve`, {})).json().error.code).toBe("NOT_PENDING");

    const pub = (await t.app.inject({ url: "/donations" })).json();
    expect(pub.goal).toMatchObject({ raised: 14_000, supporters: 1 });
    expect(pub.wall).toEqual([expect.objectContaining({ name: "Aziza", message: "Omad!", amount: 14_000 })]);
    expect(pub.wall[0]).not.toHaveProperty("user");

    const after = (await adminCall("GET", "/admin/donations?status=approved")).json();
    expect(after.periods.day).toEqual({ n: 1, som: 14_000 });
    expect(after.periods.month.som).toBe(14_000);
    expect(after.periods.days.at(-1).som).toBe(14_000);
    expect(after.amounts.approved).toBe(14_000);
  });

  it("hides a gift from the wall and shows it again", async () => {
    const { donation } = (await donate(gift())).json();
    await adminCall("POST", `/admin/donations/${donation.id}/approve`);
    await adminCall("POST", `/admin/donations/${donation.id}/public`, { public: false });
    expect((await t.app.inject({ url: "/donations" })).json().wall).toEqual([]);
    await adminCall("POST", `/admin/donations/${donation.id}/public`, { public: true });
    expect((await t.app.inject({ url: "/donations" })).json().wall).toHaveLength(1);
  });

  it("a private gift counts toward the goal but stays off the wall", async () => {
    const { donation } = (await donate(gift({ public: false }))).json();
    await adminCall("POST", `/admin/donations/${donation.id}/approve`);
    const pub = (await t.app.inject({ url: "/donations" })).json();
    expect(pub.goal.raised).toBe(15_000);
    expect(pub.wall).toEqual([]);
  });

  it("rejects with a reason the donor sees, and a rejected one gets no note", async () => {
    const { donation } = (await donate(gift())).json();
    const res = await adminCall("POST", `/admin/donations/${donation.id}/reject`, { reason: "Pul tushmagan" });
    expect(res.json().donation).toMatchObject({ status: "rejected", reason: "Pul tushmagan" });
    expect((await t.app.inject({ url: "/donations/mine", headers: auth })).json().donations[0].reason).toBe("Pul tushmagan");
    expect((await adminCall("POST", `/admin/donations/${donation.id}/reply`, { text: "Rahmat" })).json().error.code).toBe("DONATION_REJECTED");
    // a rejected receipt may be sent again
    expect((await t.app.inject({ url: "/donations" })).json().goal.raised).toBe(0);
  });

  it("writes a thank-you note the donor sees in the add-in and in Telegram", async () => {
    t.s.db.prepare("UPDATE users SET telegram_id = '4242' WHERE id = ?").run(userId);
    const { donation } = (await donate(gift())).json();
    await adminCall("POST", `/admin/donations/${donation.id}/approve`);
    expect(t.tg.sent.some((m) => m.chatId === "4242" && m.text.includes("haqiqiy homiysiz"))).toBe(true);
    const res = await adminCall("POST", `/admin/donations/${donation.id}/reply`, { text: "Katta rahmat, Aziza!" });
    expect(res.json().donation.reply).toBe("Katta rahmat, Aziza!");
    expect(t.tg.sent.some((m) => m.chatId === "4242" && m.text.includes("Katta rahmat, Aziza!"))).toBe(true);
    expect((await t.app.inject({ url: "/donations/mine", headers: auth })).json().donations[0]).toMatchObject({ reply: "Katta rahmat, Aziza!" });
  });

  it("sets the month's goal and keeps a record of every step", async () => {
    const set = await adminCall("PUT", "/admin/donation-settings", { goal: 5_000_000 });
    expect(set.json().settings).toEqual({ enabled: true, goal: 5_000_000 });
    expect((await adminCall("PUT", "/admin/donation-settings", { goal: 5 })).statusCode).toBe(400);
    expect((await t.app.inject({ url: "/donations" })).json().goal.amount).toBe(5_000_000);
    const { donation } = (await donate(gift())).json();
    await adminCall("POST", `/admin/donations/${donation.id}/approve`);
    const log = (await adminCall("GET", "/admin/audit")).json();
    expect(log.items.map((x: { action: string }) => x.action)).toEqual(expect.arrayContaining(["donation.approve", "settings.donations"]));
  });

  it("needs the admin session", async () => {
    expect((await t.app.inject({ url: "/admin/donations" })).statusCode).toBe(401);
  });

  it("keeps the gift when the account is deleted", async () => {
    const { donation } = (await donate(gift())).json();
    await adminCall("POST", `/admin/donations/${donation.id}/approve`);
    await t.app.inject({ method: "DELETE", url: `/admin/users/${userId}`, headers: { cookie: admin }, payload: { confirm: userId } });
    const list = (await adminCall("GET", "/admin/donations?status=all")).json();
    expect(list.items[0]).toMatchObject({ id: donation.id, user: null });
    expect((await t.app.inject({ url: "/donations" })).json().goal.raised).toBe(15_000);
  });
});

describe("Tashkent periods", () => {
  it("starts the day, the week (Monday) and the month at Tashkent midnight", () => {
    // Wednesday 2026-12-16 02:00 in Tashkent = Tuesday 21:00 UTC
    const now = new Date("2026-12-15T21:00:00.000Z");
    expect(tashkentDayStart(now).toISOString()).toBe("2026-12-15T19:00:00.000Z");
    expect(tashkentWeekStart(now).toISOString()).toBe("2026-12-13T19:00:00.000Z");
    expect(tashkentMonthStart(now).toISOString()).toBe("2026-11-30T19:00:00.000Z");
  });
});
