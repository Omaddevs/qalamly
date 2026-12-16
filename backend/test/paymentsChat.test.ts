import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
let t: TestApp;
let admin: string;

const adminCall = (method: "GET" | "POST" | "PUT", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });
const PNG = Buffer.from("89504e470d0a1a0a0000000d4948445200000001000000010806000000", "hex");

async function setup(env: Record<string, string> = {}) {
  t = await makeApp({ ADMIN_PASSWORD: PASS, ...env });
  const login = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  admin = `qalamly_adm=${login.cookies.find((x) => x.name === "qalamly_adm")?.value}`;
}
afterEach(() => t.app.close());

describe("the bot tells a chat its id", () => {
  beforeEach(() => setup());

  it("answers /chatid in a private chat and in a group", async () => {
    await t.telegram.handleUpdate({ update_id: 1, message: { chat: { id: 4242, type: "private" }, text: "/chatid" } });
    await t.telegram.handleUpdate({ update_id: 2, message: { chat: { id: -1001234567890, type: "supergroup" }, text: "/chatid@qalam_test_bot" } });
    expect(t.tg.sent[0]).toMatchObject({ chatId: "4242" });
    expect(t.tg.sent[0]?.text).toContain("<code>4242</code>");
    expect(t.tg.sent[1]?.text).toContain("Bu guruhning");
    expect(t.tg.sent[1]?.text).toContain("<code>-1001234567890</code>");
  });
});

describe("the payments chat set in the admin panel", () => {
  it("falls back to the environment, then the panel's value wins and can be cleared", async () => {
    await setup({ PAYMENTS_CHAT_ID: "777" });
    expect((await adminCall("GET", "/admin/settings")).json().telegram.chat).toEqual({ id: "777", source: "env" });
    expect((await adminCall("PUT", "/admin/settings/telegram", { chatId: "abc" })).statusCode).toBe(400);
    const set = await adminCall("PUT", "/admin/settings/telegram", { chatId: "-1001234567890" });
    expect(set.json().chat).toEqual({ id: "-1001234567890", source: "panel" });
    expect((await adminCall("GET", "/admin/settings")).json().features.paymentsChat).toBe(true);
    await adminCall("PUT", "/admin/settings/telegram", { chatId: null });
    expect((await adminCall("GET", "/admin/settings")).json().telegram.chat).toBeNull();
  });

  it("sends a test message there, and new donations go there too", async () => {
    await setup();
    expect((await adminCall("POST", "/admin/settings/telegram/test")).statusCode).toBe(400);
    await adminCall("PUT", "/admin/settings/telegram", { chatId: "555000" });
    expect((await adminCall("POST", "/admin/settings/telegram/test")).statusCode).toBe(200);
    expect(t.tg.sent.at(-1)).toMatchObject({ chatId: "555000" });

    await adminCall("PUT", "/admin/settings/cards", { humo: { number: "9860123456789012", holder: "Ali", enabled: true } });
    const { body } = await register(t.app);
    await t.app.inject({
      method: "POST", url: "/donations", headers: { authorization: `Bearer ${body.accessToken}` },
      payload: { amount: 5000, method: "humo", receipt: { data: PNG.toString("base64") } },
    });
    expect(t.tg.sent.at(-1)).toMatchObject({ chatId: "555000" });
    expect(t.tg.sent.at(-1)?.text).toContain("Yangi donat");
  });
});
