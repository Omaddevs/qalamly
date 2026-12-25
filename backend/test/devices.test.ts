import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, refreshCookie, register, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
const LOGIN = { login: "ali@example.com", password: "parol1234" };
const MAC = "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_5) AppleWebKit/605.1.15 (KHTML, like Gecko)";
const WIN = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36 Edg/126.0";

interface Device { id: string; app?: "word" | "excel"; platform?: string; ua?: string }
const laptop: Device = { id: "dev-laptop-0000000001", platform: "Mac", ua: MAC };
const friend: Device = { id: "dev-friend-0000000002", platform: "PC", ua: WIN };

const headers = (d: Device, extra: Record<string, string> = {}) => ({
  "x-qalam-device": d.id,
  "x-qalam-app": d.app ?? "word",
  "x-qalam-client": `platform=${d.platform ?? "PC"}`,
  "user-agent": d.ua ?? WIN,
  ...extra,
});

let t: TestApp;
let userId: string;
let admin: string;

const login = (d: Device) => t.app.inject({ method: "POST", url: "/auth/login", headers: headers(d), payload: LOGIN });
const claim = (d: Device, ticket: string, remove: string[], cookie?: string) =>
  t.app.inject({ method: "POST", url: "/auth/devices/claim", headers: headers(d, cookie ? { cookie } : {}), payload: { ticket, remove } });
const refresh = (d: Device, cookie: string) => t.app.inject({ method: "POST", url: "/auth/refresh", headers: headers(d, { cookie }) });
const me = (d: Device, token: string, url = "/me", method: "GET" | "DELETE" = "GET") =>
  t.app.inject({ method, url, headers: headers(d, { authorization: `Bearer ${token}` }) });
const subscribe = (app: "word" | "excel" = "word") => t.s.subs.extend(userId, app, 30, 100);
const adminCall = (method: "GET" | "PUT" | "PATCH" | "DELETE", url: string, payload?: object) =>
  t.app.inject({ method, url, headers: { cookie: admin }, ...(payload ? { payload } : {}) });

beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS });
  userId = (await register(t.app)).body.user.id;
  // Start with no device signed in (registering opened a session too).
  t.s.sessions.revokeAll(userId, "logout");
  const res = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  admin = `qalamly_adm=${res.cookies.find((x) => x.name === "qalamly_adm")?.value}`;
});
afterEach(() => t.app.close());

describe("one device per paid app", () => {
  it("leaves free accounts alone", async () => {
    expect((await login(laptop)).statusCode).toBe(200);
    expect((await login(friend)).statusCode).toBe(200);
  });

  it("stops a second device and lists the first one", async () => {
    subscribe();
    expect((await login(laptop)).statusCode).toBe(200);
    const res = await login(friend);
    expect(res.statusCode).toBe(409);
    const err = res.json().error;
    expect(err.code).toBe("DEVICE_LIMIT");
    expect(err.data).toMatchObject({ app: "word", limit: 1, remove: 1, swaps: { used: 0, max: 5 } });
    expect(err.data.devices).toHaveLength(1);
    expect(err.data.devices[0]).toMatchObject({ app: "word", platform: "Mac", os: "macOS" });
    expect(res.cookies.find((c) => c.name === "qalam_rt")).toBeUndefined();
  });

  it("counts each paid app on its own", async () => {
    subscribe("word");
    expect((await login(laptop)).statusCode).toBe(200);
    expect((await login({ ...friend, app: "excel" })).statusCode).toBe(200);
  });

  it("lets the same device sign in again", async () => {
    subscribe();
    const first = await login(laptop);
    expect((await login(laptop)).statusCode).toBe(200);
    // The older session of that device has ended.
    expect((await refresh(laptop, refreshCookie(first))).statusCode).toBe(401);
  });

  it("treats a copied device id on another computer as another device", async () => {
    subscribe();
    await login(laptop);
    expect((await login({ ...friend, id: laptop.id })).statusCode).toBe(409);
  });

  it("removes the chosen device, signs it out at once and tells the owner", async () => {
    subscribe();
    const first = await login(laptop);
    const firstToken = first.json().accessToken;
    expect((await me(laptop, firstToken)).statusCode).toBe(200);
    const { ticket, devices } = (await login(friend)).json().error.data;

    const res = await claim(friend, ticket, [devices[0].id]);
    expect(res.statusCode).toBe(200);
    expect(res.json().accessToken).toBeTruthy();
    expect((await me(friend, res.json().accessToken)).statusCode).toBe(200);

    // The removed device: its access token stops now, its refresh says why.
    const gone = await me(laptop, firstToken);
    expect(gone.statusCode).toBe(401);
    expect(gone.json().error.code).toBe("DEVICE_REMOVED");
    expect((await refresh(laptop, refreshCookie(first))).json().error.code).toBe("DEVICE_REMOVED");

    // The owner hears about it in the inbox.
    const inbox = (await me(friend, res.json().accessToken, "/me/inbox")).json();
    expect(inbox.notifications[0]).toMatchObject({ kind: "warning", title: "Hisobingizga yangi qurilmadan kirildi" });
    expect(inbox.notifications[0].body).toContain("Word · macOS");

    // A ticket works once.
    expect((await claim(friend, ticket, [devices[0].id])).statusCode).toBe(410);
  });

  it("refuses devices the ticket can't remove", async () => {
    subscribe();
    await login(laptop);
    const { ticket } = (await login(friend)).json().error.data;
    expect((await claim(friend, ticket, ["not-a-device"])).statusCode).toBe(404);
    expect((await claim(friend, "x".repeat(40), ["whatever"])).statusCode).toBe(410);
  });

  it("limits how often devices are swapped, until the admin resets it", async () => {
    subscribe();
    expect((await adminCall("PUT", "/admin/settings/devices", { limit: 1, swaps: 1 })).statusCode).toBe(200);
    await login(laptop);
    let hold = (await login(friend)).json().error.data;
    expect((await claim(friend, hold.ticket, [hold.devices[0].id])).statusCode).toBe(200);

    hold = (await login(laptop)).json().error.data;
    expect(hold.swaps).toMatchObject({ used: 1, max: 1 });
    const res = await claim(laptop, hold.ticket, [hold.devices[0].id]);
    expect(res.statusCode).toBe(429);
    expect(res.json().error.code).toBe("DEVICE_SWAP_LIMIT");

    const detail = (await adminCall("GET", `/admin/users/${userId}`)).json();
    expect(detail.devices.log).toHaveLength(1);
    expect(detail.devices.log[0]).toMatchObject({ app: "word", removed: "Word · macOS", added: "Word · Windows" });
    expect((await adminCall("DELETE", `/admin/users/${userId}/device-swaps`)).statusCode).toBe(200);
    expect((await claim(laptop, hold.ticket, [hold.devices[0].id])).statusCode).toBe(200);
  });

  it("asks again on refresh when the account subscribes with two devices open", async () => {
    const a = await login(laptop);
    const b = await login(friend);
    subscribe();
    const res = await refresh(laptop, refreshCookie(a));
    expect(res.statusCode).toBe(409);
    const hold = res.json().error.data;
    expect(hold.devices.map((d: { platform: string }) => d.platform)).toEqual(["PC"]);
    // Waiting is not the end: the cookie stays and the claim finishes the refresh.
    const done = await claim(laptop, hold.ticket, [hold.devices[0].id], refreshCookie(a));
    expect(done.statusCode).toBe(200);
    expect((await me(laptop, done.json().accessToken)).statusCode).toBe(200);
    expect((await refresh(friend, refreshCookie(b))).json().error.code).toBe("DEVICE_REMOVED");
  });

  it("follows the admin's limit for one account", async () => {
    subscribe();
    expect((await adminCall("PATCH", `/admin/users/${userId}`, { deviceLimit: 2 })).statusCode).toBe(200);
    await login(laptop);
    expect((await login(friend)).statusCode).toBe(200);
    expect((await login({ id: "dev-third-00000000003", platform: "OfficeOnline", ua: MAC })).statusCode).toBe(409);
    await adminCall("PATCH", `/admin/users/${userId}`, { deviceLimit: 0 });
    expect((await login({ id: "dev-third-00000000003", platform: "OfficeOnline", ua: MAC })).statusCode).toBe(200);
  });

  it("shows the person their devices and lets them sign another one out", async () => {
    const a = (await login(laptop)).json().accessToken;
    const b = (await login(friend)).json().accessToken;
    subscribe();
    const list = (await me(laptop, a, "/me/devices")).json();
    expect(list.limits).toEqual({ word: 1, excel: null, powerpoint: null });
    expect(list.devices).toHaveLength(2);
    const mine = list.devices.find((d: { current: boolean }) => d.current);
    const other = list.devices.find((d: { current: boolean }) => !d.current);
    expect(mine.platform).toBe("Mac");
    expect((await me(laptop, a, `/me/devices/${mine.id}`, "DELETE")).statusCode).toBe(400);
    expect((await me(laptop, a, `/me/devices/${other.id}`, "DELETE")).json().devices).toHaveLength(1);
    expect((await me(friend, b)).json().error.code).toBe("DEVICE_REMOVED");
  });
});
