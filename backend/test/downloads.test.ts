import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { classify } from "../src/downloads/downloads.js";
import { makeApp, type TestApp } from "./helpers.js";

const PASS = "admin-parol-123";
const WIN = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36";
const MAC = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 Safari/605.1.15";
const ANDROID = "Mozilla/5.0 (Linux; Android 14; SM-A546E) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Mobile Safari/537.36";

let t: TestApp;
let cookie: string;
beforeEach(async () => {
  t = await makeApp({ ADMIN_PASSWORD: PASS });
  const res = await t.app.inject({ method: "POST", url: "/admin/login", payload: { password: PASS } });
  const c = res.cookies.find((x) => x.name === "qalamly_adm")!;
  cookie = `qalamly_adm=${c.value}`;
});
afterEach(() => t.app.close());

const hit = (file: string, ua: string, ip = "1.2.3.4") =>
  t.app.inject({ method: "POST", url: `/downloads/hit/${file}`, headers: { "user-agent": ua }, remoteAddress: ip });

describe("downloads", () => {
  it("tells devices, the Windows file at work and bots apart", () => {
    expect(classify("word", WIN)).toMatchObject({ file: "word", device: "Windows", browser: "Chrome" });
    expect(classify("excel", MAC)).toMatchObject({ file: "excel", device: "macOS" });
    expect(classify("word", "curl/8.9.1")).toMatchObject({ file: "winRun", device: "Windows" });
    expect(classify("excel", "curl/8.9.1")).toBeNull();
    expect(classify("word", "Mozilla/5.0 (Windows NT; Windows NT 10.0; en-US) WindowsPowerShell/5.1.19041.4648")).toMatchObject({ file: "winRun" });
    expect(classify("word", "TelegramBot (like TwitterBot)")).toBeNull();
    expect(classify("word", "")).toBeNull();
  });

  it("counts downloads by device for the admin panel", async () => {
    expect((await hit("word", WIN)).statusCode).toBe(204);
    await hit("excel", WIN);
    await hit("win", WIN, "5.6.7.8");
    await hit("word", MAC);
    await hit("excel", ANDROID);
    await hit("word", "curl/8.9.1");
    await hit("word", "Googlebot/2.1");
    expect((await hit("secret", WIN)).statusCode).toBe(400);

    expect((await t.app.inject({ method: "GET", url: "/admin/downloads" })).statusCode).toBe(401);
    const d = (await t.app.inject({ method: "GET", url: "/admin/downloads?days=7", headers: { cookie } })).json();
    expect(d).toMatchObject({ total: 5, today: 5, allTime: 5, runs: 1, visitors: 4 });
    expect(d.files).toMatchObject({ word: 2, excel: 2, win: 1, winRemove: 0, winRun: 1 });
    expect(d.devices[0]).toMatchObject({ device: "Windows", total: 3, visitors: 2, files: { word: 1, excel: 1, win: 1, winRun: 1 } });
    expect(d.devices.map((r: { device: string }) => r.device)).toEqual(["Windows", "macOS", "Android"]);
    expect(d.series).toHaveLength(7);
    expect(d.series.at(-1).value).toBe(5);
  });

  it("follows people from the download to an account", async () => {
    const IE = "Mozilla/5.0 (Windows NT 10.0; WOW64; Trident/7.0; rv:11.0) like Gecko";
    const open = (info: string | undefined, ua: string) =>
      t.app.inject({ method: "POST", url: "/downloads/open", headers: { "user-agent": ua, ...(info ? { "x-host-info": info } : {}) } });
    await hit("win", WIN);
    await hit("word", ANDROID, "5.6.7.8");
    await hit("word", "curl/8.9.1");
    expect((await open("Excel|Win32|16.00|en-US", IE)).statusCode).toBe(204);
    await open("Excel|Win32|16.00|en-US", IE); // the same person again
    await open("Word$Mac$16.01$en-US$$$$0", MAC);
    await open(undefined, MAC); // the page without Office
    await open("Word|Win32", "curl/8.9.1");
    await t.app.inject({ method: "POST", url: "/auth/register", payload: { login: "a@example.com", password: "parol-12345" } });

    const d = (await t.app.inject({ method: "GET", url: "/admin/downloads?days=7", headers: { cookie } })).json();
    expect(d.funnel).toEqual({ downloaded: 2, onPhone: 1, installed: 1, opened: 2, signedUp: 1 });
    expect(d).toMatchObject({ total: 2, visitors: 2 }); // openings are not downloads
    expect(d.devices.map((r: { device: string }) => r.device).sort()).toEqual(["Android", "Windows"]);
  });
});
