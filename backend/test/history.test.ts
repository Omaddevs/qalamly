import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { makeApp, register, type TestApp } from "./helpers.js";

let t: TestApp;
let auth: Record<string, string>;

beforeEach(async () => {
  t = await makeApp();
  const { body } = await register(t.app);
  auth = { authorization: `Bearer ${body.accessToken}` };
});
afterEach(() => t.app.close());

const send = (method: "GET" | "PUT" | "DELETE", url: string, payload?: object, headers = auth) =>
  t.app.inject({ method, url, headers, ...(payload ? { payload } : {}) });
const chat = (id: string, rev: number, title = "Salom") => ({ id, kind: "chat", app: "word", rev, data: { id, title, messages: [] } });

describe("history sync", () => {
  it("is on for a new account, needs sign-in, and refuses items once turned off", async () => {
    expect((await send("GET", "/me/history/settings", undefined, {})).statusCode).toBe(401);
    expect((await send("GET", "/me/history/settings")).json()).toEqual({ sync: true });
    await send("PUT", "/me/history/settings", { sync: false });
    expect((await send("GET", "/me/history/settings")).json()).toEqual({ sync: false });
    const res = await send("PUT", "/me/history/items", { items: [chat("c1abc", 1)] });
    expect(res.statusCode).toBe(409);
    expect(res.json().error.code).toBe("HISTORY_SYNC_OFF");
    expect((await send("GET", "/me/history")).statusCode).toBe(409);
  });

  it("keeps items, pulls changes after a cursor, last write wins, deletes travel", async () => {
    await send("PUT", "/me/history/settings", { sync: true });
    const put = await send("PUT", "/me/history/items", { items: [chat("c1abc", 10), chat("c2abc", 10, "Ikki")] });
    expect(put.json()).toEqual({ cursor: 2, applied: 2 });

    const all = (await send("GET", "/me/history")).json();
    expect(all.items.map((i: { id: string }) => i.id)).toEqual(["c1abc", "c2abc"]);
    expect(all.items[1].data.title).toBe("Ikki");
    expect(all.cursor).toBe(2);

    // An older version does not overwrite a newer one.
    expect((await send("PUT", "/me/history/items", { items: [chat("c1abc", 5, "Eski")] })).json().applied).toBe(0);
    await send("PUT", "/me/history/items", { items: [chat("c1abc", 20, "Yangi"), { id: "c2abc", kind: "chat", app: "word", rev: 30, deleted: true }] });
    const next = (await send("GET", `/me/history?since=${all.cursor}`)).json();
    expect(next.items).toEqual([
      { id: "c1abc", kind: "chat", app: "word", rev: 20, deleted: false, data: { id: "c1abc", title: "Yangi", messages: [] } },
      { id: "c2abc", kind: "chat", app: "word", rev: 30, deleted: true },
    ]);
    expect((await send("GET", `/me/history?since=${next.cursor}`)).json()).toMatchObject({ items: [], cursor: next.cursor, more: false });
  });

  it("asks a device to start again after the history was emptied", async () => {
    await send("PUT", "/me/history/settings", { sync: true });
    await send("PUT", "/me/history/items", { items: [chat("c1abc", 1)] });
    expect((await send("DELETE", "/me/history")).json()).toEqual({ deleted: 1 });
    expect((await send("GET", "/me/history?since=99")).json()).toMatchObject({ reset: true, cursor: 0 });
    // The counter keeps growing, so a device that pulled before still sees new items.
    expect((await send("PUT", "/me/history/items", { items: [chat("c3abc", 1)] })).json().cursor).toBe(2);
  });

  it("turning it off deletes what was kept", async () => {
    await send("PUT", "/me/history/settings", { sync: true });
    await send("PUT", "/me/history/items", { items: [chat("c1abc", 1)] });
    await send("PUT", "/me/history/settings", { sync: false });
    const n = t.s.db.prepare("SELECT COUNT(*) AS n FROM history_items").get() as { n: number };
    expect(n.n).toBe(0);
  });

  it("refuses bad items and other accounts see nothing", async () => {
    await send("PUT", "/me/history/settings", { sync: true });
    expect((await send("PUT", "/me/history/items", { items: [{ id: "../x", kind: "chat", app: "word", rev: 1, data: {} }] })).statusCode).toBe(400);
    expect((await send("PUT", "/me/history/items", { items: [{ id: "c1abc", kind: "chat", app: "word", rev: 1 }] })).statusCode).toBe(400);
    await send("PUT", "/me/history/items", { items: [chat("c1abc", 1)] });
    const other = await register(t.app, "vali@example.com");
    const h = { authorization: `Bearer ${other.body.accessToken}` };
    await send("PUT", "/me/history/settings", { sync: true }, h);
    expect((await send("GET", "/me/history", undefined, h)).json().items).toEqual([]);
  });
});
