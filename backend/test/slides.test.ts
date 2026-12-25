import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { parseDeck, templateText, type TemplateDesc } from "../src/ai/slides.js";
import { atWidth, pickImages, searchImages } from "../src/media/routes.js";
import { slidesCost } from "../src/me/quota.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const template: TemplateDesc = {
  width: 960,
  height: 540,
  layouts: [
    { key: "L1", name: "Title Slide", type: "Title", slots: [
      { key: "a1", kind: "title", w: 800, h: 120, font: 44, chars: 60, lines: 2 },
      { key: "c1", kind: "subtitle", w: 800, h: 80, font: 20, chars: 140, lines: 3 },
    ] },
    { key: "L2", name: "Title and Content", slots: [
      { key: "a1", kind: "title", w: 860, h: 80, font: 36, chars: 50, lines: 1 },
      { key: "b1", kind: "body", w: 860, h: 360, font: 20, chars: 700, lines: 12 },
    ] },
    { key: "L3", name: "Picture with Caption", slots: [
      { key: "a1", kind: "title", w: 300, h: 80, chars: 40, lines: 2 },
      { key: "p1", kind: "picture", w: 500, h: 400, chars: 0, lines: 0 },
    ] },
  ],
  samples: [
    { key: "S1", layout: "Blank", slots: [
      { key: "t1", kind: "text", w: 200, h: 60, font: 54, chars: 6, lines: 1, sample: "01" },
      { key: "t2", kind: "text", w: 500, h: 200, font: 16, chars: 400, lines: 8, sample: "Lorem ipsum dolor sit amet" },
    ] },
  ],
};

const deck = (slides: unknown[]) => JSON.stringify({ title: "Yurak", slides });
const fill = (slot: string, over: object = {}) => ({ slot, text: null, table: null, image: null, ...over });

describe("parseDeck", () => {
  it("keeps slides of the template's layouts and samples, each fill in a slot of its kind", () => {
    const d = parseDeck(deck([
      { use: "L1", role: "title", fills: [fill("a1", { text: " Yurak " }), fill("c1", { text: "Ali Valiyev\nTDTU, 2026" })], notes: " Salom " },
      { use: "S1", role: "section", fills: [fill("t1", { text: "01" }), fill("t2", { text: "Tuzilishi" })], notes: "" },
    ]), template, true);
    expect(d).toEqual({
      title: "Yurak",
      slides: [
        { use: "L1", role: "title", fills: [fill("a1", { text: "Yurak" }), fill("c1", { text: "Ali Valiyev\nTDTU, 2026" })], notes: "Salom" },
        { use: "S1", role: "section", fills: [fill("t1", { text: "01" }), fill("t2", { text: "Tuzilishi" })], notes: "" },
      ],
    });
  });

  it("drops unknown slides and slots, duplicate slots and slides left empty", () => {
    const d = parseDeck(deck([
      { use: "L9", role: "content", fills: [fill("a1", { text: "x" })], notes: "" },
      { use: "L2", role: "content", fills: [fill("z9", { text: "x" }), fill("a1", { text: "Bir" }), fill("a1", { text: "Ikki" })], notes: "" },
      { use: "L2", role: "content", fills: [fill("a1", { text: "  " })], notes: "" },
    ]), template, true);
    expect(d?.slides).toEqual([{ use: "L2", role: "content", fills: [fill("a1", { text: "Bir" })], notes: "" }]);
  });

  it("puts pictures only in picture and body slots, and none when pictures are off", () => {
    const slides = [
      { use: "L3", role: "picture", fills: [fill("a1", { text: "Registon", image: "Registan" }), fill("p1", { image: "Registan Samarkand", text: "x" })], notes: "" },
      { use: "L2", role: "picture", fills: [fill("a1", { text: "Yurak" }), fill("b1", { image: "human heart" })], notes: "" },
    ];
    expect(parseDeck(deck(slides), template, true)?.slides.map((s) => s.fills)).toEqual([
      [fill("a1", { text: "Registon" }), fill("p1", { image: "Registan Samarkand" })],
      [fill("a1", { text: "Yurak" }), fill("b1", { image: "human heart" })],
    ]);
    expect(parseDeck(deck(slides), template, false)?.slides.map((s) => s.fills)).toEqual([
      [fill("a1", { text: "Registon" })],
      [fill("a1", { text: "Yurak" })],
    ]);
  });

  it("cuts tables to what a slide shows and evens their rows", () => {
    const rows = Array.from({ length: 14 }, (_, i) => [`${i}`, "a", "b", "c", "d", "e", "f", "g"]);
    const d = parseDeck(deck([
      { use: "L2", role: "table", fills: [fill("a1", { text: "Jadval", table: { header: ["x"], rows: [["1"]] } }), fill("b1", { table: { header: ["Yil", "Voqea"], rows: [["1991"], ...rows] } })], notes: "" },
    ]), template, true);
    const [title, body] = d?.slides[0]?.fills ?? [];
    expect(title).toEqual(fill("a1", { text: "Jadval" }));
    expect(body?.table?.header).toHaveLength(6);
    expect(body?.table?.rows).toHaveLength(10);
    expect(body?.table?.rows[0]).toEqual(["1991", "", "", "", "", ""]);
  });

  it("returns null for JSON that is not a deck, or a deck with nothing usable", () => {
    expect(parseDeck("{", template, true)).toBeNull();
    expect(parseDeck(JSON.stringify({ title: "x" }), template, true)).toBeNull();
    expect(parseDeck(deck([{ use: "L7", role: "content", fills: [fill("a1", { text: "x" })], notes: "" }]), template, true)).toBeNull();
  });

  it("describes the template to Claude with its keys and room", () => {
    const text = templateText(template);
    expect(text).toContain("L2 «Title and Content»:");
    expect(text).toContain("b1 body, 860×360pt, font 20pt, ≈700 chars, 12 lines");
    expect(text).toContain("S1 (layout «Blank»):");
    expect(text).toContain("t1 text, 200×60pt, font 54pt, ≈6 chars, 1 lines, sample: «01»");
    expect(text).toContain("p1 picture, 500×400pt");
  });
});

describe("POST /ai/slides/stream", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());
  const base = { topic: "Yurak tuzilishi", lang: "uz", slides: 8, template };
  const post = (payload: object, headers = auth) => t.app.inject({ method: "POST", url: "/ai/slides/stream", headers, payload });

  it("streams the deck and charges PowerPoint", async () => {
    const res = await post({ ...base, author: { name: "Ali Valiyev", institution: "TDTU" } }, { ...auth, "x-qalam-app": "word" });
    expect(res.statusCode).toBe(200);
    expect(res.body).toContain("event: delta");
    const done = res.body.split("event: done\ndata: ")[1]?.split("\n")[0] ?? "";
    expect(JSON.parse(done).deck.slides).toHaveLength(2);
    expect(t.ai.calls[0]).toMatchObject({ kind: "slides", input: { level: "bachelor", images: true, author: { name: "Ali Valiyev" } } });
    const usage = async (app: string) => (await t.app.inject({ url: "/me/subscription", headers: { ...auth, "x-qalam-app": app } })).json().usage;
    expect(await usage("powerpoint")).toMatchObject({ product: "powerpoint", used: slidesCost(8) });
    expect((await usage("word")).used).toBe(0);
  });

  it("needs sign-in, a topic, a slide count in range and a template", async () => {
    expect((await post(base, {})).statusCode).toBe(401);
    expect((await post({ ...base, topic: "x" })).statusCode).toBe(400);
    expect((await post({ ...base, slides: 3 })).statusCode).toBe(400);
    expect((await post({ ...base, slides: 31 })).statusCode).toBe(400);
    expect((await post({ ...base, template: { width: 960, height: 540, layouts: [], samples: [] } })).statusCode).toBe(400);
    expect((await post({ ...base, template: { ...template, layouts: [{ key: "X1", name: "x", slots: [] }] } })).statusCode).toBe(400);
    expect(t.ai.calls).toHaveLength(0);
  });

  it("costs more for a long deck and for the material it is written from", () => {
    expect(slidesCost(8)).toBe(4);
    expect(slidesCost(12)).toBe(5);
    expect(slidesCost(30)).toBe(6);
    expect(slidesCost(10, [{ kind: "pdf", data: "x".repeat(1_500_000) }, { kind: "text", text: "x".repeat(25_000) }])).toBe(8);
  });
});

/** A Commons answer with these files (title → imageinfo). */
const commons = (files: Record<string, object>) => ({
  query: { pages: Object.fromEntries(Object.entries(files).map(([title, info], i) => [String(i), { title, index: i + 1, imageinfo: [info] }])) },
});
const photo = (name: string, w = 1600, h = 1067) => ({
  mime: "image/jpeg", thumburl: `https://upload.wikimedia.org/wikipedia/commons/thumb/a/ab/${name}/1600px-${name}?utm_source=x`, thumbwidth: w, thumbheight: h,
  descriptionurl: `https://commons.wikimedia.org/wiki/File:${name}`,
  extmetadata: { Artist: { value: "<a href=\"x\">Ali &amp; Vali</a>" }, LicenseShortName: { value: "CC BY-SA 4.0" } },
});

describe("pictures from Wikimedia Commons", () => {
  it("keeps big JPEG, PNG and drawn pictures, landscape first, credited", () => {
    const images = pickImages(commons({
      "File:Tall.jpg": photo("Tall.jpg", 900, 1600),
      "File:Registan.jpg": photo("Registan.jpg"),
      "File:Small.jpg": photo("Small.jpg", 400, 300),
      "File:Anim.gif": { ...photo("Anim.gif"), mime: "image/gif" },
      "File:Scheme.svg": { ...photo("Scheme.svg.png"), mime: "image/svg+xml" },
      "File:Elsewhere.jpg": { ...photo("E.jpg"), thumburl: "https://example.com/1600px-E.jpg" },
    }));
    expect(images.map((i) => i.id)).toEqual(["File:Registan.jpg", "File:Scheme.svg", "File:Tall.jpg"]);
    expect(images[0]).toMatchObject({
      title: "Registan",
      url: "https://upload.wikimedia.org/wikipedia/commons/thumb/a/ab/Registan.jpg/1600px-Registan.jpg",
      preview: "https://upload.wikimedia.org/wikipedia/commons/thumb/a/ab/Registan.jpg/360px-Registan.jpg",
      author: "Ali & Vali",
      license: "CC BY-SA 4.0",
      page: "https://commons.wikimedia.org/wiki/File:Registan.jpg",
    });
    expect(atWidth("https://upload.wikimedia.org/x/1600px-A.jpg", 360)).toBe("https://upload.wikimedia.org/x/360px-A.jpg");
  });

  it("falls back to the lead pictures of Wikipedia articles when Commons search is busy", async () => {
    const urls: string[] = [];
    const fake = (async (url: string) => {
      urls.push(url);
      const u = new URL(url);
      const json = u.host === "en.wikipedia.org"
        ? { query: { pages: { 1: { index: 2, pageimage: "Watt_engine.jpg" }, 2: { index: 1, pageimage: "Newcomen.jpg" }, 3: { index: 3 } } } }
        : u.searchParams.get("generator") === "search"
          ? { error: { code: "cirrussearch-too-busy-error" } }
          : commons({ "File:Watt engine.jpg": photo("Watt_engine.jpg"), "File:Newcomen.jpg": photo("Newcomen.jpg") });
      return new Response(JSON.stringify(json), { headers: { "content-type": "application/json" } });
    }) as typeof fetch;
    const images = await searchImages(fake, "steam engine");
    expect(images.map((i) => i.id)).toEqual(["File:Newcomen.jpg", "File:Watt engine.jpg"]);
    expect(new URL(urls[2] ?? "").searchParams.get("titles")).toBe("File:Newcomen.jpg|File:Watt engine.jpg");
  });
});

describe("GET /media/*", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  const asked: string[] = [];
  beforeEach(async () => {
    asked.length = 0;
    t = await makeApp();
    t.s.fetch = (async (url: string) => {
      asked.push(url);
      if (url.startsWith("https://commons.wikimedia.org/")) return new Response(JSON.stringify(commons({ "File:Registan.jpg": photo("Registan.jpg") })));
      return new Response(Buffer.from("jpeg-bytes"), { headers: { "content-type": "image/jpeg" } });
    }) as typeof fetch;
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
  });
  afterEach(() => t.app.close());

  it("searches once and answers again from its cache", async () => {
    const get = () => t.app.inject({ url: "/media/images?q=Registan%20Samarkand", headers: auth });
    const first = await get();
    expect(first.statusCode).toBe(200);
    expect(first.json().images[0]).toMatchObject({ id: "File:Registan.jpg", license: "CC BY-SA 4.0" });
    expect((await get()).json()).toEqual(first.json());
    expect(asked).toHaveLength(1);
  });

  it("passes pictures on from Wikimedia's hosts only", async () => {
    const ok = await t.app.inject({ url: `/media/image?url=${encodeURIComponent("https://upload.wikimedia.org/a/b.jpg")}`, headers: auth });
    expect(ok.statusCode).toBe(200);
    expect(ok.headers["content-type"]).toBe("image/jpeg");
    expect(ok.body).toBe("jpeg-bytes");
    const bad = await t.app.inject({ url: `/media/image?url=${encodeURIComponent("https://example.com/b.jpg")}`, headers: auth });
    expect(bad.statusCode).toBe(400);
  });

  it("needs sign-in", async () => {
    expect((await t.app.inject({ url: "/media/images?q=Registan" })).statusCode).toBe(401);
    expect((await t.app.inject({ url: "/media/image?url=https%3A%2F%2Fupload.wikimedia.org%2Fa.jpg" })).statusCode).toBe(401);
    expect(asked).toHaveLength(0);
  });
});
