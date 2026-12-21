import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { translateSystem } from "../src/ai/prompts.js";
import { foldWords, GLOSSARY_LIMITS, pickTerms, type GlossaryTerm } from "../src/me/glossary.js";
import { makeApp, register, type TestApp } from "./helpers.js";

const T = (source: string, target: string, id = source): GlossaryTerm => ({ id, source, sourceLang: "uz", target, targetLang: "ru" });

describe("finding terms", () => {
  const terms = [T("buyurtmachi", "заказчик"), T("shartnoma", "договор"), T("yetkazib berish", "поставка")];
  const uz = (text: string) => pickTerms(terms, [text], "uz", "ru").map((x) => x.translation);

  it("reads the three Uzbek alphabets and every apostrophe alike", () => {
    expect(foldWords("Шартнома")).toEqual(foldWords("shartnoma"));
    expect(foldWords("şartnoma")).toEqual(foldWords("SHARTNOMA"));
    expect(foldWords("oʻgʻil ўғил öğil o'g'il").every((w) => w === "ogil")).toBe(true);
    expect(foldWords("Етказиб")).toEqual(foldWords("yetkazib"));
  });

  it("finds a term with endings, and nothing that is not there", () => {
    expect(uz("Buyurtmachining majburiyatlari")).toEqual(["заказчик"]);
    expect(uz("Шартномани имзолаш")).toEqual(["договор"]);
    expect(uz("Tovarni yetkazib berishda")).toEqual(["поставка"]);
    expect(uz("Bugun havo yaxshi, berish kerak")).toEqual([]);
  });

  it("works in both directions, in the right language pair only", () => {
    expect(pickTerms(terms, ["Срок поставки"], "ru", "uz")).toEqual([{ term: "поставка", translation: "yetkazib berish" }]);
    expect(pickTerms(terms, ["Срок поставки"], "auto", "uz")).toHaveLength(1);
    expect(pickTerms(terms, ["shartnoma"], "uz", "en")).toEqual([]);
  });

  it("shows the AI a limited number", () => {
    const many = Array.from({ length: 80 }, (_, i) => T("shartnoma", `д${i}`, String(i)));
    expect(pickTerms(many, ["shartnoma"], "uz", "ru")).toHaveLength(GLOSSARY_LIMITS.perRequest);
  });

  it("is in the prompt only when there are terms", () => {
    expect(translateSystem("uz", "ru")).not.toContain("glossary");
    expect(translateSystem("uz", "ru", true)).toContain("glossary");
  });
});

describe("the glossary API", () => {
  let t: TestApp;
  let auth: Record<string, string>;
  let userId: string;
  beforeEach(async () => {
    t = await makeApp();
    const { body } = await register(t.app);
    auth = { authorization: `Bearer ${body.accessToken}` };
    userId = body.user.id;
  });
  afterEach(() => t.app.close());
  const add = (source: string, target: string, sourceLang = "uz", targetLang = "ru", headers = auth) =>
    t.app.inject({ method: "POST", url: "/me/glossary", headers, payload: { source, sourceLang, target, targetLang } });

  it("keeps terms per account, replaces a repeated one, and deletes", async () => {
    expect((await t.app.inject({ url: "/me/glossary" })).statusCode).toBe(401);
    await add("  buyurtmachi ", "клиент");
    const res = (await add("Buyurtmachi", "заказчик")).json();
    expect(res).toMatchObject({ limit: 10, terms: [{ source: "Buyurtmachi", target: "заказчик" }] });
    expect(res.terms).toHaveLength(1);
    expect((await add("a", "b", "uz", "uz")).statusCode).toBe(400);
    expect((await add(" ", "b")).statusCode).toBe(400);

    const other = await register(t.app, "90 222 33 44");
    const theirs = { authorization: `Bearer ${other.body.accessToken}` };
    expect((await t.app.inject({ method: "DELETE", url: `/me/glossary/${res.terms[0].id}`, headers: theirs })).json().terms).toEqual([]);
    expect((await t.app.inject({ url: "/me/glossary", headers: auth })).json().terms).toHaveLength(1);
    expect((await t.app.inject({ method: "DELETE", url: `/me/glossary/${res.terms[0].id}`, headers: auth })).json().terms).toEqual([]);
  });

  it("holds 10 terms free and more with a subscription", async () => {
    for (let i = 0; i < 10; i++) expect((await add(`atama${i}`, `термин${i}`)).statusCode).toBe(200);
    const full = await add("yana", "ещё");
    expect(full.statusCode).toBe(409);
    expect(full.json().error.code).toBe("GLOSSARY_FULL");
    expect((await add("atama3", "новый")).statusCode).toBe(200); // replacing is fine
    t.s.subs.extend(userId, "excel", 30, 65);
    expect((await add("yana", "ещё")).json().limit).toBe(500);
  });

  it("gives a translation only the terms its text has", async () => {
    await add("buyurtmachi", "заказчик");
    await add("shartnoma", "договор");
    await t.app.inject({ method: "POST", url: "/translate", headers: auth, payload: { texts: ["Buyurtmachi toʻlaydi"], source: "uz", target: "ru" } });
    expect(t.ai.calls.at(-1)?.input).toMatchObject({ glossary: [{ term: "buyurtmachi", translation: "заказчик" }] });
  });
});
