import { describe, expect, it } from "vitest";
import { searchTemplates, TEMPLATE_CATEGORIES, TEMPLATES } from "./catalog";

describe("template catalogue", () => {
  it("has unique ids", () => {
    const ids = TEMPLATES.map((t) => t.id);
    expect(new Set(ids).size).toBe(ids.length);
  });
  it("matches the backend's template ids", () => {
    const backend = [
      "application", "explanatory-note", "memo", "power-of-attorney", "order", "act", "certificate",
      "reference", "appeal", "meeting-minutes",
      "business-letter", "proposal", "contract", "report", "business-plan", "press-release", "job-description", "regulation",
      "cv", "resume", "cover-letter", "recommendation-letter", "invitation", "greeting", "thank-you-letter",
    ];
    expect(TEMPLATES.map((t) => t.id).sort()).toEqual(backend.sort());
  });
  it("has nothing for school or university", () => {
    expect(TEMPLATES.map((t) => t.category)).not.toContain("academic");
  });
  it("every entry is complete in uz, en and ru", () => {
    for (const tpl of TEMPLATES) {
      expect(TEMPLATE_CATEGORIES).toContain(tpl.category);
      for (const l of ["uz", "en", "ru"] as const) {
        expect(tpl.title[l].trim(), `${tpl.id} title ${l}`).not.toBe("");
        expect(tpl.description[l].trim(), `${tpl.id} description ${l}`).not.toBe("");
      }
      expect(tpl.languages.length).toBeGreaterThan(0);
    }
  });
});

describe("searchTemplates", () => {
  it("returns everything for an empty query", () => {
    expect(searchTemplates(TEMPLATES, "  ")).toHaveLength(TEMPLATES.length);
  });
  it("filters by category", () => {
    const res = searchTemplates(TEMPLATES, "", "personal");
    expect(res.map((t) => t.id).sort()).toEqual(["cover-letter", "cv", "greeting", "invitation", "recommendation-letter", "resume", "thank-you-letter"]);
  });
  it("matches any language, case-insensitively", () => {
    expect(searchTemplates(TEMPLATES, "BUYRUQ").map((t) => t.id)).toContain("order");
    expect(searchTemplates(TEMPLATES, "договор").map((t) => t.id)).toContain("contract");
    expect(searchTemplates(TEMPLATES, "meeting").map((t) => t.id)).toEqual(["meeting-minutes"]);
  });
  it("combines query and category", () => {
    expect(searchTemplates(TEMPLATES, "buyruq", "personal")).toEqual([]);
  });
  it("finds Uzbek templates whatever script the query is typed in", () => {
    const ids = (q: string) => searchTemplates(TEMPLATES, q).map((t) => t.id);
    expect(ids("ishonchnoma")).toContain("power-of-attorney");
    expect(ids("işonçnoma")).toContain("power-of-attorney");
    expect(ids("ишончнома")).toContain("power-of-attorney");
  });
});
