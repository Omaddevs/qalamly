import { describe, expect, it } from "vitest";
import { searchTemplates, TEMPLATE_CATEGORIES, TEMPLATES } from "./catalog";

describe("template catalogue", () => {
  it("has unique ids", () => {
    const ids = TEMPLATES.map((t) => t.id);
    expect(new Set(ids).size).toBe(ids.length);
  });
  it("covers every required template", () => {
    const required = [
      "independent-work", "coursework", "bachelor-thesis", "master-thesis", "dissertation", "research-article",
      "abstract", "textbook", "study-guide", "presentation-notes", "business-letter", "application", "report",
      "meeting-minutes", "contract", "proposal", "cv", "resume", "recommendation-letter",
    ];
    expect(TEMPLATES.map((t) => t.id).sort()).toEqual(required.sort());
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
    expect(res.map((t) => t.id).sort()).toEqual(["cv", "recommendation-letter", "resume"]);
  });
  it("matches any language, case-insensitively", () => {
    expect(searchTemplates(TEMPLATES, "KURS").map((t) => t.id)).toContain("coursework");
    expect(searchTemplates(TEMPLATES, "договор").map((t) => t.id)).toContain("contract");
    expect(searchTemplates(TEMPLATES, "meeting").map((t) => t.id)).toEqual(["meeting-minutes"]);
  });
  it("combines query and category", () => {
    expect(searchTemplates(TEMPLATES, "kurs", "business")).toEqual([]);
  });
  it("finds Uzbek templates whatever script the query is typed in", () => {
    const ids = (q: string) => searchTemplates(TEMPLATES, q).map((t) => t.id);
    expect(ids("mustaqil ish")).toContain("independent-work");
    expect(ids("mustaqil iş")).toContain("independent-work");
    expect(ids("мустақил иш")).toContain("independent-work");
  });
});
