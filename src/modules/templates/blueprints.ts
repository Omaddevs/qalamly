// How each template is laid out in Word: its typographic profile, whether it has a cover page
// and a table of contents, and the fixed words on them in each document language.
// The content itself comes from the backend; ids match backend/src/ai/templates.ts.

export type DocLang = "uz" | "ru" | "en";
export type Profile = "article" | "business" | "cv";

type L = Record<DocLang, string>;

export interface Blueprint {
  /** Long documents are planned first, then written section by section. */
  long: boolean;
  profile: Profile;
  /** A cover page: organisation, document type, title, author, city and year. */
  titlePage: "cover" | null;
  workType?: L;
  tocHeading?: L;
  authorLabel?: L;
}

export const TITLE_WORDS = {
  city: { uz: "Toshkent", ru: "Ташкент", en: "Tashkent" } as L,
};

const single = (profile: Profile): Blueprint => ({ long: false, profile, titlePage: null });

export const BLUEPRINTS: Record<string, Blueprint> = {
  "business-plan": {
    long: true, profile: "business", titlePage: "cover",
    workType: { uz: "BIZNES-REJA", ru: "БИЗНЕС-ПЛАН", en: "BUSINESS PLAN" },
    tocHeading: { uz: "MUNDARIJA", ru: "СОДЕРЖАНИЕ", en: "CONTENTS" },
    authorLabel: { uz: "Tayyorladi:", ru: "Подготовил(а):", en: "Prepared by:" },
  },
  "press-release": single("article"),
  cv: single("cv"),
  resume: single("cv"),
};

export const blueprintOf = (id: string): Blueprint => BLUEPRINTS[id] ?? single("business");
