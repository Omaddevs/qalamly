// The account's glossary (backend/src/me/glossary.ts): the server applies it to every translation.
// Types and the form's first languages, shared with the Office 2016 pane (src/legacy/glossary.ts).

import type { TranslationLanguage } from "./languages";

export interface GlossaryTerm {
  id: string;
  source: string;
  sourceLang: TranslationLanguage;
  target: string;
  targetLang: TranslationLanguage;
}

export interface GlossaryState {
  /** Newest first. */
  terms: GlossaryTerm[];
  limit: number;
}

export const TERM_CHARS = 100;

/** The form's languages at first, matching its example words (gl.sourcePh, gl.targetPh). */
export const firstLanguages = (locale: string): [TranslationLanguage, TranslationLanguage] =>
  (locale === "ru" ? ["ru", "en"] : locale === "en" ? ["en", "ru"] : ["uz", "ru"]);
