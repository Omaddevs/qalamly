import type { MessageKey } from "../../i18n";

/** Languages shown in the translation pickers. More can come from the provider later. */
export const TRANSLATION_LANGUAGES = ["uz", "ru", "en", "tr", "de", "it", "fr"] as const;
export type TranslationLanguage = (typeof TRANSLATION_LANGUAGES)[number];
/** Cap on text sent for one translation, so large documents are never shipped whole. */
export const MAX_SOURCE_CHARS = 5000;

export type SourceLanguage = TranslationLanguage | "auto";

export function languageLabelKey(code: TranslationLanguage): MessageKey {
  return `lang.${code}` as MessageKey;
}

/** Swap source and target. With "auto" as source there is nothing to swap back to, so keep it. */
export function swapLanguages(
  source: SourceLanguage,
  target: TranslationLanguage,
): { source: SourceLanguage; target: TranslationLanguage } {
  if (source === "auto") return { source, target };
  return { source: target, target: source };
}
