// What the lite pane's build puts in place of src/i18n (a React context): the main app's text modules
// that read the language through useI18n() (src/modules/excelKit/texts.ts) get it from here instead.
// A section sets the language before it asks for its texts.

let locale = "uz";

export function setShimLocale(l: string) {
  locale = l;
}

export function useI18n(): { locale: string } {
  return { locale: locale };
}

// The main app's text types, for the modules that name them (erased in the build).
export type { Locale, MessageKey } from "../i18n/index";
