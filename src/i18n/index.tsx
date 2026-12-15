import { createContext, useCallback, useContext, useMemo, useState, type ReactNode } from "react";
import { uz, type MessageKey, type Messages } from "./locales/uz";
import { en } from "./locales/en";
import { ru } from "./locales/ru";

export type Locale = "uz" | "en" | "ru";
export const DEFAULT_LOCALE: Locale = "uz";
export const LOCALES: Record<Locale, Messages> = { uz, en, ru };
/** Each language's name in that language (for the language picker). */
export const LOCALE_NAMES: Record<Locale, string> = { uz: "O‘zbekcha", en: "English", ru: "Русский" };

export type MessageParams = Record<string, string | number>;

export function translate(locale: Locale, key: MessageKey, params?: MessageParams): string {
  const template = LOCALES[locale][key] ?? LOCALES[DEFAULT_LOCALE][key] ?? key;
  if (!params) return template;
  return template.replace(/\{(\w+)\}/g, (match, name: string) =>
    name in params ? String(params[name]) : match,
  );
}

export function isLocale(value: unknown): value is Locale {
  return value === "uz" || value === "en" || value === "ru";
}

const STORAGE_KEY = "officeai.locale";

function loadLocale(): Locale {
  try {
    const stored = globalThis.localStorage?.getItem(STORAGE_KEY);
    return isLocale(stored) ? stored : DEFAULT_LOCALE;
  } catch {
    return DEFAULT_LOCALE; // storage can be blocked in some Office web views
  }
}

function saveLocale(locale: Locale): void {
  try {
    globalThis.localStorage?.setItem(STORAGE_KEY, locale);
  } catch {
    /* non-fatal: the choice just isn't remembered */
  }
}

interface I18nValue {
  locale: Locale;
  setLocale: (locale: Locale) => void;
  t: (key: MessageKey, params?: MessageParams) => string;
}

const I18nContext = createContext<I18nValue | null>(null);

export function I18nProvider({ children, initialLocale }: { children: ReactNode; initialLocale?: Locale }) {
  const [locale, setLocaleState] = useState<Locale>(() => initialLocale ?? loadLocale());
  const setLocale = useCallback((next: Locale) => {
    setLocaleState(next);
    saveLocale(next);
  }, []);
  const t = useCallback((key: MessageKey, params?: MessageParams) => translate(locale, key, params), [locale]);
  const value = useMemo(() => ({ locale, setLocale, t }), [locale, setLocale, t]);
  return <I18nContext.Provider value={value}>{children}</I18nContext.Provider>;
}

export function useI18n(): I18nValue {
  const ctx = useContext(I18nContext);
  if (!ctx) throw new Error("useI18n must be used inside <I18nProvider>");
  return ctx;
}

export type { MessageKey };
