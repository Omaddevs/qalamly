import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import { uz, type MessageKey, type Messages } from "./locales/uz";
import { en } from "./locales/en";
import { ru } from "./locales/ru";

export type Locale = "uz" | "en" | "ru";
export const DEFAULT_LOCALE: Locale = "uz";
export const LOCALES: Record<Locale, Messages> = { uz, en, ru };
/** Each language's name in that language (for the language picker). */
export const LOCALE_NAMES: Record<Locale, string> = { uz: "Özbekça", en: "English", ru: "Русский" };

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

const UZ_TIME_ZONES = new Set(["Asia/Tashkent", "Asia/Samarkand"]);

/**
 * The language to open in when the user has not chosen one: Uzbek or Russian when Office or the
 * system speaks it, Uzbek in Uzbekistan's time zone (many there run Word in English), else English.
 */
export function pickLocale(languages: readonly (string | undefined)[], timeZone?: string): Locale {
  for (const tag of languages) {
    const base = tag?.toLowerCase().split(/[-_]/)[0];
    if (base === "uz") return "uz";
    if (base === "ru") return "ru";
  }
  return timeZone && UZ_TIME_ZONES.has(timeZone) ? "uz" : "en";
}

function storedLocale(): Locale | null {
  try {
    const stored = globalThis.localStorage?.getItem(STORAGE_KEY);
    return isLocale(stored) ? stored : null;
  } catch {
    return null; // storage can be blocked in some Office web views
  }
}

function environmentLocale(officeLanguage?: string): Locale {
  let timeZone: string | undefined;
  try {
    timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  } catch {
    timeZone = undefined;
  }
  const nav = globalThis.navigator;
  return pickLocale([officeLanguage, ...(nav?.languages ?? []), nav?.language], timeZone);
}

function loadLocale(): Locale {
  return storedLocale() ?? environmentLocale();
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
  // Office's own display language is known only once Office.js is ready; until the user picks a
  // language, follow it.
  useEffect(() => {
    if (initialLocale || storedLocale() || typeof Office === "undefined" || typeof Office.onReady !== "function") return;
    let live = true;
    Office.onReady()
      .then(() => {
        const office = Office.context?.displayLanguage;
        if (live && office && !storedLocale()) setLocaleState(environmentLocale(office));
      })
      .catch(() => { /* not in Office: keep the browser's language */ });
    return () => { live = false; };
  }, [initialLocale]);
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
