import { createContext, useCallback, useContext, useMemo, useState, type ReactNode } from "react";
import { uz, type MessageKey, type Messages } from "./locales/uz";
import { en } from "./locales/en";
import { ru } from "./locales/ru";

export type Locale = "uz" | "en" | "ru";
export const DEFAULT_LOCALE: Locale = "uz";
export const LOCALES: Record<Locale, Messages> = { uz, en, ru };

export function translate(locale: Locale, key: MessageKey): string {
  return LOCALES[locale][key] ?? LOCALES[DEFAULT_LOCALE][key] ?? key;
}

interface I18nValue {
  locale: Locale;
  setLocale: (locale: Locale) => void;
  t: (key: MessageKey) => string;
}

const I18nContext = createContext<I18nValue | null>(null);

export function I18nProvider({ children, initialLocale = DEFAULT_LOCALE }: { children: ReactNode; initialLocale?: Locale }) {
  const [locale, setLocale] = useState<Locale>(initialLocale);
  const t = useCallback((key: MessageKey) => translate(locale, key), [locale]);
  const value = useMemo(() => ({ locale, setLocale, t }), [locale, t]);
  return <I18nContext.Provider value={value}>{children}</I18nContext.Provider>;
}

export function useI18n(): I18nValue {
  const ctx = useContext(I18nContext);
  if (!ctx) throw new Error("useI18n must be used inside <I18nProvider>");
  return ctx;
}

export type { MessageKey };
