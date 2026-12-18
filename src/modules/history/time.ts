import type { Locale } from "../../i18n";

const TAG: Record<Locale, string> = { uz: "uz-Latn-UZ", en: "en-GB", ru: "ru-RU" };

const pad = (n: number) => String(n).padStart(2, "0");

/**
 * A short time for a history entry: the clock time today, the weekday this week, else the date.
 * Built by hand for Uzbek, since not every Office web view has Uzbek in Intl.
 */
export function relativeTime(at: number, locale: Locale, now: number = Date.now()): string {
  const d = new Date(at);
  const n = new Date(now);
  const sameDay = d.toDateString() === n.toDateString();
  const clock = `${pad(d.getHours())}:${pad(d.getMinutes())}`;
  if (sameDay) return clock;
  const days = Math.round((new Date(n.getFullYear(), n.getMonth(), n.getDate()).getTime() - new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime()) / 86_400_000);
  if (locale === "uz") {
    const WEEK = ["Yak", "Duş", "Seş", "Çor", "Pay", "Juma", "Şan"];
    const MONTHS = ["yan", "fev", "mar", "apr", "may", "iyun", "iyul", "avg", "sen", "okt", "noy", "dek"];
    if (days > 0 && days < 7) return `${WEEK[d.getDay()]}, ${clock}`;
    return `${d.getDate()}-${MONTHS[d.getMonth()]}${d.getFullYear() === n.getFullYear() ? "" : ` ${d.getFullYear()}`}`;
  }
  try {
    if (days > 0 && days < 7) return `${new Intl.DateTimeFormat(TAG[locale], { weekday: "short" }).format(d)}, ${clock}`;
    return new Intl.DateTimeFormat(TAG[locale], d.getFullYear() === n.getFullYear() ? { day: "numeric", month: "short" } : { day: "numeric", month: "short", year: "numeric" }).format(d);
  } catch {
    return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`;
  }
}

/** The full date and time, for a tooltip. */
export function fullTime(at: number, locale: Locale): string {
  const d = new Date(at);
  const clock = `${pad(d.getHours())}:${pad(d.getMinutes())}`;
  if (locale === "uz") return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}, ${clock}`;
  try {
    return new Intl.DateTimeFormat(TAG[locale], { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" }).format(d);
  } catch {
    return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}, ${clock}`;
  }
}
