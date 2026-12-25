// Numbers, dates and labels for the admin panel. Dates are shown in Tashkent time.

const TZ = "Asia/Tashkent";

export const fmt = (n: number | null | undefined) => (n == null ? "—" : new Intl.NumberFormat("ru-RU").format(n));

/** 1 234 567 → 1,2 mln */
export function compact(n: number): string {
  if (n >= 1_000_000) return `${(n / 1_000_000).toFixed(n >= 10_000_000 ? 0 : 1).replace(".", ",")} mln`;
  if (n >= 10_000) return `${Math.round(n / 1000)} ming`;
  return fmt(n);
}

export const pct = (x: number, digits = 0) => `${(x * 100).toFixed(digits).replace(".", ",")}%`;

const MONTHS = ["yan", "fev", "mar", "apr", "may", "iyn", "iyl", "avg", "sen", "okt", "noy", "dek"];

function parts(iso: string) {
  const d = new Date(iso);
  const p = new Intl.DateTimeFormat("en-GB", { timeZone: TZ, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hour12: false })
    .formatToParts(d);
  const get = (t: string) => p.find((x) => x.type === t)?.value ?? "";
  return { y: get("year"), m: Number(get("month")), d: Number(get("day")), hh: get("hour"), mm: get("minute") };
}

export function dateOnly(iso: string | null | undefined): string {
  if (!iso) return "—";
  const p = parts(iso);
  return `${p.d}-${MONTHS[p.m - 1] ?? ""}, ${p.y}`;
}

export function dateTime(iso: string | null | undefined): string {
  if (!iso) return "—";
  const p = parts(iso);
  return `${p.d}-${MONTHS[p.m - 1] ?? ""} ${p.y}, ${p.hh}:${p.mm}`;
}

/** "2026-12-16" → "16-dek" */
export function dayLabel(day: string): string {
  const [, m, d] = day.split("-");
  return `${Number(d)}-${MONTHS[Number(m) - 1] ?? ""}`;
}

/** How long ago, in short Uzbek: "hozir", "5 daq", "3 soat", "2 kun". */
export function ago(iso: string | null | undefined): string {
  if (!iso) return "hech qachon";
  const s = (Date.now() - Date.parse(iso)) / 1000;
  if (s < 60) return "hozirgina";
  if (s < 3600) return `${Math.floor(s / 60)} daqiqa oldin`;
  if (s < 86_400) return `${Math.floor(s / 3600)} soat oldin`;
  if (s < 30 * 86_400) return `${Math.floor(s / 86_400)} kun oldin`;
  if (s < 365 * 86_400) return `${Math.floor(s / (30 * 86_400))} oy oldin`;
  return `${Math.floor(s / (365 * 86_400))} yil oldin`;
}

/** Days left until `iso` (negative when past). */
export const daysLeft = (iso: string) => Math.ceil((Date.parse(iso) - Date.now()) / 86_400_000);

export const PLAN_LABEL: Record<string, string> = { free: "Bepul", pro: "Pro" };

export const ACTION_LABEL: Record<string, string> = {
  "admin.login": "Admin panelga kirdi",
  "admin.password": "Admin parolini oʻzgartirdi",
  "users.export": "Roʻyxatni CSV qilib yukladi",
  "user.create": "Hisob yaratdi",
  "user.update": "Profilni tahrirladi",
  "user.plan": "Obunani oʻzgartirdi",
  "user.password": "Parolni yangiladi",
  "user.unlink": "Kirish usulini uzdi",
  "user.block": "Blokladi",
  "user.unblock": "Blokdan chiqardi",
  "user.logout": "Hamma qurilmalardan chiqardi",
  "user.session_end": "Bitta sessiyani tugatdi",
  "user.device_swaps_reset": "Qurilma almashtirishlarini nolga tushirdi",
  "settings.economics": "Xarajat himoyasini oʻzgartirdi",
  "settings.devices": "Qurilma limitini oʻzgartirdi",
  "user.reset_usage": "Bugungi limitni tikladi",
  "user.message": "Telegramda xabar yubordi",
  "user.delete": "Hisobni oʻchirdi",
  "settings.limits": "Tarif limitlarini oʻzgartirdi",
  "settings.plans": "Obuna narxlarini oʻzgartirdi",
  "settings.cards": "Toʻlov kartalarini oʻzgartirdi",
  "payment.approve": "Toʻlovni tasdiqladi",
  "payment.reject": "Toʻlovni rad etdi",
  "payment.revoke": "Toʻlovni bekor qildi",
  "bot.admin_add": "Botga admin qoʻshdi",
  "bot.admin_remove": "Bot adminini olib tashladi",
  "bot.broadcast": "Botda hammaga xabar yubordi",
  "donation.approve": "Donatni tasdiqladi",
  "donation.reject": "Donatni rad etdi",
  "donation.hide": "Donatni devordan yashirdi",
  "donation.show": "Donatni devorda koʻrsatdi",
  "donation.reply": "Donatga tashakkurnoma yozdi",
  "settings.donations": "Donat sozlamalarini oʻzgartirdi",
  "settings.telegram": "Telegram xabarlari chatini oʻzgartirdi",
  "notification.send": "Bildirishnoma yubordi",
  "notification.delete": "Bildirishnomani qaytarib oldi",
  "support.reply": "Yordamda javob yozdi",
  "support.close": "Murojaatni yopdi",
  "support.reopen": "Murojaatni qayta ochdi",
};

export const FIELD_LABEL: Record<string, string> = {
  name: "Ism",
  email: "Email",
  phone: "Telefon",
  admin_note: "Izoh",
  daily_units: "Shaxsiy limit",
  device_limit: "Qurilma limiti",
};

/** A short, readable device name from a User-Agent. */
export function deviceOf(ua: string | null | undefined): string {
  if (!ua) return "Nomaʼlum qurilma";
  const os = /Windows/i.test(ua) ? "Windows" : /Mac OS X|Macintosh/i.test(ua) ? "macOS" : /iPhone|iPad/i.test(ua) ? "iOS" : /Android/i.test(ua) ? "Android" : /Linux/i.test(ua) ? "Linux" : "";
  const app = /Edg\//.test(ua) ? "Edge" : /Chrome\//.test(ua) ? "Chrome" : /Firefox\//.test(ua) ? "Firefox" : /Safari\//.test(ua) ? "Safari" : /WebView|wv\)/i.test(ua) ? "WebView" : "";
  const office = /Microsoft Office|Office\/|ms-office/i.test(ua) ? "Office" : "";
  return [office || app, os].filter(Boolean).join(" · ") || ua.slice(0, 40);
}

/** Two letters for an avatar. */
export function initials(name: string | null, fallback: string | null): string {
  const src = (name || fallback || "?").trim();
  const words = src.split(/\s+/).filter(Boolean);
  const two = words.length > 1 ? `${words[0]?.[0] ?? ""}${words[1]?.[0] ?? ""}` : src.slice(0, 2);
  return two.toUpperCase();
}

export const displayName = (u: { name: string | null; email: string | null; phone: string | null }) => u.name || u.email || u.phone || "Ismsiz";

export const METHOD_LABEL: Record<string, string> = {
  google: "Google", telegram: "Telegram", password: "Email / telefon", admin: "Admin yaratgan", "": "Nomaʼlum",
};

/** Office.PlatformType → what people call it. */
export const PLATFORM_LABEL: Record<string, string> = {
  PC: "Windows", Mac: "Mac", OfficeOnline: "Office Online (brauzer)", iOS: "iPad / iPhone", Android: "Android",
  Universal: "Windows (Universal)", "": "Nomaʼlum",
};

export const APP_LABEL: Record<string, string> = { word: "Word", excel: "Excel", powerpoint: "PowerPoint", "": "Hali ishlatmagan" };

const regionNames = (() => {
  try {
    return new Intl.DisplayNames(["uz"], { type: "region" });
  } catch {
    return null;
  }
})();

/** "UZ" → "Oʻzbekiston". */
export function countryName(cc: string | null | undefined): string {
  if (!cc) return "Nomaʼlum";
  try {
    return regionNames?.of(cc) ?? cc;
  } catch {
    return cc;
  }
}

/** "UZ" → 🇺🇿. */
export function flag(cc: string | null | undefined): string {
  if (!cc || !/^[A-Z]{2}$/.test(cc)) return "🌐";
  return String.fromCodePoint(...[...cc].map((c) => 0x1f1a5 + c.charCodeAt(0)));
}
