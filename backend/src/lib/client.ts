// Where a request comes from, for the admin panel: the Office app and platform the add-in reports
// (X-Qalam-App, X-Qalam-Client), the OS and browser from the User-Agent, and the country from the
// time zone the add-in reports. No GeoIP database.

import type { FastifyRequest } from "fastify";
import { isProduct, type Product } from "../billing/products.js";

export type SignupMethod = "google" | "telegram" | "password" | "admin";

export interface ClientEnv {
  app: Product | null;
  /** Office.PlatformType: PC, Mac, OfficeOnline, iOS, Android, Universal. */
  platform: string | null;
  /** Office build, e.g. 16.0.17928.20114. */
  version: string | null;
  timezone: string | null;
  lang: string | null;
  country: string | null;
}

const PLATFORMS = new Set(["PC", "Mac", "OfficeOnline", "iOS", "Android", "Universal"]);
const clean = (v: string | undefined, re: RegExp, max: number) => (v && v.length <= max && re.test(v) ? v : null);

/** X-Qalam-Client: "platform=Mac; version=16.92; tz=Asia/Tashkent; lang=uz-UZ". */
export function clientEnv(req: FastifyRequest): ClientEnv {
  const appHeader = String(req.headers["x-qalam-app"] ?? "");
  const raw = String(req.headers["x-qalam-client"] ?? "");
  const kv = new Map<string, string>();
  for (const part of raw.split(";")) {
    const i = part.indexOf("=");
    if (i > 0) kv.set(part.slice(0, i).trim(), part.slice(i + 1).trim());
  }
  const platform = kv.get("platform");
  const timezone = clean(kv.get("tz"), /^[A-Za-z_]+(\/[A-Za-z0-9_+-]+){0,2}$/, 64);
  const lang = clean(kv.get("lang"), /^[A-Za-z]{2,3}([-_][A-Za-z0-9]{2,8})*$/, 20);
  return {
    // Only a request that says where it runs counts: an add-in request without the header is Word.
    app: raw && isProduct(appHeader) ? appHeader : null,
    platform: platform && PLATFORMS.has(platform) ? platform : null,
    version: clean(kv.get("version"), /^[0-9][0-9.]{0,30}$/, 32),
    timezone,
    lang,
    country: countryOf(timezone, lang),
  };
}

/** OS and browser from a User-Agent. */
export function parseUa(ua: string | null | undefined): { os: string | null; browser: string | null } {
  if (!ua) return { os: null, browser: null };
  const os = /Windows/.test(ua) ? "Windows"
    : /iPhone|iPad|iPod/.test(ua) ? "iOS"
    : /Android/.test(ua) ? "Android"
    : /Mac OS X|Macintosh/.test(ua) ? "macOS"
    : /CrOS/.test(ua) ? "ChromeOS"
    : /Linux/.test(ua) ? "Linux"
    : null;
  const browser = /Edg(e|A|iOS)?\//.test(ua) ? "Edge"
    : /OPR\/|Opera/.test(ua) ? "Opera"
    : /YaBrowser/.test(ua) ? "Yandex"
    : /Firefox|FxiOS/.test(ua) ? "Firefox"
    : /Chrome|CriOS/.test(ua) ? "Chrome"
    : /Safari/.test(ua) ? "Safari"
    : /AppleWebKit/.test(ua) ? "WebView"
    : null;
  return { os, browser };
}

// IANA time zone → country (ISO 3166-1 alpha-2), for the zones people here actually use.
const TZ = `
Asia/Tashkent,Asia/Samarkand:UZ|Asia/Almaty,Asia/Qyzylorda,Asia/Aqtobe,Asia/Aqtau,Asia/Atyrau,Asia/Oral,Asia/Qostanay:KZ|Asia/Bishkek:KG|Asia/Dushanbe:TJ|Asia/Ashgabat:TM
Europe/Moscow,Europe/Kaliningrad,Europe/Samara,Europe/Volgograd,Europe/Saratov,Europe/Ulyanovsk,Europe/Astrakhan,Europe/Kirov,Asia/Yekaterinburg,Asia/Omsk,Asia/Novosibirsk,Asia/Barnaul,Asia/Tomsk,Asia/Novokuznetsk,Asia/Krasnoyarsk,Asia/Irkutsk,Asia/Chita,Asia/Yakutsk,Asia/Vladivostok,Asia/Magadan,Asia/Sakhalin,Asia/Kamchatka:RU
Europe/Kiev,Europe/Kyiv:UA|Europe/Minsk:BY|Asia/Baku:AZ|Asia/Tbilisi:GE|Asia/Yerevan:AM|Europe/Chisinau:MD
Europe/Istanbul,Asia/Istanbul:TR|Asia/Dubai:AE|Asia/Riyadh:SA|Asia/Qatar:QA|Asia/Kuwait:KW|Asia/Tehran:IR|Asia/Kabul:AF|Asia/Karachi:PK
Asia/Kolkata,Asia/Calcutta:IN|Asia/Shanghai,Asia/Urumqi:CN|Asia/Hong_Kong:HK|Asia/Tokyo:JP|Asia/Seoul:KR|Asia/Singapore:SG|Asia/Kuala_Lumpur:MY|Asia/Bangkok:TH
Europe/London:GB|Europe/Dublin:IE|Europe/Paris:FR|Europe/Berlin:DE|Europe/Amsterdam:NL|Europe/Brussels:BE|Europe/Zurich:CH|Europe/Vienna:AT|Europe/Rome:IT|Europe/Madrid:ES|Europe/Lisbon:PT
Europe/Stockholm:SE|Europe/Oslo:NO|Europe/Copenhagen:DK|Europe/Helsinki:FI|Europe/Warsaw:PL|Europe/Prague:CZ|Europe/Budapest:HU|Europe/Bucharest:RO|Europe/Sofia:BG|Europe/Athens:GR|Europe/Riga:LV|Europe/Vilnius:LT|Europe/Tallinn:EE
America/New_York,America/Chicago,America/Denver,America/Los_Angeles,America/Phoenix,America/Anchorage,Pacific/Honolulu:US|America/Toronto,America/Vancouver,America/Edmonton,America/Winnipeg:CA
Australia/Sydney,Australia/Melbourne,Australia/Brisbane,Australia/Perth:AU|Africa/Cairo:EG`;

const TZ_COUNTRY = new Map<string, string>();
for (const group of TZ.trim().split(/[|\n]/)) {
  const [zones, cc] = group.split(":");
  for (const z of (zones ?? "").split(",")) if (cc) TZ_COUNTRY.set(z.trim(), cc);
}

/** Country from the time zone, else from a region in the language tag (ru-RU → RU). */
export function countryOf(timezone: string | null, lang: string | null): string | null {
  const byTz = timezone ? TZ_COUNTRY.get(timezone) : undefined;
  if (byTz) return byTz;
  return /^[a-z]{2,3}[-_]([A-Z]{2})$/.exec(lang ?? "")?.[1] ?? null;
}
