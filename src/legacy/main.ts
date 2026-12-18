// The lite pane: what Office 2016 and 2019 get. They open add-ins in Internet Explorer 11, where the
// main app (React 19, Fluent UI 9) cannot run, and they lack the Word/Excel API sets it needs.
// taskpane.html loads this file instead when the engine is too old (see its inline check).
//
// Rules for this file, so it still runs once compiled to ES5 (scripts/build-legacy.mjs):
//   - no async/await, Promise, fetch, Map/Set iteration, for…of over anything but arrays,
//     String#includes/startsWith (polyfilled below only for alifbo.ts), Object.assign, Array#find;
//   - Office: only the Common API (getSelectedDataAsync / setSelectedDataAsync), which Word and
//     Excel have had since Office 2013 with no requirement sets;
//   - CSS: no custom properties, no grid.
// The server is the same as the main app's: same accounts, units, device limit and error codes.

import { convert, detectScript, type Script } from "../modules/transliteration/alifbo";

declare const __API_BASE__: string;
declare const __APP_VERSION__: string;

// ── polyfills alifbo.ts needs ─────────────────────────────────────────────
/* eslint-disable no-extend-native */
const SP = String.prototype as unknown as { includes?: unknown };
if (!SP.includes) {
  (String.prototype as unknown as { includes: (s: string, from?: number) => boolean }).includes = function (this: string, s: string, from?: number) {
    return this.indexOf(s, from || 0) !== -1;
  };
}

// ── text ──────────────────────────────────────────────────────────────────
type Lang = "uz" | "ru" | "en";
type Dict = Record<string, string>;

const UZ: Dict = {
  lite: "Yengil versiya",
  liteNote: "Office 2016/2019 uçun sodda versiya. Barça imkoniyatlar (jadval, diagramma, agent amallari) — Microsoft 365, Office 2021+ yoki brauzerdagi Word/Excel'da.",
  more: "Batafsil",
  tabChat: "AI chat", tabTr: "Tarjima", tabTl: "Kirill ↔ Lotin", tabFx: "Formula",
  login: "Kiriş", signup: "Röyxatdan ötiş", logout: "Çiqiş", account: "Hisob",
  loginField: "Email yoki telefon", password: "Parol", name: "Ism (ixtiyoriy)",
  submitLogin: "Kiriş", submitSignup: "Hisob yaratiş",
  orTelegram: "yoki", viaTelegram: "Telegram orqali",
  phone: "Telefon raqam", tgStart: "Davom etiş", tgOpen: "Telegram'da oçiş",
  tgWait: "Telegram botida raqamingizni tasdiqlang, söng şu yerga qayting…",
  tgCode: "Botdan kelgan 6 xonali kod", tgVerify: "Tasdiqlaş", tgExpired: "Vaqt tugadi. Qaytadan boşlang.",
  needLogin: "AI funksiyalar uçun hisobingizga kiring. Kirill ↔ Lotin hisobsiz işlaydi.",
  units: "AI birlik qoldi: {n}",
  chatHint: "Savol yoki topşiriq yozing. Masalan: «Belgilangan matnni rasmiy uslubda qayta yoz».",
  withSel: "Belgilangan matnni ham yuboriş", withSelX: "Belgilangan kataklarni ham yuboriş",
  send: "Yuboriş", newChat: "Yangi suhbat", thinking: "Javob tayyorlanmoqda…",
  insert: "Hujjatga qöyiş", insertX: "Katakka qöyiş", copy: "Nusxa oliş", copied: "Nusxa olindi",
  inserted: "Qöyildi. Word'da Ctrl+Z bilan qaytarasiz.", insertedX: "Yozildi.",
  trTo: "Qaysi tilga", trRun: "Belgilangan matnni tarjima qiliş", trRunX: "Belgilangan kataklarni tarjima qiliş",
  replace: "Almaştiriş", trDoneX: "{n} ta katak tarjima qilindi.",
  tlTo: "Qaysi yozuvga", tlOld: "Lotin (joriy)", tlNew: "Yangi lotin (Ö, Ğ, Ş, Ç)", tlCyr: "Kirill",
  tlRun: "Belgilangan matnni öğiriş", tlRunX: "Belgilangan kataklarni öğiriş", tlDoneX: "{n} ta katak öğirildi.",
  tlNote: "Internetsiz va hisobsiz işlaydi. Almaştirişda Word matn formatini (qalin, kursiv) saqlamaydi — Ctrl+Z bilan qaytariş mumkin.",
  fxHint: "Formula nima qilişi kerak? Masalan: «B ustundagi summalarning yiğindisi».",
  fxRun: "Formula yoziş", fxWrite: "Katakka yoziş",
  emptySel: "Avval hujjatda matn yoki kataklarni belgilang.",
  tooLong: "Belgilangan matn juda uzun. Kiçikroq qismini belgilang.",
  noCells: "Belgilangan kataklarda matn yöq.",
  errNet: "Server bilan aloqa yöq. Internetni tekşirib, qayta urinib köring.",
  errGeneric: "Xatolik yuz berdi. Qayta urinib köring.",
  errOffice: "Office belgilangan joyni öqiy olmadi: {m}",
  quotaMore: "Köproq AI birlik uçun oylik obuna oling: brauzerdagi Word yoki Excel'da qalamly → Hisob → Obunalar.",
  devTitle: "Qurilmalar limiti", devText: "Bu obuna bitta qurilmada işlaydi. Davom etiş uçun eski qurilmani öçiring:",
  devRemove: "Öçiriş va kiriş", devLast: "Oxirgi marta: {d}", devSwaps: "30 kunda almaştiriş: {u}/{m}",
  removed: "Hisobingiz boşqa qurilmada oçildi, şu yerdan çiqarildingiz.",
  you: "Siz", ai: "qalamly",
};

const RU: Dict = {
  lite: "Облегчённая версия",
  liteNote: "Простая версия для Office 2016/2019. Все возможности (таблицы, диаграммы, действия агента) — в Microsoft 365, Office 2021+ или Word/Excel в браузере.",
  more: "Подробнее",
  tabChat: "AI-чат", tabTr: "Перевод", tabTl: "Кириллица ↔ латиница", tabFx: "Формула",
  login: "Вход", signup: "Регистрация", logout: "Выйти", account: "Аккаунт",
  loginField: "Email или телефон", password: "Пароль", name: "Имя (необязательно)",
  submitLogin: "Войти", submitSignup: "Создать аккаунт",
  orTelegram: "или", viaTelegram: "Через Telegram",
  phone: "Номер телефона", tgStart: "Продолжить", tgOpen: "Открыть в Telegram",
  tgWait: "Подтвердите номер в боте Telegram и вернитесь сюда…",
  tgCode: "6-значный код из бота", tgVerify: "Подтвердить", tgExpired: "Время истекло. Начните заново.",
  needLogin: "Для функций AI войдите в аккаунт. Кириллица ↔ латиница работает без аккаунта.",
  units: "Осталось AI-единиц: {n}",
  chatHint: "Напишите вопрос или задачу. Например: «Перепиши выделенный текст официально».",
  withSel: "Отправить и выделенный текст", withSelX: "Отправить и выделенные ячейки",
  send: "Отправить", newChat: "Новый чат", thinking: "Готовим ответ…",
  insert: "Вставить в документ", insertX: "Вставить в ячейку", copy: "Копировать", copied: "Скопировано",
  inserted: "Вставлено. Отменить — Ctrl+Z в Word.", insertedX: "Записано.",
  trTo: "На какой язык", trRun: "Перевести выделенный текст", trRunX: "Перевести выделенные ячейки",
  replace: "Заменить", trDoneX: "Переведено ячеек: {n}.",
  tlTo: "В какую письменность", tlOld: "Латиница (текущая)", tlNew: "Новая латиница (Ö, Ğ, Ş, Ç)", tlCyr: "Кириллица",
  tlRun: "Преобразовать выделенный текст", tlRunX: "Преобразовать выделенные ячейки", tlDoneX: "Преобразовано ячеек: {n}.",
  tlNote: "Работает без интернета и аккаунта. При замене Word не сохраняет оформление (жирный, курсив) — отменить можно через Ctrl+Z.",
  fxHint: "Что должна делать формула? Например: «Сумма значений в столбце B».",
  fxRun: "Написать формулу", fxWrite: "Записать в ячейку",
  emptySel: "Сначала выделите текст или ячейки в документе.",
  tooLong: "Выделенный текст слишком длинный. Выделите часть поменьше.",
  noCells: "В выделенных ячейках нет текста.",
  errNet: "Нет связи с сервером. Проверьте интернет и попробуйте снова.",
  errGeneric: "Произошла ошибка. Попробуйте снова.",
  errOffice: "Office не смог прочитать выделение: {m}",
  quotaMore: "Чтобы получить больше AI-единиц, оформите месячную подписку: qalamly в Word или Excel в браузере → Аккаунт → Подписки.",
  devTitle: "Лимит устройств", devText: "Эта подписка работает на одном устройстве. Чтобы продолжить, удалите старое устройство:",
  devRemove: "Удалить и войти", devLast: "Последний раз: {d}", devSwaps: "Замен за 30 дней: {u}/{m}",
  removed: "Аккаунт открыт на другом устройстве, здесь вы вышли из него.",
  you: "Вы", ai: "qalamly",
};

const EN: Dict = {
  lite: "Lite version",
  liteNote: "A simple version for Office 2016/2019. Everything else (tables, charts, agent actions) is in Microsoft 365, Office 2021+ or Word/Excel on the web.",
  more: "More",
  tabChat: "AI Chat", tabTr: "Translate", tabTl: "Cyrillic ↔ Latin", tabFx: "Formula",
  login: "Log in", signup: "Sign up", logout: "Log out", account: "Account",
  loginField: "Email or phone", password: "Password", name: "Name (optional)",
  submitLogin: "Log in", submitSignup: "Create account",
  orTelegram: "or", viaTelegram: "With Telegram",
  phone: "Phone number", tgStart: "Continue", tgOpen: "Open in Telegram",
  tgWait: "Confirm your number in the Telegram bot, then come back here…",
  tgCode: "6-digit code from the bot", tgVerify: "Confirm", tgExpired: "Time ran out. Start again.",
  needLogin: "Sign in to use the AI features. Cyrillic ↔ Latin works without an account.",
  units: "AI units left: {n}",
  chatHint: "Type a question or task. For example: “Rewrite the selected text in a formal style”.",
  withSel: "Also send the selected text", withSelX: "Also send the selected cells",
  send: "Send", newChat: "New chat", thinking: "Writing the answer…",
  insert: "Insert into document", insertX: "Put in cell", copy: "Copy", copied: "Copied",
  inserted: "Inserted. Undo with Ctrl+Z in Word.", insertedX: "Written.",
  trTo: "Into", trRun: "Translate the selected text", trRunX: "Translate the selected cells",
  replace: "Replace", trDoneX: "{n} cells translated.",
  tlTo: "Into", tlOld: "Latin (current)", tlNew: "New Latin (Ö, Ğ, Ş, Ç)", tlCyr: "Cyrillic",
  tlRun: "Convert the selected text", tlRunX: "Convert the selected cells", tlDoneX: "{n} cells converted.",
  tlNote: "Works offline and without an account. Replacing loses Word formatting (bold, italics) — Ctrl+Z undoes it.",
  fxHint: "What should the formula do? For example: “Sum of the amounts in column B”.",
  fxRun: "Write the formula", fxWrite: "Write into the cell",
  emptySel: "Select some text or cells in the document first.",
  tooLong: "The selected text is too long. Select a smaller part.",
  noCells: "The selected cells have no text.",
  errNet: "Can't reach the server. Check your connection and try again.",
  errGeneric: "Something went wrong. Please try again.",
  errOffice: "Office couldn't read the selection: {m}",
  quotaMore: "For more AI units, get a monthly subscription: qalamly in Word or Excel on the web → Account → Subscriptions.",
  devTitle: "Device limit", devText: "This subscription works on one device. To go on, remove the old device:",
  devRemove: "Remove and sign in", devLast: "Last used: {d}", devSwaps: "Changes in 30 days: {u}/{m}",
  removed: "Your account was opened on another device, so you were signed out here.",
  you: "You", ai: "qalamly",
};

const DICTS: Record<Lang, Dict> = { uz: UZ, ru: RU, en: EN };
const LANG_NAMES: Record<Lang, Record<string, string>> = {
  uz: { uz: "Özbek", ru: "Rus", en: "Ingliz", tr: "Turk", de: "Nemis", it: "Italyan", fr: "Fransuz" },
  ru: { uz: "Узбекский", ru: "Русский", en: "Английский", tr: "Турецкий", de: "Немецкий", it: "Итальянский", fr: "Французский" },
  en: { uz: "Uzbek", ru: "Russian", en: "English", tr: "Turkish", de: "German", it: "Italian", fr: "French" },
};
const TR_LANGS = ["uz", "ru", "en", "tr", "de", "it", "fr"];

let lang: Lang = "uz";
function t(key: string, vars?: Record<string, string | number>): string {
  let s = DICTS[lang][key] || EN[key] || key;
  if (vars) for (const k in vars) s = s.split("{" + k + "}").join(String(vars[k]));
  return s;
}

function pickLang(office?: string): Lang {
  try {
    const saved = localStorage.getItem("officeai.locale");
    if (saved === "uz" || saved === "ru" || saved === "en") return saved;
  } catch (e) {
    // storage blocked
  }
  const tags = [office || "", navigator.language || "", (navigator as unknown as { userLanguage?: string }).userLanguage || ""];
  for (let i = 0; i < tags.length; i++) {
    const base = (tags[i] || "").toLowerCase().split(/[-_]/)[0];
    if (base === "uz" || base === "ru") return base;
  }
  // Many in Uzbekistan run Office in English. IE11 has no time zone name, but Uzbekistan is UTC+5
  // all year (no summer time), which is what the main app goes by too (Asia/Tashkent → Uzbek).
  return new Date().getTimezoneOffset() === -300 ? "uz" : "en";
}

// ── environment ───────────────────────────────────────────────────────────
type App = "word" | "excel";
let app: App = "word";
let platform = "PC";
let officeVersion = "";

function randomId(): string {
  const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
  const w = window as unknown as { crypto?: Crypto; msCrypto?: Crypto };
  const c = w.crypto || w.msCrypto;
  let out = "";
  if (c && c.getRandomValues) {
    const bytes = new Uint8Array(22);
    c.getRandomValues(bytes);
    for (let i = 0; i < bytes.length; i++) out += chars.charAt((bytes[i] || 0) % 64);
  } else {
    for (let i = 0; i < 22; i++) out += chars.charAt(Math.floor(Math.random() * 64));
  }
  return out;
}

/** The same device id the main app keeps (X-Qalam-Device), so the device limit counts this PC once. */
function deviceId(): string {
  try {
    const saved = localStorage.getItem("qalam.device");
    if (saved && /^[A-Za-z0-9_-]{16,64}$/.test(saved)) return saved;
    const id = randomId();
    localStorage.setItem("qalam.device", id);
    return id;
  } catch (e) {
    return randomId();
  }
}
const DEVICE = deviceId();

function clientHeader(): string {
  const parts = ["platform=" + platform, "lite=1"];
  if (officeVersion) parts.push("version=" + officeVersion);
  if (navigator.language) parts.push("lang=" + navigator.language);
  return parts.join("; ").replace(/[^\x20-\x7e]/g, "");
}

// ── server ────────────────────────────────────────────────────────────────
interface ApiErr { status: number; code?: string; message?: string; data?: Record<string, unknown> }
type Done<T> = (err: ApiErr | null, body?: T) => void;

let token: string | null = null;

function send<T>(method: string, path: string, body: unknown, withCredentials: boolean, done: Done<T>) {
  const xhr = new XMLHttpRequest();
  xhr.open(method, __API_BASE__ + "/" + path, true);
  xhr.timeout = 120000;
  xhr.withCredentials = withCredentials;
  xhr.setRequestHeader("Accept", "application/json");
  if (body !== undefined) xhr.setRequestHeader("Content-Type", "application/json");
  xhr.setRequestHeader("X-Qalam-App", app);
  xhr.setRequestHeader("X-Qalam-Client", clientHeader());
  xhr.setRequestHeader("X-Qalam-Device", DEVICE);
  xhr.setRequestHeader("X-Lang", lang);
  if (token && !withCredentials) xhr.setRequestHeader("Authorization", "Bearer " + token);
  let finished = false;
  const finish = (err: ApiErr | null, res?: T) => {
    if (finished) return;
    finished = true;
    done(err, res);
  };
  xhr.onreadystatechange = () => {
    if (xhr.readyState !== 4) return;
    if (xhr.status === 0) return finish({ status: 0 });
    let parsed: unknown = null;
    try {
      parsed = xhr.responseText ? JSON.parse(xhr.responseText) : null;
    } catch (e) {
      parsed = null;
    }
    if (xhr.status >= 200 && xhr.status < 300) return finish(null, parsed as T);
    const e = (parsed as { error?: { code?: string; message?: string; data?: Record<string, unknown> } } | null);
    finish({ status: xhr.status, code: e && e.error ? e.error.code : undefined, message: e && e.error ? e.error.message : undefined, data: e && e.error ? e.error.data : undefined });
  };
  xhr.ontimeout = () => finish({ status: 0 });
  xhr.onerror = () => finish({ status: 0 });
  xhr.send(body !== undefined ? JSON.stringify(body) : null);
}

interface User { id: string; name: string | null; email: string | null; phone: string | null; isGuest?: boolean }
interface Session { accessToken: string; user: User }

let user: User | null = null;
let refreshing: Array<(ok: boolean) => void> | null = null;

/** One refresh at a time: the server rotates the refresh token and treats a reused one as theft. */
function refresh(done: (ok: boolean) => void) {
  if (refreshing) {
    refreshing.push(done);
    return;
  }
  refreshing = [done];
  send<Session>("POST", "auth/refresh", undefined, true, (err, res) => {
    const ok = !err && !!res && typeof res.accessToken === "string" && !!res.user && !res.user.isGuest;
    if (ok && res) {
      token = res.accessToken;
      user = res.user;
    } else {
      token = null;
      if (err && err.code === "DEVICE_REMOVED") {
        user = null;
        notice = t("removed");
      }
      if (err && err.code === "DEVICE_LIMIT") showDeviceLimit(err, "refresh");
    }
    const waiting = refreshing || [];
    refreshing = null;
    for (let i = 0; i < waiting.length; i++) (waiting[i] as (ok: boolean) => void)(ok);
  });
}

/** An authenticated call; a 401 refreshes the session once and tries again. */
function api<T>(method: string, path: string, body: unknown, done: Done<T>) {
  send<T>(method, path, body, false, (err, res) => {
    if (!err || err.status !== 401) return done(err, res);
    refresh((ok) => {
      if (!ok) {
        user = null;
        render();
        return done(err);
      }
      send<T>(method, path, body, false, done);
    });
  });
}

function sessionCall(path: string, body: unknown, done: (err: ApiErr | null) => void) {
  send<Session>("POST", path, body, true, (err, res) => {
    if (err) {
      if (err.code === "DEVICE_LIMIT") showDeviceLimit(err, "signin");
      return done(err);
    }
    if (!res || typeof res.accessToken !== "string" || !res.user) return done({ status: 500 });
    token = res.accessToken;
    user = res.user;
    notice = "";
    loadUnits();
    done(null);
  });
}

function errorText(err: ApiErr): string {
  if (err.status === 0) return t("errNet");
  let s = err.message || t("errGeneric");
  if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED") s += " " + t("quotaMore");
  return s;
}

let units: number | null = null;
function loadUnits() {
  if (!user) return;
  api<{ usage?: { products?: Record<string, { available?: number }> } }>("GET", "me/subscription", undefined, (err, res) => {
    const p = !err && res && res.usage && res.usage.products ? res.usage.products[app] : null;
    units = p && typeof p.available === "number" ? p.available : null;
    const el = document.getElementById("ql-units");
    if (el) el.innerHTML = units === null ? "" : esc(t("units", { n: units }));
  });
}

// ── Office (Common API only) ──────────────────────────────────────────────
type Cells = Array<Array<string | number | boolean | null>>;

function readText(done: (err: string | null, text?: string) => void) {
  Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (r) => {
    if (r.status !== Office.AsyncResultStatus.Succeeded) return done(r.error ? r.error.message : "?");
    done(null, String(r.value || ""));
  });
}

function readCells(done: (err: string | null, cells?: Cells) => void) {
  Office.context.document.getSelectedDataAsync(Office.CoercionType.Matrix, (r) => {
    if (r.status !== Office.AsyncResultStatus.Succeeded) return done(r.error ? r.error.message : "?");
    done(null, (r.value as Cells) || []);
  });
}

function writeText(text: string, done: (err: string | null) => void) {
  Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, (r) => {
    done(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error ? r.error.message : "?"));
  });
}

function writeCells(cells: Cells, done: (err: string | null) => void) {
  Office.context.document.setSelectedDataAsync(cells, { coercionType: Office.CoercionType.Matrix }, (r) => {
    done(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error ? r.error.message : "?"));
  });
}

/** A text cell worth changing: not a number, date or empty. */
function isTextCell(v: unknown): v is string {
  return typeof v === "string" && /\S/.test(v) && !/^[\s\d.,:%/+\-()]*$/.test(v);
}

// ── tiny DOM helpers ──────────────────────────────────────────────────────
function esc(s: string): string {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function $(id: string): HTMLElement {
  return document.getElementById(id) as HTMLElement;
}
function val(id: string): string {
  return ($(id) as HTMLInputElement).value;
}
function on(id: string, ev: string, fn: (e: Event) => void) {
  const el = document.getElementById(id);
  if (el) el.addEventListener(ev, fn);
}
function copyText(s: string): boolean {
  const w = window as unknown as { clipboardData?: { setData: (k: string, v: string) => boolean } };
  if (w.clipboardData) {
    try {
      return w.clipboardData.setData("Text", s);
    } catch (e) {
      // fall through
    }
  }
  const ta = document.createElement("textarea");
  ta.value = s;
  document.body.appendChild(ta);
  ta.select();
  let ok = false;
  try {
    ok = document.execCommand("copy");
  } catch (e) {
    ok = false;
  }
  document.body.removeChild(ta);
  return ok;
}
function status(id: string, text: string, kind?: "err" | "ok") {
  const el = document.getElementById(id);
  if (!el) return;
  el.className = "ql-status" + (kind ? " " + kind : "");
  el.innerHTML = esc(text);
}

// ── state and rendering ───────────────────────────────────────────────────
type Tab = "chat" | "tr" | "tl" | "fx";
let tab: Tab = "chat";
let accountOpen = false;
let authMode: "login" | "signup" = "login";
let notice = "";
interface Msg { role: "user" | "assistant"; text: string }
let chat: Msg[] = [];
let busy = false;
let lastResult = ""; // translate / translit output in Word
let fxResult: { formula: string; explanation: string } | null = null;

const CSS = [
  "body{margin:0;font-family:'Segoe UI',Tahoma,Arial,sans-serif;font-size:13px;color:#1f2328;background:#fbfbf7}",
  ".ql{padding:12px 12px 24px}",
  ".ql-top{overflow:hidden;margin-bottom:8px;padding-right:22px}",
  ".ql-logo{float:left;font-size:20px;font-weight:700;color:#0b0b0d}",
  ".ql-logo i{font-family:Georgia,serif;font-weight:400}",
  ".ql-badge{display:inline-block;margin-left:8px;padding:2px 8px;border-radius:10px;background:#0b0b0d;color:#c6f432;font-size:11px;font-weight:600;vertical-align:middle}",
  ".ql-acc{float:right;margin-top:3px;color:#0b0b0d;text-decoration:underline;cursor:pointer;background:none;border:0;font:inherit;padding:0}",
  ".ql-note{margin:0 0 10px;padding:8px 10px;border-radius:8px;background:#f4fcdb;font-size:12px;line-height:1.45}",
  ".ql-note a{color:#0b0b0d}",
  ".ql-units{font-size:12px;color:#4a505a;margin:-4px 0 8px}",
  ".ql-tabs{overflow:hidden;border-bottom:1px solid #e3e3dc;margin-bottom:12px}",
  ".ql-tabs button{float:left;background:none;border:0;border-bottom:3px solid transparent;padding:7px 9px;font:inherit;font-weight:600;color:#4a505a;cursor:pointer}",
  ".ql-tabs button.on{color:#0b0b0d;border-bottom-color:#c6f432}",
  "label{display:block;margin:10px 0 4px;font-weight:600;font-size:12px}",
  "input[type=text],input[type=password],textarea,select{box-sizing:border-box;width:100%;padding:7px 9px;border:1px solid #cfd2cc;border-radius:6px;font:inherit;background:#fff}",
  "textarea{min-height:70px;resize:vertical}",
  ".ql-btn{display:inline-block;margin:10px 6px 0 0;padding:8px 14px;border:0;border-radius:8px;background:#0b0b0d;color:#fff;font:inherit;font-weight:600;cursor:pointer}",
  ".ql-btn.sec{background:#fff;color:#0b0b0d;border:1px solid #cfd2cc}",
  ".ql-btn.wide{display:block;width:100%;margin-right:0}",
  ".ql-btn[disabled]{opacity:.5;cursor:default}",
  ".ql-check{margin:8px 0 0;font-weight:400}",
  ".ql-check input{vertical-align:middle;margin-right:6px}",
  ".ql-status{margin-top:10px;font-size:12px;line-height:1.45;color:#4a505a}",
  ".ql-status.err{color:#b42318}",
  ".ql-status.ok{color:#1d6b42}",
  ".ql-msg{margin:0 0 10px;padding:8px 10px;border-radius:10px;white-space:pre-wrap;word-wrap:break-word;line-height:1.45}",
  ".ql-msg.user{background:#eef0ea}",
  ".ql-msg.assistant{background:#fff;border:1px solid #e3e3dc}",
  ".ql-msg b{display:block;font-size:11px;color:#4a505a;margin-bottom:3px}",
  ".ql-msg .ql-btn{margin-top:8px;padding:5px 10px;font-size:12px}",
  ".ql-out{margin-top:10px;padding:8px 10px;border-radius:8px;background:#fff;border:1px solid #e3e3dc;white-space:pre-wrap;word-wrap:break-word;max-height:260px;overflow:auto}",
  ".ql-code{font-family:Consolas,monospace;font-size:13px}",
  ".ql-switch{margin-top:12px;font-size:12px}",
  ".ql-switch a{color:#0b0b0d;cursor:pointer;text-decoration:underline}",
  ".ql-sep{margin:14px 0 4px;text-align:center;color:#888;font-size:12px}",
  ".ql-dev{margin:8px 0;padding:8px 10px;border:1px solid #e3e3dc;border-radius:8px;background:#fff}",
  ".ql-dev input{margin-right:6px;vertical-align:middle}",
  ".ql-small{font-size:11px;color:#4a505a}",
  ".ql-langs{margin-top:22px;padding-top:10px;border-top:1px solid #e3e3dc;font-size:12px;color:#4a505a}",
  ".ql-langs a{margin-right:10px;color:#4a505a;cursor:pointer;text-decoration:underline}",
  ".ql-langs a.on{color:#0b0b0d;font-weight:700;text-decoration:none}",
].join("\n");

function header(): string {
  const acc = user
    ? esc(user.name || user.email || user.phone || t("account"))
    : esc(t("login"));
  return '<div class="ql-top"><span class="ql-logo"><i>qalam</i>ly<span class="ql-badge">' + esc(t("lite")) + "</span></span>" +
    '<button class="ql-acc" id="ql-acc" type="button">' + acc + "</button></div>" +
    '<p class="ql-note">' + esc(t("liteNote")) + ' <a href="https://qalamly.uz/support.html" target="_blank">' + esc(t("more")) + "</a></p>" +
    (notice ? '<p class="ql-status err">' + esc(notice) + "</p>" : "") +
    (user ? '<div class="ql-units" id="ql-units">' + (units === null ? "" : esc(t("units", { n: units }))) + "</div>" : "");
}

function tabs(): string {
  const list: Array<[Tab, string]> = [["chat", "tabChat"], ["tr", "tabTr"], ["tl", "tabTl"]];
  if (app === "excel") list.push(["fx", "tabFx"]);
  let h = '<div class="ql-tabs">';
  for (let i = 0; i < list.length; i++) {
    const item = list[i] as [Tab, string];
    h += '<button type="button" data-tab="' + item[0] + '"' + (tab === item[0] ? ' class="on"' : "") + ">" + esc(t(item[1])) + "</button>";
  }
  return h + "</div>";
}

function needLogin(): string {
  return '<p class="ql-note">' + esc(t("needLogin")) + '</p><button class="ql-btn" id="ql-go-login" type="button">' + esc(t("login")) + "</button>";
}

function viewChat(): string {
  if (!user) return needLogin();
  let h = "";
  for (let i = 0; i < chat.length; i++) {
    const m = chat[i] as Msg;
    h += '<div class="ql-msg ' + m.role + '"><b>' + esc(m.role === "user" ? t("you") : t("ai")) + "</b>" + esc(m.text);
    if (m.role === "assistant") {
      h += '<br><button class="ql-btn sec" type="button" data-insert="' + i + '">' + esc(t(app === "excel" ? "insertX" : "insert")) + "</button>" +
        '<button class="ql-btn sec" type="button" data-copy="' + i + '">' + esc(t("copy")) + "</button>";
    }
    h += "</div>";
  }
  h += '<textarea id="ql-q" placeholder="' + esc(t("chatHint")) + '"></textarea>' +
    '<label class="ql-check"><input type="checkbox" id="ql-sel" checked>' + esc(t(app === "excel" ? "withSelX" : "withSel")) + "</label>" +
    '<button class="ql-btn" id="ql-send" type="button">' + esc(t("send")) + "</button>" +
    (chat.length ? '<button class="ql-btn sec" id="ql-new" type="button">' + esc(t("newChat")) + "</button>" : "") +
    '<div class="ql-status" id="ql-st"></div>';
  return h;
}

function langOptions(selected: string): string {
  let h = "";
  for (let i = 0; i < TR_LANGS.length; i++) {
    const c = TR_LANGS[i] as string;
    h += '<option value="' + c + '"' + (c === selected ? " selected" : "") + ">" + esc(LANG_NAMES[lang][c] || c) + "</option>";
  }
  return h;
}

let trTarget = "ru";
function viewTr(): string {
  if (!user) return needLogin();
  return "<label>" + esc(t("trTo")) + '</label><select id="ql-trto">' + langOptions(trTarget) + "</select>" +
    '<button class="ql-btn wide" id="ql-tr" type="button">' + esc(t(app === "excel" ? "trRunX" : "trRun")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div><div id="ql-res"></div>';
}

let tlTarget: Script = "new";
function viewTl(): string {
  const opt = (v: Script, k: string) => '<option value="' + v + '"' + (tlTarget === v ? " selected" : "") + ">" + esc(t(k)) + "</option>";
  return "<label>" + esc(t("tlTo")) + '</label><select id="ql-tlto">' + opt("old", "tlOld") + opt("new", "tlNew") + opt("cyr", "tlCyr") + "</select>" +
    '<button class="ql-btn wide" id="ql-tl" type="button">' + esc(t(app === "excel" ? "tlRunX" : "tlRun")) + "</button>" +
    '<p class="ql-status">' + esc(t("tlNote")) + '</p><div class="ql-status" id="ql-st"></div><div id="ql-res"></div>';
}

function viewFx(): string {
  if (!user) return needLogin();
  let h = '<textarea id="ql-fxq" placeholder="' + esc(t("fxHint")) + '"></textarea>' +
    '<button class="ql-btn" id="ql-fx" type="button">' + esc(t("fxRun")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div>';
  if (fxResult) {
    h += '<div class="ql-out ql-code">' + esc(fxResult.formula) + "</div>" +
      (fxResult.explanation ? '<p class="ql-status">' + esc(fxResult.explanation) + "</p>" : "") +
      '<button class="ql-btn" id="ql-fxw" type="button">' + esc(t("fxWrite")) + "</button>" +
      '<button class="ql-btn sec" id="ql-fxc" type="button">' + esc(t("copy")) + "</button>";
  }
  return h;
}

let tg: { id: string; botUrl: string; phone: string; timer: number | null; expired: boolean; verified: boolean } | null = null;

function viewAccount(): string {
  if (user) {
    return "<p><b>" + esc(user.name || "") + "</b><br>" + esc(user.email || user.phone || "") + "</p>" +
      '<button class="ql-btn sec" id="ql-logout" type="button">' + esc(t("logout")) + "</button>" +
      '<button class="ql-btn sec" id="ql-back" type="button">←</button>';
  }
  if (tg) {
    let h = "<p>" + esc(t("tgWait")) + "</p>" +
      '<a class="ql-btn" href="' + esc(tg.botUrl) + '" target="_blank">' + esc(t("tgOpen")) + "</a>" +
      "<label>" + esc(t("tgCode")) + '</label><input type="text" id="ql-tgcode" maxlength="6">' +
      '<button class="ql-btn wide" id="ql-tgv" type="button">' + esc(t("tgVerify")) + "</button>";
    if (tg.expired) h += '<p class="ql-status err">' + esc(t("tgExpired")) + "</p>";
    return h + '<div class="ql-status" id="ql-st"></div><p class="ql-switch"><a id="ql-tgback">←</a></p>';
  }
  const signup = authMode === "signup";
  return "<h3>" + esc(t(signup ? "signup" : "login")) + "</h3>" +
    "<label>" + esc(t("loginField")) + '</label><input type="text" id="ql-login" autocomplete="username">' +
    "<label>" + esc(t("password")) + '</label><input type="password" id="ql-pass" autocomplete="' + (signup ? "new-password" : "current-password") + '">' +
    (signup ? "<label>" + esc(t("name")) + '</label><input type="text" id="ql-name">' : "") +
    '<button class="ql-btn wide" id="ql-auth" type="button">' + esc(t(signup ? "submitSignup" : "submitLogin")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div>' +
    '<div class="ql-sep">' + esc(t("orTelegram")) + "</div>" +
    "<label>" + esc(t("phone")) + '</label><input type="text" id="ql-phone" placeholder="+998 90 123 45 67">' +
    '<button class="ql-btn sec wide" id="ql-tg" type="button">' + esc(t("viaTelegram")) + "</button>" +
    '<p class="ql-switch"><a id="ql-mode">' + esc(t(signup ? "login" : "signup")) + "</a></p>";
}

let deviceLimit: { ticket: string; devices: Array<{ id: string; app: string | null; platform: string | null; os: string | null; browser: string | null; lastUsedAt: string }>; remove: number; swaps?: { used: number; max: number }; message?: string } | null = null;

function showDeviceLimit(err: ApiErr, _kind: "signin" | "refresh") {
  const d = err.data as { ticket?: string; devices?: unknown[]; remove?: number; swaps?: { used: number; max: number } } | undefined;
  if (!d || typeof d.ticket !== "string" || !d.devices) return;
  deviceLimit = { ticket: d.ticket, devices: d.devices as never, remove: Math.max(1, Number(d.remove) || 1), swaps: d.swaps, message: err.message };
  accountOpen = true;
  render();
}

function viewDevices(): string {
  if (!deviceLimit) return "";
  let h = "<h3>" + esc(t("devTitle")) + "</h3><p>" + esc(deviceLimit.message || t("devText")) + "</p>";
  for (let i = 0; i < deviceLimit.devices.length; i++) {
    const d = deviceLimit.devices[i] as (typeof deviceLimit.devices)[number];
    const what = [d.app === "excel" ? "Excel" : d.app === "word" ? "Word" : "", d.platform || "", d.os || "", d.browser || ""].join(" ").replace(/\s+/g, " ");
    h += '<label class="ql-dev"><input type="checkbox" name="ql-dev" value="' + esc(d.id) + '"' + (i < deviceLimit.remove ? " checked" : "") + ">" + esc(what) +
      '<br><span class="ql-small">' + esc(t("devLast", { d: (d.lastUsedAt || "").slice(0, 10) })) + "</span></label>";
  }
  if (deviceLimit.swaps && deviceLimit.swaps.max) h += '<p class="ql-small">' + esc(t("devSwaps", { u: deviceLimit.swaps.used, m: deviceLimit.swaps.max })) + "</p>";
  return h + '<button class="ql-btn wide" id="ql-claim" type="button">' + esc(t("devRemove")) + '</button><div class="ql-status" id="ql-st"></div>';
}

function langs(): string {
  const list: Lang[] = ["uz", "ru", "en"];
  let h = '<div class="ql-langs">';
  for (let i = 0; i < list.length; i++) {
    const l = list[i] as Lang;
    h += '<a data-lang="' + l + '"' + (l === lang ? ' class="on"' : "") + ">" + l.toUpperCase() + "</a>";
  }
  return h + "</div>";
}

function render() {
  const root = document.getElementById("root");
  if (!root) return;
  let body: string;
  if (deviceLimit) body = viewDevices();
  else if (accountOpen) body = viewAccount();
  else body = tabs() + (tab === "chat" ? viewChat() : tab === "tr" ? viewTr() : tab === "tl" ? viewTl() : viewFx());
  root.innerHTML = '<div class="ql">' + header() + body + langs() + "</div>";
  bind();
}

// ── actions ───────────────────────────────────────────────────────────────
function setBusy(b: boolean) {
  busy = b;
  const btns = document.querySelectorAll(".ql-btn");
  for (let i = 0; i < btns.length; i++) (btns[i] as HTMLButtonElement).disabled = b;
}

function sendChat() {
  if (busy) return;
  const q = val("ql-q").replace(/^\s+|\s+$/g, "");
  if (!q) return;
  const withSel = ($("ql-sel") as HTMLInputElement).checked;
  const go = (selection: string) => {
    chat.push({ role: "user", text: q });
    render();
    setBusy(true);
    status("ql-st", t("thinking"));
    const messages = chat.slice(-20);
    // The server wants the conversation to start with a user message.
    while (messages.length && (messages[0] as Msg).role !== "user") messages.shift();
    const body: { messages: Msg[]; selection?: string } = { messages };
    if (selection) body.selection = selection.slice(0, 20000);
    api<{ message?: { text?: string } }>("POST", "ai/chat", body, (err, res) => {
      setBusy(false);
      if (err || !res || !res.message) {
        chat.pop();
        render();
        ($("ql-q") as HTMLTextAreaElement).value = q;
        return status("ql-st", err ? errorText(err) : t("errGeneric"), "err");
      }
      chat.push({ role: "assistant", text: String(res.message.text || "") });
      render();
      loadUnits();
    });
  };
  if (!withSel) return go("");
  readText((err, text) => go(err ? "" : (text || "")));
}

function insertAnswer(i: number) {
  const m = chat[i];
  if (!m) return;
  writeText(m.text, (err) => status("ql-st", err ? t("errOffice", { m: err }) : t(app === "excel" ? "insertedX" : "inserted"), err ? "err" : "ok"));
}

function showResult(text: string, kind: "tr" | "tl") {
  lastResult = text;
  const res = $("ql-res");
  res.innerHTML = '<div class="ql-out">' + esc(text) + "</div>" +
    '<button class="ql-btn" id="ql-rep" type="button">' + esc(t("replace")) + "</button>" +
    '<button class="ql-btn sec" id="ql-cp" type="button">' + esc(t("copy")) + "</button>";
  on("ql-rep", "click", () => writeText(lastResult, (err) => status("ql-st", err ? t("errOffice", { m: err }) : t("inserted"), err ? "err" : "ok")));
  on("ql-cp", "click", () => status("ql-st", copyText(lastResult) ? t("copied") : t("errGeneric"), "ok"));
  void kind;
}

function runTranslate() {
  if (busy) return;
  trTarget = val("ql-trto");
  status("ql-st", "");
  $("ql-res").innerHTML = "";
  if (app === "excel") {
    readCells((err, cells) => {
      if (err || !cells) return status("ql-st", t("errOffice", { m: err || "?" }), "err");
      const where: Array<[number, number]> = [];
      const texts: string[] = [];
      for (let r = 0; r < cells.length; r++) {
        const row = cells[r] || [];
        for (let c = 0; c < row.length; c++) {
          if (isTextCell(row[c])) {
            where.push([r, c]);
            texts.push(String(row[c]));
          }
        }
      }
      if (!texts.length) return status("ql-st", t("noCells"), "err");
      let total = 0;
      for (let i = 0; i < texts.length; i++) total += (texts[i] || "").length;
      if (texts.length > 100 || total > 5000) return status("ql-st", t("tooLong"), "err");
      setBusy(true);
      status("ql-st", t("thinking"));
      api<{ translations?: string[] }>("POST", "translate", { texts, source: "auto", target: trTarget }, (e, res) => {
        setBusy(false);
        if (e || !res || !res.translations) return status("ql-st", e ? errorText(e) : t("errGeneric"), "err");
        for (let i = 0; i < where.length; i++) {
          const at = where[i] as [number, number];
          (cells[at[0]] as Cells[number])[at[1]] = res.translations[i] ?? "";
        }
        writeCells(cells, (we) => status("ql-st", we ? t("errOffice", { m: we }) : t("trDoneX", { n: where.length }), we ? "err" : "ok"));
        loadUnits();
      });
    });
    return;
  }
  readText((err, text) => {
    if (err) return status("ql-st", t("errOffice", { m: err }), "err");
    if (!text || !/\S/.test(text)) return status("ql-st", t("emptySel"), "err");
    if (text.length > 5000) return status("ql-st", t("tooLong"), "err");
    setBusy(true);
    status("ql-st", t("thinking"));
    api<{ translations?: string[] }>("POST", "translate", { texts: [text], source: "auto", target: trTarget }, (e, res) => {
      setBusy(false);
      if (e || !res || !res.translations) return status("ql-st", e ? errorText(e) : t("errGeneric"), "err");
      status("ql-st", "");
      showResult(res.translations[0] || "", "tr");
      loadUnits();
    });
  });
}

function toScript(text: string, to: Script): string {
  const from = detectScript(text);
  return convert(text, from, to);
}

function runTranslit() {
  tlTarget = val("ql-tlto") as Script;
  status("ql-st", "");
  $("ql-res").innerHTML = "";
  if (app === "excel") {
    readCells((err, cells) => {
      if (err || !cells) return status("ql-st", t("errOffice", { m: err || "?" }), "err");
      let n = 0;
      for (let r = 0; r < cells.length; r++) {
        const row = cells[r] || [];
        for (let c = 0; c < row.length; c++) {
          const v = row[c];
          if (isTextCell(v)) {
            const out = toScript(v, tlTarget);
            if (out !== v) {
              row[c] = out;
              n++;
            }
          }
        }
      }
      if (!n) return status("ql-st", t("noCells"), "err");
      writeCells(cells, (we) => status("ql-st", we ? t("errOffice", { m: we }) : t("tlDoneX", { n }), we ? "err" : "ok"));
    });
    return;
  }
  readText((err, text) => {
    if (err) return status("ql-st", t("errOffice", { m: err }), "err");
    if (!text || !/\S/.test(text)) return status("ql-st", t("emptySel"), "err");
    showResult(toScript(text, tlTarget), "tl");
  });
}

function runFormula() {
  if (busy) return;
  const q = val("ql-fxq").replace(/^\s+|\s+$/g, "");
  if (!q) return;
  setBusy(true);
  status("ql-st", t("thinking"));
  // Context for the formula: the selected cells, as tab-separated text.
  readText((_e, context) => {
    const body: { mode: string; request: string; lang: Lang; context?: string } = { mode: "write", request: q, lang };
    if (context && /\S/.test(context)) body.context = context.slice(0, 30000);
    api<{ formula?: string; explanation?: string }>("POST", "ai/formula", body, (err, res) => {
      setBusy(false);
      if (err || !res || !res.formula) return status("ql-st", err ? errorText(err) : t("errGeneric"), "err");
      fxResult = { formula: res.formula, explanation: res.explanation || "" };
      render();
      ($("ql-fxq") as HTMLTextAreaElement).value = q;
      loadUnits();
    });
  });
}

function submitAuth() {
  if (busy) return;
  const login = val("ql-login").replace(/^\s+|\s+$/g, "");
  const password = val("ql-pass");
  if (!login || !password) return;
  const body: Record<string, string> = { login, password };
  if (authMode === "signup") {
    const name = val("ql-name").replace(/^\s+|\s+$/g, "");
    if (name) body.name = name;
  }
  setBusy(true);
  sessionCall(authMode === "signup" ? "auth/register" : "auth/login", body, (err) => {
    setBusy(false);
    if (err) {
      if (err.code !== "DEVICE_LIMIT") status("ql-st", errorText(err), "err");
      return;
    }
    accountOpen = false;
    render();
  });
}

function phoneDigits(s: string): string {
  let d = s.replace(/\D/g, "");
  if (d.indexOf("998") === 0 && d.length === 12) d = d.slice(3);
  return d;
}

function startTelegram() {
  if (busy) return;
  const d = phoneDigits(val("ql-phone"));
  if (d.length !== 9) return status("ql-st", t("phone") + ": +998 XX XXX XX XX", "err");
  setBusy(true);
  send<{ id: string; botUrl: string; phone: string }>("POST", "auth/telegram/start", { phone: "+998" + d, mode: authMode }, true, (err, res) => {
    setBusy(false);
    if (err || !res || !/^https:\/\/t\.me\//.test(res.botUrl)) return status("ql-st", err ? errorText(err) : t("errGeneric"), "err");
    tg = { id: res.id, botUrl: res.botUrl, phone: res.phone, timer: null, expired: false, verified: false };
    render();
    pollTelegram();
  });
}

function pollTelegram() {
  if (!tg || tg.expired) return;
  const id = tg.id;
  tg.timer = window.setTimeout(() => {
    if (!tg || tg.id !== id) return;
    send<{ status: string; code?: string }>("GET", "auth/telegram/" + encodeURIComponent(id), undefined, true, (err, res) => {
      if (!tg || tg.id !== id) return;
      if (!err && res && res.status === "expired") {
        tg.expired = true;
        render();
        return;
      }
      if (!err && res && res.status === "verified" && res.code && !tg.verified) {
        tg.verified = true;
        const input = document.getElementById("ql-tgcode") as HTMLInputElement | null;
        if (input) input.value = res.code;
        verifyTelegram(res.code);
        return;
      }
      pollTelegram();
    });
  }, 2000);
}

function verifyTelegram(code?: string) {
  if (!tg) return;
  const c = phoneDigits(code || val("ql-tgcode"));
  if (c.length !== 6) return;
  setBusy(true);
  sessionCall("auth/telegram/" + encodeURIComponent(tg.id) + "/verify", { code: c, mode: authMode }, (err) => {
    setBusy(false);
    if (err) {
      if (err.code !== "DEVICE_LIMIT") status("ql-st", errorText(err), "err");
      return;
    }
    stopTelegram();
    accountOpen = false;
    render();
  });
}

function stopTelegram() {
  if (tg && tg.timer) window.clearTimeout(tg.timer);
  tg = null;
}

function claimDevices() {
  if (!deviceLimit || busy) return;
  const boxes = document.getElementsByName("ql-dev");
  const remove: string[] = [];
  for (let i = 0; i < boxes.length; i++) if ((boxes[i] as HTMLInputElement).checked) remove.push((boxes[i] as HTMLInputElement).value);
  if (remove.length < deviceLimit.remove) return;
  setBusy(true);
  const ticket = deviceLimit.ticket;
  sessionCall("auth/devices/claim", { ticket, remove }, (err) => {
    setBusy(false);
    if (err) return status("ql-st", errorText(err), "err");
    deviceLimit = null;
    stopTelegram();
    accountOpen = false;
    render();
  });
}

function logout() {
  send("POST", "auth/logout", undefined, true, () => undefined);
  token = null;
  user = null;
  units = null;
  chat = [];
  accountOpen = false;
  render();
}

function bind() {
  on("ql-acc", "click", () => {
    accountOpen = !accountOpen;
    render();
  });
  const tabBtns = document.querySelectorAll("[data-tab]");
  for (let i = 0; i < tabBtns.length; i++) {
    (tabBtns[i] as Element).addEventListener("click", function (this: HTMLElement) {
      tab = this.getAttribute("data-tab") as Tab;
      render();
    });
  }
  on("ql-go-login", "click", () => {
    accountOpen = true;
    render();
  });
  on("ql-send", "click", sendChat);
  on("ql-new", "click", () => {
    chat = [];
    render();
  });
  const ins = document.querySelectorAll("[data-insert]");
  for (let i = 0; i < ins.length; i++) {
    (ins[i] as Element).addEventListener("click", function (this: HTMLElement) {
      insertAnswer(Number(this.getAttribute("data-insert")));
    });
  }
  const cps = document.querySelectorAll("[data-copy]");
  for (let i = 0; i < cps.length; i++) {
    (cps[i] as Element).addEventListener("click", function (this: HTMLElement) {
      const m = chat[Number(this.getAttribute("data-copy"))];
      if (m) status("ql-st", copyText(m.text) ? t("copied") : t("errGeneric"), "ok");
    });
  }
  on("ql-tr", "click", runTranslate);
  on("ql-tl", "click", runTranslit);
  on("ql-fx", "click", runFormula);
  on("ql-fxw", "click", () => {
    if (fxResult) writeText(fxResult.formula, (err) => status("ql-st", err ? t("errOffice", { m: err }) : t("insertedX"), err ? "err" : "ok"));
  });
  on("ql-fxc", "click", () => {
    if (fxResult) status("ql-st", copyText(fxResult.formula) ? t("copied") : t("errGeneric"), "ok");
  });
  on("ql-auth", "click", submitAuth);
  on("ql-pass", "keydown", (e) => {
    if ((e as KeyboardEvent).keyCode === 13) submitAuth();
  });
  on("ql-mode", "click", () => {
    authMode = authMode === "login" ? "signup" : "login";
    render();
  });
  on("ql-tg", "click", startTelegram);
  on("ql-tgv", "click", () => verifyTelegram());
  on("ql-tgback", "click", () => {
    stopTelegram();
    render();
  });
  on("ql-logout", "click", logout);
  on("ql-back", "click", () => {
    accountOpen = false;
    render();
  });
  on("ql-claim", "click", claimDevices);
  const ls = document.querySelectorAll("[data-lang]");
  for (let i = 0; i < ls.length; i++) {
    (ls[i] as Element).addEventListener("click", function (this: HTMLElement) {
      lang = this.getAttribute("data-lang") as Lang;
      try {
        localStorage.setItem("officeai.locale", lang); // the same choice the main app keeps
      } catch (e) {
        // storage blocked: this session only
      }
      render();
    });
  }
}

// ── start ─────────────────────────────────────────────────────────────────
function start(host: string | null) {
  const h = (host || "").toLowerCase();
  const w = window as unknown as { Excel?: unknown };
  app = h === "excel" || (!h && typeof w.Excel !== "undefined") ? "excel" : "word";
  try {
    const d = Office.context.diagnostics;
    if (d && d.version) officeVersion = d.version;
    if (d && d.platform) platform = String(d.platform);
  } catch (e) {
    // old clients have no diagnostics
  }
  let display = "";
  try {
    display = Office.context.displayLanguage || "";
  } catch (e) {
    display = "";
  }
  lang = pickLang(display);
  const style = document.createElement("style");
  style.type = "text/css";
  style.appendChild(document.createTextNode(CSS));
  (document.getElementsByTagName("head")[0] || document.documentElement).appendChild(style);
  render();
  refresh((ok) => {
    if (ok) loadUnits();
    render();
  });
  void __APP_VERSION__;
}

let started = false;
function startOnce(host: string | null) {
  if (started) return;
  started = true;
  start(host);
}

const O = (window as unknown as { Office?: typeof Office }).Office;
if (O && typeof O.onReady === "function") {
  O.onReady((info) => startOnce(info && info.host ? String(info.host) : null));
} else if (O) {
  O.initialize = () => startOnce(null);
} else {
  startOnce(null);
}
