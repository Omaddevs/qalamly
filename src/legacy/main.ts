// The pane for Office 2016 and 2019. They open add-ins in Internet Explorer 11, where the main app
// (React 19, Fluent UI 9) cannot run. taskpane.html loads this file instead when the engine is too
// old (see its inline check). It is the same app: the sections write the React views' markup and
// class names, drawn by the main app's own stylesheet made readable to IE11 (scripts/legacy-css.mjs),
// and use the main app's modules and Office services wherever they run here.
//
// Rules, so it still runs once compiled to ES5 (scripts/build-legacy.mjs checks them):
//   - only what ES5 has plus src/legacy/polyfills.ts (Promise, so async/await work; the common
//     Array/String/Object methods). No fetch, Symbol, iterating a Map or Set, matchAll, /u regexes;
//   - Office: Word and Excel API 1.1-1.3 (Office 2016+); newer sets only after checking them;
//   - CSS for this pane's own pieces: no custom properties, no grid, no gap.
// The server is the same as the main app's: same accounts, units, device limit and error codes.

// First: what IE11 lacks, before any other module runs.
import "./polyfills";
import { en as MAIN_EN } from "../i18n/locales/en";
import { ru as MAIN_RU } from "../i18n/locales/ru";
import { uz as MAIN_UZ } from "../i18n/locales/uz";
import type { AuthUser } from "../services/auth/authService";
import type { BackendFeatures } from "../services/api/health";
import { ACCOUNT_CSS, accountKey, accountView, bindAccount, bindGate, gateOpen, gateView, openAccountPage, openGate, resetAccount, showRemoved } from "./account";
import { BILLING_CSS, currentPlan, loadBilling, resetBilling, tickBilling } from "./billing";
import { bindDonate, DONATE_CSS, donateKey, donateView, openDonate, resetDonate } from "./donate";
import { bindNotices, noticesHtml, resetNotices, watchPayments } from "./notices";
import { bindPopover, closePopover, closePopoverOutside, POPOVER_CSS, popoverHtml, popoverOpen, togglePopover } from "./popovers";
import { bindSettings, SETTINGS_CSS, settingsView } from "./settings";
import { ICONS } from "./icons";
import type { ApiErr, Ctx, Done } from "./kit";
import { mdToText, mdToWordHtml } from "./md";
import { mdView } from "./mdview";
import { bindFormat, FORMAT_CSS, formatView } from "./format";
import { bindXFormat, resetXFormat, xformatView } from "./xformat";
import { bindXTemplates, resetXTemplates, xtemplatesView } from "./xtemplates";
import { bindHistory, historyView, newId, refreshHistory, resetHistory, saveChat } from "./history";
import { bindInbox, closeInbox, INBOX_CSS, inboxBadge, inboxView, openInbox, pollInbox, resetInbox } from "./inbox";
import { bindReview, resetReview, reviewView } from "./review";
import { bindXTranslate, resetXTranslate, xTranslateView } from "./xtranslate";
import { bindFormulas, formulasView, resetFormulas } from "./formulas";
import { bindTemplates, resetTemplates, templatesView } from "./templates";
import { bindWriter, resetWriter, writerView } from "./writer";
import { applyActions, cardHtml, CARD_CSS, readActions, readOutline, type Outline } from "./wordchat";
import { bindProblem, closeMenus, describe, problemHtml, UI_CSS, wrapText, type Problem } from "./ui";
import { resetGlossary } from "./glossary";
import { bindTranslate, resetTranslate, translateView } from "./translate";
import { bindTranslit, syncAutoConvert, translitView } from "./translit";
import { wrote } from "./autoconvert";
import { ACCEPT as FILE_ACCEPT, readFile } from "./files";
import { applyXlActions, readWorkbook, readXlActions, sheetsDeleted, undoXlActions, XL_CARD_CSS, xlCardHtml, type UndoStep, type Workbook } from "./xlchat";
import type { ExcelAction, ExcelActionResult } from "../services/office/excelActions";
import type { ActionResult, WordAction } from "../services/office/wordActions";
import { rememberSignedIn } from "../services/auth/firstVisit";
import { paneAtEnd, scrollPane, scrollPaneEnd } from "./scroll";

declare const __API_BASE__: string;
declare const __APP_VERSION__: string;
/** The stylesheet's content hash (scripts/build-legacy.mjs), so a changed one is fetched again. */
declare const __CSS_HASH__: string;

// ── text ──────────────────────────────────────────────────────────────────
type Lang = "uz" | "ru" | "en";
type Dict = Record<string, string>;

const UZ: Dict = {
  lite: "Yengil",
  more: "Batafsil",
  login: "Kiriş", signup: "Röyxatdan ötiş", logout: "Çiqiş", account: "Hisob",
  password: "Parol", name: "Ism (ixtiyoriy)",
  phone: "Telefon raqam", tgStart: "Davom etiş", tgOpen: "Telegram'da oçiş",
  units: "AI birlik qoldi: {n}",
  send: "Yuboriş", newChat: "Yangi suhbat", thinking: "Javob tayyorlanmoqda…",
  insert: "Hujjatga qöyiş", copy: "Nusxa oliş", copied: "Nusxa olindi",
  inserted: "Qöyildi. Word'da Ctrl+Z bilan qaytarasiz.", insertedX: "Yozildi.",
  errNet: "Server bilan aloqa yöq. Internetni tekşirib, qayta urinib köring.",
  errGeneric: "Xatolik yuz berdi. Qayta urinib köring.",
  quotaMore: "Köproq AI birlik uçun oylik obuna oling: brauzerdagi Word yoki Excel'da qalamly → Hisob → Obunalar.",
  removed: "Hisobingiz boşqa qurilmada oçildi, şu yerdan çiqarildingiz.",
  ai: "qalamly",
  needApi: "Bu bölim uçun Office 2016 yoki yangiroq kerak.",
  xDedupe: "{count} ta takroriy qator öçirildi.",
};

const RU: Dict = {
  lite: "Лайт",
  more: "Подробнее",
  login: "Вход", signup: "Регистрация", logout: "Выйти", account: "Аккаунт",
  password: "Пароль", name: "Имя (необязательно)",
  phone: "Номер телефона", tgStart: "Продолжить", tgOpen: "Открыть в Telegram",
  units: "Осталось AI-единиц: {n}",
  send: "Отправить", newChat: "Новый чат", thinking: "Готовим ответ…",
  insert: "Вставить в документ", insertX: "Вставить в ячейку", copy: "Копировать", copied: "Скопировано",
  inserted: "Вставлено. Отменить — Ctrl+Z в Word.", insertedX: "Записано.",
  errNet: "Нет связи с сервером. Проверьте интернет и попробуйте снова.",
  errGeneric: "Произошла ошибка. Попробуйте снова.",
  quotaMore: "Чтобы получить больше AI-единиц, оформите месячную подписку: qalamly в Word или Excel в браузере → Аккаунт → Подписки.",
  removed: "Аккаунт открыт на другом устройстве, здесь вы вышли из него.",
  ai: "qalamly",
  needApi: "Для этого раздела нужен Office 2016 или новее.",
  xDedupe: "Удалено повторяющихся строк: {count}.",
};

const EN: Dict = {
  lite: "Lite",
  more: "More",
  login: "Log in", signup: "Sign up", logout: "Log out", account: "Account",
  password: "Password", name: "Name (optional)",
  phone: "Phone number", tgStart: "Continue", tgOpen: "Open in Telegram",
  units: "AI units left: {n}",
  send: "Send", newChat: "New chat", thinking: "Writing the answer…",
  insert: "Insert into document", insertX: "Put in cell", copy: "Copy", copied: "Copied",
  inserted: "Inserted. Undo with Ctrl+Z in Word.", insertedX: "Written.",
  errNet: "Can't reach the server. Check your connection and try again.",
  errGeneric: "Something went wrong. Please try again.",
  quotaMore: "For more AI units, get a monthly subscription: qalamly in Word or Excel on the web → Account → Subscriptions.",
  removed: "Your account was opened on another device, so you were signed out here.",
  ai: "qalamly",
  needApi: "This section needs Office 2016 or later.",
  xDedupe: "{count} duplicate rows removed.",
};

const DICTS: Record<Lang, Dict> = { uz: UZ, ru: RU, en: EN };
/** The main app's words (src/i18n), for the sections that work like its own. */
const MAIN: Record<Lang, Dict> = { uz: MAIN_UZ as Dict, ru: MAIN_RU as Dict, en: MAIN_EN as Dict };

let lang: Lang = "uz";
function t(key: string, vars?: Record<string, string | number>): string {
  let s = DICTS[lang][key] || MAIN[lang][key] || EN[key] || MAIN.en[key] || key;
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

let token: string | null = null;

function send<T>(method: string, path: string, body: unknown, withCredentials: boolean, done: Done<T>) {
  const xhr = new XMLHttpRequest();
  // Internet Explorer serves a GET it has seen from its cache: each one gets its own URL.
  xhr.open(method, __API_BASE__ + "/" + path + (method === "GET" ? (path.indexOf("?") >= 0 ? "&" : "?") + "_=" + new Date().getTime() : ""), true);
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

interface Session { accessToken: string; user: AuthUser }

let user: AuthUser | null = null;
let restoring = true;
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
      rememberSignedIn();
    } else {
      token = null;
      if (err && err.code === "DEVICE_REMOVED") {
        user = null;
        showRemoved();
        page = "";
        accountOpen = true;
      }
      if (err && err.code === "DEVICE_LIMIT") openGate(err, "refresh");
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

/**
 * A streamed AI call (Server-Sent Events): the text so far goes to onText as it comes, the "done"
 * event's data to done. Internet Explorer gives the response as it grows (readyState 3).
 */
function stream(path: string, body: unknown, onText: (text: string) => void, done: (err: ApiErr | null, data?: Record<string, unknown>, text?: string) => void): () => void {
  let tried = false;
  let stopped = false;
  let current: XMLHttpRequest | null = null;
  const go = () => {
    const xhr = new XMLHttpRequest();
    current = xhr;
    xhr.open("POST", __API_BASE__ + "/" + path, true);
    xhr.timeout = 300000;
    xhr.setRequestHeader("Accept", "text/event-stream");
    xhr.setRequestHeader("Content-Type", "application/json");
    xhr.setRequestHeader("X-Qalam-App", app);
    xhr.setRequestHeader("X-Qalam-Client", clientHeader());
    xhr.setRequestHeader("X-Qalam-Device", DEVICE);
    xhr.setRequestHeader("X-Lang", lang);
    if (token) xhr.setRequestHeader("Authorization", "Bearer " + token);
    let seen = 0;
    let buf = "";
    let text = "";
    let finished = false;
    const finish = (err: ApiErr | null, data?: Record<string, unknown>) => {
      if (finished || stopped) return;
      finished = true;
      done(err, data, text);
    };
    const parse = () => {
      if (stopped) return;
      const all = xhr.responseText || "";
      buf += all.slice(seen);
      seen = all.length;
      let at: number;
      while ((at = buf.indexOf("\n\n")) >= 0) {
        const block = buf.slice(0, at);
        buf = buf.slice(at + 2);
        let event = "message";
        let data = "";
        const lines = block.split("\n");
        for (let i = 0; i < lines.length; i++) {
          const l = lines[i] as string;
          if (l.indexOf("event:") === 0) event = l.slice(6).replace(/^\s+|\s+$/g, "");
          else if (l.indexOf("data:") === 0) data += l.slice(5).replace(/^\s/, "");
        }
        let obj: Record<string, unknown> = {};
        try {
          obj = data ? JSON.parse(data) : {};
        } catch (e) {
          obj = {};
        }
        if (event === "delta" && typeof obj.text === "string") {
          text += obj.text;
          onText(text);
        } else if (event === "done") {
          finish(null, obj);
        } else if (event === "error") {
          const e = (obj.error || {}) as { code?: string; message?: string };
          finish({ status: 200, code: e.code, message: e.message });
        }
      }
    };
    xhr.onreadystatechange = () => {
      if (xhr.readyState === 3 && xhr.status === 200) {
        try {
          parse();
        } catch (e) {
          // the text is not readable yet: wait for more
        }
      }
      if (xhr.readyState !== 4) return;
      if (xhr.status === 0) return finish({ status: 0 });
      if (xhr.status === 200) {
        parse();
        return finish({ status: 0 }); // the stream ended without an answer
      }
      if (xhr.status === 401 && !tried) {
        tried = true;
        return refresh((ok) => {
          if (stopped) return;
          if (ok) return go();
          user = null;
          render();
          finish({ status: 401 });
        });
      }
      let parsed: { error?: { code?: string; message?: string } } | null = null;
      try {
        parsed = JSON.parse(xhr.responseText);
      } catch (e) {
        parsed = null;
      }
      finish({ status: xhr.status, code: parsed && parsed.error ? parsed.error.code : undefined, message: parsed && parsed.error ? parsed.error.message : undefined });
    };
    xhr.ontimeout = () => finish({ status: 0 });
    xhr.onerror = () => finish({ status: 0 });
    xhr.send(JSON.stringify(body));
  };
  go();
  // Stopped: nothing more is reported.
  return () => {
    stopped = true;
    if (current) current.abort();
  };
}

function sessionCall(path: string, body: unknown, done: (err: ApiErr | null) => void) {
  send<Session>("POST", path, body, true, (err, res) => {
    if (err) {
      if (err.code === "DEVICE_LIMIT") openGate(err, "signin");
      return done(err);
    }
    if (!res || typeof res.accessToken !== "string" || !res.user) return done({ status: 500 });
    startSession(res);
    done(null);
  });
}

function errorText(err: ApiErr): string {
  if (err.status === 0) return t("errNet");
  let s = err.message || t("errGeneric");
  if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED" || err.code === "FREE_PAUSED") s += " " + t("quotaMore");
  return s;
}

function startSession(res: Session) {
  token = res.accessToken;
  user = res.user;
  rememberSignedIn();
  loadUnits();
  pollInbox(ctx);
}

/** The Google window's message: { accessToken, user }, or { error }; checked like any other input. */
function acceptSession(message: string, done: (err: ApiErr | null) => void) {
  let b: Partial<Session> & { error?: { code?: string; message?: string; data?: Record<string, unknown> } } | null = null;
  try {
    b = JSON.parse(message);
  } catch (e) {
    b = null;
  }
  if (b && b.error) {
    const err: ApiErr = { status: 400, code: String(b.error.code || ""), message: typeof b.error.message === "string" ? b.error.message.slice(0, 300) : undefined, data: b.error.data };
    if (err.code === "DEVICE_LIMIT") openGate(err, "signin");
    return done(err);
  }
  if (!b || typeof b.accessToken !== "string" || !b.user || typeof b.user.id !== "string") return done({ status: 400 });
  startSession({ accessToken: b.accessToken, user: b.user });
  done(null);
}

/** What is left of the plan, for the header (after a call that spent some, too). */
function loadUnits() {
  loadBilling(ctx);
}

function openPlan() {
  togglePopover(ctx, "plan");
}

/** The server's health, for the status pill (the main app's useBackend). */
function ping() {
  const xhr = new XMLHttpRequest();
  xhr.open("GET", __API_BASE__ + "/health?_=" + new Date().getTime(), true);
  xhr.timeout = 15000;
  const done = (ok: boolean) => {
    if (ok) {
      try {
        const f = (JSON.parse(xhr.responseText) as { features?: BackendFeatures }).features;
        if (f) features = f;
      } catch (e) {
        // an older server: what it has on stays unknown
      }
    }
    const was = online;
    online = ok ? "ok" : "off";
    if (was === online) return;
    // Only the status pill changes: redraw it alone, so nothing the user is doing is touched.
    const el = document.getElementById("ql-sync");
    if (el && el.parentNode && page !== "settings" && !accountOpen && !popoverOpen()) {
      const box = document.createElement("span");
      box.innerHTML = syncButton();
      const fresh = box.firstChild as HTMLElement;
      el.parentNode.replaceChild(fresh, el);
      fresh.addEventListener("click", openStatus);
    } else renderKeep();
  };
  xhr.onreadystatechange = () => {
    if (xhr.readyState === 4) done(xhr.status >= 200 && xhr.status < 300);
  };
  xhr.ontimeout = () => done(false);
  try {
    xhr.send();
  } catch (e) {
    done(false);
  }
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
    wrote(); // not typing: auto-convert starts fresh (autoconvert.ts)
    done(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error ? r.error.message : "?"));
  });
}

function writeHtml(html: string, done: (err: string | null) => void) {
  Office.context.document.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, (r) => {
    wrote(); // not typing: auto-convert starts fresh (autoconvert.ts)
    done(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error ? r.error.message : "?"));
  });
}

function supports(set: string): boolean {
  try {
    return !!(Office.context.requirements && Office.context.requirements.isSetSupported(set, "1.1"));
  } catch (e) {
    return false;
  }
}

// ── tiny DOM helpers ──────────────────────────────────────────────────────
function esc(s: string): string {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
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
/** An AI answer copied with its formatting, so pasting into Word keeps bold, headings and tables (clipboard.ts). */
function copyRich(md: string): boolean {
  const box = document.createElement("div");
  box.style.cssText = "position:fixed;left:0;top:0;width:1px;height:1px;overflow:hidden;white-space:normal";
  box.innerHTML = mdToWordHtml(md);
  document.body.appendChild(box);
  let ok = false;
  try {
    const range = document.createRange();
    range.selectNodeContents(box);
    const sel = window.getSelection();
    if (sel) {
      sel.removeAllRanges();
      sel.addRange(range);
      ok = document.execCommand("copy");
      sel.removeAllRanges();
    }
  } catch (e) {
    ok = false;
  }
  document.body.removeChild(box);
  return ok || copyText(mdToText(md));
}
function status(id: string, text: string, kind?: "err" | "ok") {
  const el = document.getElementById(id);
  if (!el) return;
  el.className = "ql-status" + (kind ? " " + kind : "");
  el.innerHTML = esc(text);
}

// ── state and rendering ───────────────────────────────────────────────────
type Tab = "chat" | "wr" | "sp" | "tr" | "tl" | "fx" | "tpl" | "fm" | "hist";
let tab: Tab = "chat";
let accountOpen = false;
let inboxOpen = false;
let features: BackendFeatures | null = null;
interface Msg {
  role: "user" | "assistant"; text: string;
  /** Files sent with a question; the names of those this device no longer has. */
  atts?: Att[]; droppedFiles?: string[];
  /** "Copied" / "inserted" just now; the answer was cut short. */
  note?: "copied" | "inserted"; truncated?: boolean;
  /** Document actions of an answer (chat in Word, wordchat.ts), and their results once run. */
  actions?: WordAction[]; results?: ActionResult[]; applying?: boolean;
  /** Workbook actions of an answer (chat in Excel, xlchat.ts), their results, and how to undo them. */
  xActions?: ExcelAction[]; xResults?: ExcelActionResult[]; undo?: UndoStep[] | null; undone?: boolean; activeSheet?: string;
  /** The outline the answer saw: paragraph numbers need the same document (wordActions.ts ApplyOptions). */
  outlineParagraphs?: number; outlineTexts?: string[]; outlineTables?: number;
}
/** A page opened from the header instead of a section: settings or the donation page. */
let page: "" | "settings" | "donate" = "";
/** The server, as the header's status pill shows it. */
let online: "ok" | "busy" | "off" = "busy";
let chat: Msg[] = [];
/** The chat's id in the history (backend/src/me/history.ts), and when it began. */
let chatId = newId();
let chatAt = Date.now();
let busy = false;
let abortChat: (() => void) | null = null;

// ── look: the main app's design (src/styles/qalam.css), in CSS Internet Explorer 11 reads ──
// Same palette, fonts, wordmark, icon rail, hero cards and buttons. Left out: CSS variables, grid,
// `gap`, masks, conic gradients and animations, which IE11 lacks.
// Fonts: the main app's woff2 files are unreadable to IE11, so the build copies the woff versions
// next to this script (scripts/build-legacy.mjs, dist/legacy/fonts).
const LATIN = "U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD";
const LATIN_EXT = "U+0100-02BA,U+02BD-02C5,U+02C7-02CC,U+02CE-02D7,U+02DD-02FF,U+1E00-1E9F,U+1EF2-1EFF,U+2020,U+20A0-20AB,U+20AD-20C4,U+2113,U+2C60-2C7F,U+A720-A7FF";
const CYRILLIC = "U+0301,U+0400-045F,U+0490-0491,U+04B0-04B1,U+2116";

function fontBase(): string {
  const scripts = document.getElementsByTagName("script");
  for (let i = 0; i < scripts.length; i++) {
    const src = (scripts[i] as HTMLScriptElement).src || "";
    const at = src.indexOf("qalamly-legacy.js");
    if (at > 0) return src.slice(0, at) + "fonts/";
  }
  return "legacy/fonts/";
}

function fontFaces(): string {
  const base = fontBase();
  let css = "";
  const face = (family: string, file: string, weight: number, italic: boolean, range: string) => {
    css += "@font-face{font-family:'" + family + "';font-style:" + (italic ? "italic" : "normal") + ";font-weight:" + weight +
      ";src:url(" + base + file + ".woff) format('woff');unicode-range:" + range + "}\n";
  };
  const weights = [400, 500, 600, 700, 800]; // the main app's (src/taskpane/main.tsx)
  for (let i = 0; i < weights.length; i++) {
    const w = weights[i] as number;
    face("Inter", "inter-latin-" + w + "-normal", w, false, LATIN);
    face("Inter", "inter-latin-ext-" + w + "-normal", w, false, LATIN_EXT);
    face("Inter", "inter-cyrillic-" + w + "-normal", w, false, CYRILLIC);
  }
  for (let w = 500; w <= 700; w += 100) {
    face("Space Grotesk", "space-grotesk-latin-" + w + "-normal", w, false, LATIN);
    face("Space Grotesk", "space-grotesk-latin-ext-" + w + "-normal", w, false, LATIN_EXT);
  }
  face("Instrument Serif", "instrument-serif-latin-400-italic", 400, true, LATIN);
  face("Instrument Serif", "instrument-serif-latin-ext-400-italic", 400, true, LATIN_EXT);
  return css;
}

const SANS = "Inter,'Segoe UI',Tahoma,Arial,sans-serif";
const DISPLAY = "'Space Grotesk',Inter,'Segoe UI',sans-serif";
const SERIF = "'Instrument Serif',Georgia,'Times New Roman',serif";

const CSS = [
  // Office 2016/2019 do not scroll the page in an IE11 pane: #root is the scroll box (scroll.ts).
  "html,body{height:100%;overflow:hidden}",
  "#root{height:100%;overflow-x:hidden;overflow-y:auto;-ms-overflow-style:scrollbar;-webkit-overflow-scrolling:touch}",
  "body{margin:0;font-family:" + SANS + ";font-size:14px;line-height:1.45;color:#1f2328;background:#fff;-webkit-font-smoothing:antialiased}",
  "button,input,select,textarea{font-family:" + SANS + "}",
  // The main app's base: every box with its border, 20px lines (Fluent's body text), buttons in the text around them.
  ".ql-body.flat *,.ql-notices *,.ql-pop *,.dv-scrim *{box-sizing:border-box}",
  ".ql-body.flat,.ql-notices,.ql-pop,.dv-scrim{line-height:20px}",
  "button{font:inherit;color:inherit}",
  ".wordmark .wm-qalam{margin-left:.207em}.wordmark .wm-ly{margin-left:.406em}",
  ".ql-ic{display:inline-block;vertical-align:middle;flex-shrink:0}",
  // header: the main app's .qa-header (Header.tsx): wordmark, status pill, plan button, heart, bell,
  // settings, account. The right padding leaves Office's corner button room.
  ".ql-head{box-shadow:0 1px 0 #e6e8ec}",
  ".ql-top{display:flex;align-items:center;padding:12px 40px 8px 14px}",
  ".ql-brand{flex-shrink:0;margin:0 8px 0 0;padding:4px 4px 4px 0;border:0;background:none;cursor:pointer}",
  ".ql-wm{display:flex;align-items:center;font-size:19px;line-height:1;color:#0b0b0d;white-space:nowrap}",
  ".ql-wm svg{display:block;margin-right:5px;overflow:visible}",
  ".ql-wm .q{font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.32em;letter-spacing:-.01em}",
  ".ql-wm .l{font-weight:800;font-size:1.05em;letter-spacing:-.045em;margin-left:.406em}",
  ".ql-sync{display:flex;flex-shrink:0;align-items:center;height:30px;padding:0 10px;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;font-size:12px;font-weight:600;white-space:nowrap;cursor:pointer}",
  ".ql-sync .ql-ic{margin-right:6px;color:#4f6b00}",
  ".ql-sync .ql-ic.ql-caret{margin:0 0 0 6px;color:#3a3f47;opacity:.7}",
  ".ql-sync.busy{color:#8b919a}.ql-sync.busy .ql-ic{color:#8b919a}",
  ".ql-sync.off{border-color:#f3dfb5;background:#fffaf0;color:#92610e}.ql-sync.off .ql-ic{color:#92610e}",
  ".ql-sp{flex-grow:1;min-width:4px}",
  // plan button: PlanButton.tsx, free (light segment + dark "Subscribe") or Pro (lime chip)
  ".ql-pl{position:relative;display:flex;flex-shrink:0;align-items:stretch;height:32px;margin:0 8px 0 0;padding:0;overflow:hidden;border:1px solid #e3e3e4;border-radius:999px;background:#fff;font-size:12px;font-weight:700;white-space:nowrap;cursor:pointer;box-shadow:0 8px 20px -12px rgba(120,170,0,.9),0 1px 3px -1px rgba(11,11,13,.12)}",
  ".ql-pl:hover{box-shadow:0 12px 26px -12px rgba(120,170,0,1),0 0 0 3px rgba(198,244,50,.35)}",
  ".ql-pl-seg{display:flex;align-items:center;padding:0 9px 0 4px;color:#3a3f47}",
  ".ql-pl-seg .ql-ic{margin:0 6px 0 5px;color:#4f6b00}",
  ".ql-ring{position:relative;display:block;width:22px;height:22px;margin-right:6px}",
  ".ql-ring svg{position:absolute;left:0;top:0}",
  ".ql-ring b{position:absolute;left:0;top:0;width:22px;font-family:" + DISPLAY + ";font-size:10.5px;line-height:22px;text-align:center;color:#0f1115}",
  ".ql-ring.empty b{color:#c2410c}",
  ".ql-pl-cta{display:flex;align-items:center;margin:2px;padding:0 12px 0 10px;border-radius:999px;color:#fff;letter-spacing:.01em;background:#0b0b0d;background-image:radial-gradient(120% 140% at 0% 0%,#3a3d45 0%,#0b0b0d 60%);box-shadow:inset 0 1px 0 rgba(255,255,255,.14)}",
  ".ql-pl-cta .ql-ic{margin-right:5px;color:#c6f432}",
  ".ql-pl.pro{align-items:center;padding:0 4px 0 5px;border:0;color:#0b0b0d;background:#c6f432;background-image:linear-gradient(135deg,#ecff9a 0%,#c6f432 45%,#9fdc16 100%)}",
  ".ql-pl-crown{display:inline-block;width:22px;height:22px;margin-right:5px;border-radius:50%;background:#0b0b0d;color:#c6f432;text-align:center}",
  ".ql-pl-crown .ql-ic{margin-top:4px}",
  ".ql-pl-u{display:inline-block;margin-left:5px;padding:0 7px;border-radius:999px;background:#fff;background:rgba(255,255,255,.75);font-family:" + DISPLAY + ";font-size:11px;line-height:20px}",
  ".ql-hact{display:flex;flex-shrink:0;align-items:center}",
  ".ql-heart{position:relative;width:32px;height:32px;margin-right:2px;padding:0;overflow:hidden;border:1px solid #ebebeb;border-radius:50%;background:#fff;background-image:linear-gradient(180deg,#fff,#fbfdf3);cursor:pointer;box-shadow:0 6px 16px -10px rgba(120,170,0,.7),0 1px 3px -1px rgba(11,11,13,.12)}",
  ".ql-heart:hover{border-color:#b9de6a}",
  ".ql-heart.on{border-color:#0b0b0d;box-shadow:0 0 0 3px rgba(198,244,50,.45)}",
  ".ql-heart span{display:block;width:24px;height:24px;margin:0 auto;border-radius:50%;background:#0b0b0d;background-image:radial-gradient(circle at 35% 30%,#34363c 0%,#0b0b0d 70%);text-align:center}",
  ".ql-heart i{display:inline-block;margin-top:4px;animation:ql-beat 1.6s ease-in-out infinite}",
  ".ql-heart svg{display:block}",
  "@keyframes ql-beat{0%,100%{transform:scale(1)}14%{transform:scale(1.22)}28%{transform:scale(.96)}42%{transform:scale(1.14)}70%{transform:scale(1)}}",
  ".ql-ibtn{position:relative;width:32px;height:32px;margin-left:2px;padding:0;border:0;border-radius:8px;background:none;color:#5b616b;cursor:pointer}",
  ".ql-ibtn:hover{background:#eef0f3;color:#1f2328}",
  ".ql-ibtn.on{background:#f4fcdb;color:#4f6b00}",
  ".ql-ibtn i{position:absolute;top:0;right:0;min-width:16px;height:16px;padding:0 3px;border-radius:8px;background:#e5484d;color:#fff;font-size:10px;font-style:normal;font-weight:700;line-height:16px;box-sizing:border-box}",
  // navigation: the main app's rail items in a row (NavBar.tsx); it scrolls sideways when it must
  ".ql-nav{display:flex;padding:2px 6px 8px;overflow-x:auto;overflow-y:hidden;border-bottom:1px solid #e6e8ec;-ms-overflow-style:none}",
  ".ql-rail{flex:1 1 0px;display:flex;flex-direction:column;align-items:center;min-width:46px;padding:4px 3px 2px;border:0;background:none;color:#3f4550;cursor:pointer}",
  ".ql-rail i{display:block;width:40px;height:34px;border-radius:11px;text-align:center;font-style:normal}",
  ".ql-rail i svg{margin-top:6px}",
  ".ql-rail:hover i{background:#eef0f3}",
  ".ql-rail b{margin-top:4px;font-size:11px;font-weight:500;line-height:1.2;text-align:center;color:#3f4550}",
  ".ql-rail.on i{background:#fff;color:#4f6b00;box-shadow:0 0 0 1px rgba(16,24,40,.08),0 3px 8px rgba(16,24,40,.1)}",
  ".ql-rail.on b{color:#1f2328;font-weight:600}",
  ".ql-body.flat{padding:0}",
  ".ql-body{padding:12px 12px 22px}",
  // narrow panes, as in the main app: the status pill keeps its icon, the plan button its ring and "Subscribe"
  "@media (max-width:470px){.ql-brand{margin-right:6px}.ql-sync{width:31px;padding:0;justify-content:center}.ql-sync .ql-ic{margin:0}.ql-sync-t,.ql-sync .ql-caret{display:none}.ql-pl{margin-right:6px}.ql-pl-t{display:none}.ql-pl-seg{padding-right:3px}.ql-pl-seg .ql-ic{margin-right:3px}.ql-ring{margin-right:0}.ql-pl-crown{margin-right:0}}",
  "@media (max-width:400px){.ql-top{padding-left:10px}.ql-wm{font-size:16px}.ql-ibtn{width:30px;margin-left:0}.ql-pl-cta{padding:0 10px 0 8px}}",
  "@media (max-width:380px){.ql-top{padding:10px 36px 6px 10px}.ql-nav{padding:2px 2px 8px}.ql-rail i{width:36px}.ql-rail b{font-size:10.5px}}",
  "@media (max-width:360px){.ql-pl-t2{display:none}.ql-pl-cta{padding:0 9px}.ql-pl-cta .ql-ic{margin-right:0}}",
  "@media (max-width:400px){.ql-go{width:38px;padding:0;justify-content:center}.ql-go span{display:none}.ql-go .ql-ic{margin-left:0}}",
  // hero: the soft lime / lilac / peach wash of .tr-head and .hx
  ".ql-hero{position:relative;overflow:hidden;margin-bottom:12px;padding:18px 18px 16px;border:1px solid #ebe8e1;border-radius:22px;background-color:#fcfbf8;background-image:radial-gradient(60% 80% at 100% 0%,#eefbc4 0%,rgba(238,251,196,0) 70%),radial-gradient(50% 70% at 0% 100%,#ece7fb 0%,rgba(236,231,251,0) 70%),radial-gradient(40% 60% at 80% 100%,#fbeedd 0%,rgba(251,238,221,0) 70%)}",
  ".ql-hero.c{padding:24px 16px 20px;text-align:center}",
  ".ql-greet{display:inline-block;height:26px;padding:0 11px 0 9px;border:1px solid #e6e3dc;border-radius:999px;background:#fff;background:rgba(255,255,255,.75);color:#4b5160;font-size:12px;font-weight:600;line-height:26px;white-space:nowrap}",
  ".ql-greet .ql-ic{margin:-2px 5px 0 0;color:#4f6b00}",
  ".ql-title{margin:12px 0 6px;font-family:" + DISPLAY + ";font-size:28px;font-weight:600;line-height:1.08;letter-spacing:-.04em;color:#16181d}",
  ".ql-hero.c .ql-title{margin-top:0;font-size:28px}",
  ".ql-title em{padding:0 2px;font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.14em;letter-spacing:-.01em;color:#4f6b00;background-image:linear-gradient(#c6f432,#c6f432);background-repeat:no-repeat;background-position:0 88%;background-size:100% 28%}",
  ".ql-hero.c .ql-title em{color:#0b0b0d;background-size:100% 40%}",
  ".ql-sub{margin:0;font-size:13px;line-height:1.5;color:#6b7280}",
  ".ql-hero.c .ql-sub{margin:12px auto 0;max-width:300px;color:#3a3f47;font-size:13.5px}",
  // cards and fields
  "textarea{box-sizing:border-box;display:block;width:100%;min-height:84px;padding:10px 12px;border:1px solid #e6e8ec;border-radius:16px;background:#fff;color:#1f2328;font-size:14px;line-height:1.5;resize:vertical}",
  // chat: the main app's editorial hero (ChatHero.tsx) and composer (Composer.tsx)
  ".ql-hx{position:relative;overflow:hidden;padding:30px 16px 22px;border:1px solid #ebe8e1;border-radius:24px;background:#fcfbf8;color:#0f1115;text-align:center;box-shadow:inset 0 1px 0 rgba(255,255,255,.9),0 40px 80px -60px rgba(15,17,21,.35)}",
  ".ql-hx-bg{position:absolute;left:0;top:0;right:0;bottom:0;overflow:hidden}",
  ".ql-hx-grid{position:absolute;left:0;top:0;right:0;bottom:0;background-image:linear-gradient(rgba(15,17,21,.045) 1px,transparent 1px),linear-gradient(90deg,rgba(15,17,21,.045) 1px,transparent 1px);background-size:30px 30px;background-position:center -1px}",
  ".ql-hx-fade{position:absolute;left:0;top:0;right:0;bottom:0;background-image:radial-gradient(62% 70% at 50% 42%,rgba(252,251,248,0) 20%,#fcfbf8 78%)}",
  ".ql-aur{position:absolute;border-radius:50%}",
  ".ql-aur.a1{top:-170px;left:-150px;width:440px;height:360px;background-image:radial-gradient(closest-side,rgba(198,244,50,.67),rgba(198,244,50,0))}",
  ".ql-aur.a2{top:-190px;right:-160px;width:460px;height:380px;background-image:radial-gradient(closest-side,rgba(167,139,250,.3),rgba(167,139,250,0))}",
  ".ql-aur.a3{bottom:-220px;left:50%;width:560px;height:320px;margin-left:-280px;background-image:radial-gradient(closest-side,rgba(251,191,140,.38),rgba(251,191,140,0))}",
  ".ql-rings{position:absolute;top:40%;left:50%;width:640px;height:640px;margin:-320px 0 0 -320px}",
  ".ql-hx-in{position:relative}",
  ".ql-hx-t{margin:0;font-family:" + DISPLAY + ";font-size:28px;font-weight:600;line-height:1.04;letter-spacing:-.045em;color:#0f1115}",
  "@media (min-width:312px){.ql-hx-t{font-size:9vw}}",
  "@media (min-width:445px){.ql-hx-t{font-size:40px}}",
  ".ql-hx-w{display:inline-block;white-space:nowrap}",
  ".ql-hx-t em{display:inline-block;margin:0 -.08em -.14em -.06em;padding:0 .14em .14em .06em;color:#0b0b0d;font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.14em;letter-spacing:-.01em;background-image:linear-gradient(#c6f432,#c6f432);background-repeat:no-repeat;background-position:0 82%;background-size:100% 44%}",
  ".ql-hx-nib{display:inline-block;margin-left:.06em;vertical-align:-.08em;transform:rotate(18deg)}",
  ".ql-hx-sub{max-width:320px;margin:14px auto 0;color:#4b5160;font-size:14.5px;line-height:1.55}",
  ".ql-cmp{position:relative;margin-top:20px;padding:1.5px;border-radius:22px;text-align:left;background:#e2ded5;background-image:linear-gradient(115deg,#e2ded5 0%,#e2ded5 50%,#e2f98f 62%,#c6f432 72%,#8db310 82%,#e2f98f 92%,#e2ded5 100%);box-shadow:0 1px 2px rgba(15,17,21,.05),0 30px 60px -34px rgba(15,17,21,.42)}",
  ".ql-cmp.dock{margin-top:12px}",
  ".ql-cmp-in{padding:6px 8px 8px;border-radius:20.5px;background:#fff}",
  ".ql-field{display:flex;align-items:flex-start;padding:8px 4px 8px 6px}",
  ".ql-field-ic{flex-shrink:0;width:34px;height:34px;margin-right:10px;border-radius:12px;background:#f4fcdb;background-image:linear-gradient(160deg,#f4fcdb,#e9f9ad);color:#4f6b00;box-shadow:inset 0 0 0 1px rgba(198,244,50,.4);text-align:center}",
  ".ql-field-ic .ql-ic{margin-top:7px}",
  ".ql-field textarea{flex:1 1 auto;width:100%;min-width:0;min-height:64px;max-height:200px;margin:0;padding:7px 0 0;border:0;border-radius:0;outline:0;resize:none;overflow:auto;background:none;color:#0f1115;font-size:15px;line-height:1.45;letter-spacing:-.01em}",
  ".ql-field textarea:focus{background:none}",
  ".ql-field textarea:-ms-input-placeholder{color:#9298a1}",
  ".ql-files{margin:2px 2px 6px;padding:0;list-style:none}",
  ".ql-files li{display:inline-block;margin:0 5px 5px 0;padding:3px 4px 3px 8px;border:1px solid #dff58f;border-radius:999px;background:#f4fcdb;color:#4f6b00;font-size:12px;font-weight:600}",
  ".ql-files li .ql-ic{margin:-2px 5px 0 0}",
  ".ql-files button{width:18px;height:18px;margin-left:4px;padding:0;border:0;border-radius:50%;background:none;color:inherit;cursor:pointer}",
  ".ql-tools{display:flex;align-items:center;margin:0 2px;padding-top:8px;border-top:1px solid #f1efea}",
  ".ql-pillw{position:relative;min-width:0}",
  ".ql-pill{display:flex;align-items:center;height:36px;max-width:100%;padding:0 9px 0 4px;border:1px solid #ebe8e1;border-radius:12px;background:#fff;color:#16181d;font-size:13px;font-weight:600;white-space:nowrap;cursor:pointer}",
  ".ql-pill:hover,.ql-pill.open{border-color:#cfcbc1;background:#fcfbf8}",
  ".ql-pill-ic{flex-shrink:0;width:27px;height:27px;margin-right:7px;border-radius:9px;background:#fff;background-image:linear-gradient(180deg,#fff,#f2f0e9);box-shadow:inset 0 0 0 1px rgba(20,20,20,.07);text-align:center}",
  ".ql-pill-ic .ql-ic{margin-top:5px}",
  ".ql-pill span.ql-pill-l{overflow:hidden;text-overflow:ellipsis}",
  ".ql-pill .ql-ic.ql-caret{margin-left:7px;color:#8b919a}",
  ".ql-menu{position:absolute;left:0;top:40px;z-index:30;min-width:190px;padding:4px;border:1px solid #e6e8ec;border-radius:10px;background:#fff;box-shadow:0 4px 10px rgba(16,24,40,.06),0 16px 40px rgba(16,24,40,.12)}",
  ".ql-menu a{position:relative;display:block;padding:7px 10px 7px 30px;border-radius:6px;color:#1f2328;font-size:13px;cursor:pointer;white-space:nowrap}",
  ".ql-menu a:hover{background:#eef0f3}",
  ".ql-menu a .ql-ic{position:absolute;left:9px;top:9px}",
  ".ql-clip{position:relative;overflow:hidden;flex-shrink:0;width:32px;height:32px;margin-left:6px;border-radius:8px;color:#5b616b;text-align:center;cursor:pointer}",
  ".ql-clip:hover{background:#eef0f3;color:#1f2328}",
  ".ql-clip .ql-ic{margin-top:7px}",
  ".ql-clip input{position:absolute;left:0;top:0;width:100%;height:100%;opacity:0;filter:alpha(opacity=0);cursor:pointer}",
  ".ql-go{display:flex;flex-shrink:0;align-items:center;height:38px;margin-left:auto;padding:0 12px 0 15px;border:1px solid transparent;border-radius:13px;background:#eceae4;color:#a1a6ae;font-size:13.5px;font-weight:600;cursor:default}",
  ".ql-go .ql-ic{margin-left:7px}@media (max-width:400px){.ql-go .ql-ic{margin-left:0}}",
  ".ql-go.on{border-color:#5f6168;background:#0b0b0d;background-image:linear-gradient(160deg,#2c2d31,#0b0b0d);color:#fff;cursor:pointer;box-shadow:0 10px 22px -12px rgba(11,11,13,.65)}",
  ".ql-go.on .ql-ic{color:#c6f432}",
  ".ql-go.on:hover{box-shadow:0 14px 28px -12px rgba(11,11,13,.7),0 0 0 4px rgba(198,244,50,.4)}",
  ".ql-chips{margin-top:16px}",
  ".ql-chip{display:inline-block;margin:0 3px 7px;padding:7.5px 13px 7.5px 11px;border:1px solid #e6e3dc;border-radius:999px;background:#fff;background:rgba(255,255,255,.86);color:#2b2f36;font-size:13px;font-weight:500;line-height:1.3;text-align:left;cursor:pointer;box-shadow:0 1px 2px rgba(15,17,21,.04)}",
  ".ql-chip:hover{border-color:#8db310;background:#f4fcdb}",
  ".ql-dot{display:inline-block;width:8px;height:8px;margin-right:8px;border-radius:50%;vertical-align:0;box-shadow:0 0 0 3px rgba(15,17,21,.04)}",
  ".ql-trust{display:flex;flex-wrap:wrap;justify-content:center;margin:11px 0 -6px;padding:0;list-style:none;color:#6b7280;font-size:12px}",
  ".ql-trust li{margin:0 8px 6px;line-height:20px}",
  ".ql-trust .ql-ic{margin:-2px 6px 0 0;color:#4f6b00}",
  ".ql-chatbar{display:flex;align-items:center;margin:0 0 10px}",
  ".ql-sub-btn{display:inline-block;height:28px;padding:0 8px;border:0;border-radius:6px;background:none;color:#3a3f47;font-size:12.5px;font-weight:500;cursor:pointer}",
  ".ql-sub-btn:hover{background:#eef0f3}",
  ".ql-sub-btn .ql-ic{margin:-2px 6px 0 0}",
  // buttons: .ql-btn is the main app's dark .tr-go, .sec its outlined .tr-chip
  ".ql-btn{display:inline-block;height:40px;margin:10px 6px 0 0;padding:0 16px;border:0;border-radius:13px;background:#0b0b0d;color:#fff;font-size:13.5px;font-weight:600;line-height:40px;text-decoration:none;text-align:center;white-space:nowrap;cursor:pointer;box-shadow:0 6px 16px rgba(11,11,13,.18)}",
  ".ql-btn .ql-ic{margin:-2px 7px 0 0;color:#c6f432}",
  ".ql-btn:hover{background:#c6f432;color:#0b0b0d}",
  ".ql-btn:hover .ql-ic{color:#0b0b0d}",
  ".ql-btn.wide{display:block;width:100%;height:auto;min-height:46px;margin-right:0;padding:12px 14px;border-radius:14px;font-size:14.5px;line-height:1.4;white-space:normal}",
  ".ql-btn.send{margin:0;height:36px;padding:0 12px 0 14px;line-height:36px}",
  ".ql-btn.sec{height:30px;margin:8px 6px 0 0;padding:0 10px;border:1px solid #e6e8ec;border-radius:9px;background:#fff;color:#0b0b0d;font-size:12px;line-height:28px;box-shadow:none}",
  ".ql-btn.sec .ql-ic{margin-right:5px;color:#4f6b00}",
  ".ql-btn.sec:hover{border-color:#8db310;background:#f4fcdb}",
  ".ql-btn[disabled],.ql-btn[disabled]:hover{background:#eceef1;color:#a5abb3;box-shadow:none;cursor:default}",
  ".ql-btn[disabled] .ql-ic{color:#b9bec5}",
  // chat
  ".ql-msgs{display:flex;flex-direction:column;margin-bottom:14px}",
  ".ql-msg{box-sizing:border-box;flex-shrink:0;margin:0 0 10px;padding:9px 13px;border-radius:16px;white-space:pre-wrap;word-wrap:break-word;font-size:14px;line-height:20px}",
  ".ql-msg.user{align-self:flex-end;max-width:85%;background:#f4fcdb}",
  ".ql-msg.assistant{align-self:flex-start;max-width:95%;border:1px solid #e6e8ec;background:#fff}",
  ".ql-acts{display:flex;align-items:center;margin-top:4px;white-space:normal}.ql-acts > * + *{margin-left:2px}",
  // results and notices: the main app's .tr-pane.out and .tl-notice
  ".ql-status{margin-top:10px;font-size:12.5px;line-height:1.45;color:#6b7280}",
  ".ql-status:empty{display:none}",
  ".ql-status.err{padding:9px 11px;border-radius:12px;background:#fef2f2;color:#b91c1c}",
  ".ql-status.ok{padding:9px 11px;border-radius:12px;background:#f4fcdb;color:#4f6b00}",
  // account
  // language switch: the main app's segmented control
  // answers in Markdown (chat, writer)
  // writer: operation chips and quick phrases
  ".ql-chip.sm{margin:0 4px 6px 0;padding:4px 10px;font-size:12px}",
  ".ql-chip.on{border-color:#8db310;background:#f4fcdb;color:#4f6b00}",
  // progress bar (templates)
  // subscriptions
  ".ql-plan{margin:10px 0;padding:12px;border:1px solid #e6e8ec;border-radius:16px;background:#fafbfc}",
  ".ql-plan.here{border-color:#dff58f;background:#fcfef5}",
  ".ql-file{display:block;position:relative;overflow:hidden;margin:0 0 8px;padding:10px 12px;border:1px dashed #b9bec5;border-radius:12px;background:#fafbfc;font-weight:500;cursor:pointer}",
  ".ql-file .ql-ic{margin:-2px 8px 0 0;color:#4f6b00}",
  ".ql-file.has{border-style:solid;border-color:#8db310;background:#f4fcdb}",
  ".ql-file input{position:absolute;left:0;top:0;width:100%;height:100%;opacity:0;filter:alpha(opacity=0);cursor:pointer}",
  ".ql-btn.danger{border-color:#e5484d;color:#b91c1c}",
  // templates
  // formatting
  // history
  ".ql-hist{margin:10px 0 6px;padding:0;list-style:none}",
  // inbox
  "[data-ibimg]{cursor:pointer;text-decoration:underline}",
  // settings (SettingsView.tsx)
  // donate (DonateView.tsx)
].join("\n");

/**
 * A Phosphor icon as inline SVG, like the React views' <Name size weight>: true or "duo" draws the
 * duotone version, "bold" and "fill" those weights (scripts/legacy-icons.mjs collects them).
 */
function icon(name: string, size: number, weight?: boolean | "duo" | "bold" | "fill"): string {
  const w = weight === true ? "duo" : weight || "";
  const paths = (w === "duo" && ICONS[name + "Duo"]) || (w && w !== "duo" && ICONS[name + ":" + w]) || ICONS[name] || [];
  let h = '<svg class="ql-ic" width="' + size + '" height="' + size + '" viewBox="0 0 256 256" fill="currentColor" aria-hidden="true" focusable="false">';
  for (let i = 0; i < paths.length; i++) {
    const d = paths[i] as string;
    h += d.charAt(0) === "~" ? '<path d="' + d.slice(1) + '" opacity="0.2"/>' : '<path d="' + d + '"/>';
  }
  return h + "</svg>";
}

/** The mascot nib, the same drawing as src/components/Logo.tsx. */
let nibs = 0;
function nib(height: number, light?: boolean): string {
  // One gradient id per nib: a shared id would leave the others unfilled when one is redrawn.
  const fill = "ql-nib-" + ++nibs;
  if (light) {
    // On a dark card the main app inverts the drawing with a CSS filter, which IE11 lacks.
    return '<svg height="' + height + '" width="' + Math.round(height * 216 / 366) + '" viewBox="-8 -8 216 366" aria-hidden="true" focusable="false">' +
      '<path d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 130-64 190-4 8-12 8-16 0C80 280 30 220 12 160 2 120 0 70 4 40 7 22 16 15 30 12z" fill="#f1f1f3" stroke="#a09e97" stroke-width="7" stroke-linejoin="round"/>' +
      '<path d="M40 152q20-24 40 0M114 142q20-24 40 0" fill="none" stroke="#0b0b0d" stroke-width="14" stroke-linecap="round"/><circle cx="108" cy="230" r="9" fill="#94918a"/><path d="M111 250l6 76" stroke="#94918a" stroke-width="5" stroke-linecap="round"/></svg>';
  }
  return '<svg height="' + height + '" width="' + Math.round(height * 216 / 366) + '" viewBox="-8 -8 216 366" aria-hidden="true" focusable="false">' +
    '<defs><linearGradient id="' + fill + '" x1="0" y1="0" x2="0.4" y2="1"><stop offset="0" stop-color="#2c2d31"/><stop offset="1" stop-color="#0b0b0d"/></linearGradient></defs>' +
    '<path d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 130-64 190-4 8-12 8-16 0C80 280 30 220 12 160 2 120 0 70 4 40 7 22 16 15 30 12z" fill="url(#' + fill + ')" stroke="#5f6168" stroke-width="7" stroke-linejoin="round"/>' +
    '<path d="M26 72C24 44 44 24 78 20" fill="none" stroke="#fff" stroke-opacity=".32" stroke-width="11" stroke-linecap="round"/>' +
    '<path d="M40 152q20-24 40 0M114 142q20-24 40 0" fill="none" stroke="#fff" stroke-width="14" stroke-linecap="round"/>' +
    '<circle cx="108" cy="230" r="9" fill="#6b6e75"/><path d="M111 250l6 76" stroke="#6b6e75" stroke-width="5" stroke-linecap="round"/></svg>';
}

/** The donation heart (DonateHeart.tsx). */
function heart(size: number): string {
  return '<svg width="' + size + '" height="' + size + '" viewBox="0 0 24 24" aria-hidden="true" focusable="false"><defs><linearGradient id="ql-dnh" x1="0" y1="0" x2="1" y2="1">' +
    '<stop offset="0" stop-color="#e4ff7a"/><stop offset=".55" stop-color="#c6f432"/><stop offset="1" stop-color="#8fcf12"/></linearGradient></defs>' +
    '<path d="M12 21.2c-.3 0-.6-.1-.8-.3C6.4 16.9 2.5 13.6 2.5 9.3 2.5 6.4 4.8 4 7.6 4c1.8 0 3.4.9 4.4 2.4C13 4.9 14.6 4 16.4 4c2.8 0 5.1 2.4 5.1 5.3 0 4.3-3.9 7.6-8.7 11.6-.2.2-.5.3-.8.3z" fill="url(#ql-dnh)"/>' +
    '<path d="M7 7.6c-1 .4-1.8 1.4-1.9 2.6" fill="none" stroke="#fff" stroke-opacity=".75" stroke-width="1.4" stroke-linecap="round"/></svg>';
}

/** Today's free units as a ring (PlanButton.tsx's Ring), drawn in SVG: IE11 has no conic gradients. */
function ring(left: number, limit: number): string {
  const share = limit > 0 ? Math.max(0, Math.min(1, left / limit)) : 0;
  const low = share <= 0.34;
  const c = 2 * Math.PI * 9.75;
  return '<span class="ql-ring' + (left <= 0 ? " empty" : "") + '"><svg width="22" height="22" viewBox="0 0 22 22" aria-hidden="true">' +
    '<circle cx="11" cy="11" r="9.75" fill="none" stroke="' + (left <= 0 ? "#fde2e2" : low ? "#f1ece2" : "#e9ecef") + '" stroke-width="2.5"/>' +
    (share > 0 ? '<circle cx="11" cy="11" r="9.75" fill="none" stroke="' + (low ? "#f59e0b" : "#8db310") + '" stroke-width="2.5" stroke-dasharray="' + (c * share).toFixed(2) + " " + c.toFixed(2) + '" transform="rotate(-90 11 11)"/>' : "") +
    "</svg><b>" + left + "</b></span>";
}

function planButton(): string {
  const st = currentPlan(ctx);
  const sub = st && st.pro && st.quota ? st.quota.subscription : null;
  if (sub) {
    return '<button class="ql-pl pro" id="ql-plan" type="button" title="Pro" aria-label="' + esc(t("pl.ariaPro", { n: sub.unitsLeft })) + '"><span class="ql-pl-crown">' + icon("Crown", 13, "fill") + '</span><span class="ql-pl-t">Pro</span>' +
      '<span class="ql-pl-u">' + sub.unitsLeft + '</span><i class="pl-shine" aria-hidden="true"></i></button>';
  }
  const free = user && st && st.quota ? st.quota.free : null;
  return '<button class="ql-pl" id="ql-plan" type="button" title="' + esc(t("pl.ariaFree")) + '"><span class="ql-pl-seg">' +
    (free ? ring(free.remaining, free.limit) : icon("Sparkle", 13, "fill")) + '<span class="ql-pl-t">' + esc(t("pl.free")) + "</span></span>" +
    '<span class="ql-pl-cta">' + icon("Crown", 14, "fill") + '<span class="ql-pl-t2">' + esc(t("pl.cta")) + '</span><i class="pl-shine" aria-hidden="true"></i></span></button>';
}

/** The header's server status pill (the main app's useBackend). */
function syncButton(): string {
  const st = online === "ok" ? ["", "CloudCheck", "header.status.connected"] : online === "off" ? [" off", "CloudSlash", "header.status.disconnected"] : [" busy", "CircleNotch", "header.status.checking"];
  return '<button class="ql-sync' + st[0] + '" id="ql-sync" type="button" title="' + esc(t("header.status.details")) + '">' + icon(st[1] as string, 15, true) + "<span class=\"ql-sync-t\">" + esc(t(st[2] as string)) + "</span>" +
    icon("CaretDown", 11).replace('class="ql-ic"', 'class="ql-ic ql-caret"') + "</button>";
}

function openStatus() {
  togglePopover(ctx, "status");
}

function header(): string {
  const badge = inboxBadge();
  return '<div class="ql-top"><button class="ql-brand" id="ql-home" type="button" title="' + esc(t("nav.chat")) + '"><span class="ql-wm" role="img" aria-label="qalamly">' + nib(24) +
    '<span class="q">qalam</span><span class="l">ly</span></span></button>' +
    syncButton() + '<span class="ql-sp"></span>' + planButton() +
    '<span class="ql-hact"><button class="ql-heart' + (page === "donate" ? " on" : "") + '" id="ql-heart" type="button" title="' + esc(t("nav.donate")) + '"><span><i>' + heart(15) + "</i></span></button>" +
    '<button class="ql-ibtn' + (inboxOpen ? " on" : "") + '" id="ql-bell" type="button" title="' + esc(t("ib.bell")) + '">' + icon("Bell", 20, inboxOpen || !!badge) + (badge ? "<i>" + (badge > 9 ? "9+" : badge) + "</i>" : "") + "</button>" +
    '<button class="ql-ibtn' + (page === "settings" ? " on" : "") + '" id="ql-gear" type="button" title="' + esc(t("nav.settings")) + '">' + icon("GearSix", 20, page === "settings") + "</button>" +
    '<button class="ql-ibtn' + (accountOpen ? " on" : "") + '" id="ql-acc" type="button" title="' + esc(t("nav.account")) + '">' + icon("UserCircle", 21, accountOpen) + "</button></span></div>";
}

/** Each label's longest word, measured once: the nav's items are never narrower (as min-content in the main app). */
const wordWidth: Record<string, number> = {};
function fitRail(root: HTMLElement) {
  const items = root.querySelectorAll(".ql-rail");
  for (let i = 0; i < items.length; i++) {
    const item = items[i] as HTMLElement;
    const label = item.querySelector("b");
    if (!label) continue;
    const cs = getComputedStyle(label);
    const font = cs.fontSize + cs.fontWeight;
    const key = font + "|" + (label.textContent || "");
    let w = wordWidth[key];
    if (w === undefined) {
      const words = (label.textContent || "").split(/\s+/);
      const probe = document.createElement("span");
      probe.style.cssText = "position:absolute;visibility:hidden;white-space:nowrap";
      label.appendChild(probe);
      w = 0;
      for (let k = 0; k < words.length; k++) {
        probe.textContent = words[k] as string;
        w = Math.max(w, probe.offsetWidth);
      }
      label.removeChild(probe);
      wordWidth[key] = w;
    }
    item.style.minWidth = Math.max(46, Math.ceil(w) + 6) + "px";
  }
}

function tabs(): string {
  // The main app's navigation (src/types/navigation.ts, NavBar.tsx): same order, icons and names.
  const list: Array<[Tab, string, string]> = app === "excel"
    ? [["chat", "nav.chat", "ChatCircleDots"], ["fx", "nav.formulas", "Function"], ["tr", "nav.translate", "Translate"], ["sp", "nav.spell", "SealCheck"],
      ["tpl", "nav.templates", "Layout"], ["fm", "nav.format", "Paragraph"], ["hist", "nav.history", "ClockCounterClockwise"]]
    : [["chat", "nav.chat", "ChatCircleDots"], ["tr", "nav.translate", "Translate"], ["tl", "nav.translit", "TextAa"], ["sp", "nav.spell", "SealCheck"],
      ["tpl", "nav.templates", "Layout"], ["wr", "nav.writer", "MagicWand"], ["fm", "nav.format", "Paragraph"], ["hist", "nav.history", "ClockCounterClockwise"]];
  let h = '<div class="ql-nav">';
  for (let i = 0; i < list.length; i++) {
    const item = list[i] as [Tab, string, string];
    const isOn = tab === item[0] && !page && !accountOpen && !inboxOpen;
    h += '<button type="button" class="ql-rail' + (isOn ? " on" : "") + '" data-tab="' + item[0] + '"><i>' + icon(item[2], 22, isOn) + "</i><b>" + esc(t(item[1])) + "</b></button>";
  }
  return h + "</div>";
}

function hero(ic: string, eyebrow: string, title: string, em: string, sub: string, end?: string): string {
  return '<div class="ql-hero"><span class="ql-greet">' + icon(ic, 14, true) + esc(t(eyebrow)) + "</span>" +
    '<h2 class="ql-title">' + esc(t(title)) + " <em>" + esc(t(em)) + "</em>" + (end ? " " + esc(t(end)) : "") + "</h2>" +
    '<p class="ql-sub">' + esc(t(sub)) + "</p></div>";
}

// The chat start screen's quick prompts (src/modules/chat/suggestions.ts).
const SUGGESTIONS: Array<[string, string]> = [
  ["#8b5cf6", "chat.s.format"], ["#0ea5e9", "chat.s.grammar"], ["#8db310", "chat.s.toc"],
  ["#f97316", "chat.s.pages"], ["#22c55e", "chat.s.table"], ["#ec4899", "chat.s.cleanup"],
];
const EXCEL_SUGGESTIONS: Array<[string, string]> = [
  ["#8b5cf6", "chat.x.s.format"], ["#0ea5e9", "chat.x.s.totals"], ["#8db310", "chat.x.s.chart"],
  ["#f97316", "chat.x.s.pivot"], ["#22c55e", "chat.x.s.clean"], ["#ec4899", "chat.x.s.check"],
];

type CtxMode = "selection" | "document" | "none";
let ctxMode: CtxMode = "selection";
let ctxMenu = false;
let draft = "";
/** Files on the next message, as the server takes them (backend/src/ai/routes.ts). */
type Att = { kind: "image"; name: string; mediaType: string; data: string } | { kind: "pdf"; name: string; data: string } | { kind: "text"; name: string; text: string };
let files: Att[] = [];
let problem: Problem = null;

function ctxLabel(m: CtxMode): string {
  const x = app === "excel";
  return t(m === "none" ? "chat.ctx.none" : (x ? "chat.x.ctx." : "chat.ctx.") + m);
}

/** The hero's backdrop: aurora, graph paper and orbit rings (ChatHero.tsx), without the motion. */
function heroBg(): string {
  return '<div class="ql-hx-bg" aria-hidden="true"><span class="ql-hx-grid"></span><span class="ql-hx-fade"></span>' +
    '<span class="ql-aur a1"></span><span class="ql-aur a2"></span><span class="ql-aur a3"></span>' +
    '<svg class="ql-rings" viewBox="-320 -320 640 640" aria-hidden="true" focusable="false">' +
    '<circle r="110" fill="none" stroke="rgba(15,17,21,0.07)"/><circle r="170" fill="none" stroke="rgba(15,17,21,0.06)"/>' +
    '<circle r="230" fill="none" stroke="#8db310" stroke-width="1.5" stroke-dasharray="2 14" stroke-linecap="round" opacity="0.45"/>' +
    '<circle r="290" fill="none" stroke="#7c6cf0" stroke-width="1.5" stroke-dasharray="2 14" stroke-linecap="round" opacity="0.3"/>' +
    '<circle cx="163" cy="-163" r="8" fill="rgba(198,244,50,0.32)"/><circle cx="163" cy="-163" r="3.5" fill="#8db310"/>' +
    '<circle cx="-205" cy="205" r="7" fill="rgba(139,124,246,0.16)"/><circle cx="-205" cy="205" r="3" fill="#8b7cf6"/></svg></div>';
}

const thinking = () => '<span class="chat-thinking"><span class="au-spin ql-spin">' + icon("CircleNotch", 14) + "</span>" + esc(t("chat.thinking")) + "</span>";
const fileIcon = (f: Att) => f.kind === "image" ? icon("FileImage", 13, true) : f.kind === "pdf" ? icon("FilePdf", 13, true) : icon("FileText", 13, true);

/** The answer as it is being written: only its own box is redrawn, so typing the next question is not disturbed. */
function showStream(text: string) {
  const box = document.getElementById("ql-stream");
  if (!box) return;
  const atEnd = paneAtEnd();
  box.innerHTML = text ? mdView(text) : thinking();
  if (atEnd) scrollPaneEnd();
}
const scrollEnd = scrollPaneEnd;

/** Stop the answer being written; what came so far stays, as in the main app. */
function stopChat() {
  if (!abortChat) return;
  abortChat();
  abortChat = null;
  busy = false;
  const last = chat[chat.length - 1];
  if (last && last.role === "assistant" && !last.text) chat.pop();
  saveChat(ctx, chatId, chatAt, chat);
}

function composer(dock: boolean): string {
  let h = '<div class="ql-cmp' + (dock ? " dock" : "") + '"><div class="ql-cmp-in">';
  if (files.length) {
    h += '<ul class="ql-files" aria-label="' + esc(t("chat.files")) + '">';
    for (let i = 0; i < files.length; i++) {
      const f = files[i] as Att;
      h += "<li>" + icon(f.kind === "image" ? "FileImage" : f.kind === "pdf" ? "FilePdf" : "FileText", 13, true) + esc(f.name) +
        '<button type="button" data-unfile="' + i + '" title="' + esc(t("chat.removeFile")) + '">' + icon("X", 11) + "</button></li>";
    }
    h += "</ul>";
  }
  h += '<div class="ql-field"><span class="ql-field-ic" aria-hidden="true">' + icon("Sparkle", 19, true) + "</span>" +
    '<textarea id="ql-q" rows="3" maxlength="4000" placeholder="' + esc(t("chat.inputPlaceholder")) + '" aria-label="' + esc(t("chat.inputPlaceholder")) + '">' + esc(draft) + "</textarea></div>" +
    '<div class="ql-tools"><span class="ql-pillw"><button type="button" class="ql-pill' + (ctxMenu ? " open" : "") + '" id="ql-ctx" title="' + esc(t("chat.ctx.label")) + '">' +
    '<span class="ql-pill-ic">' + icon("FileText", 16, true) + '</span><span class="ql-pill-l">' + esc(ctxLabel(ctxMode)) + "</span>" +
    icon("CaretDown", 12).replace('class="ql-ic"', 'class="ql-ic ql-caret"') + "</button>";
  if (ctxMenu) {
    h += '<div class="ql-menu">';
    const modes: CtxMode[] = ["selection", "document", "none"];
    for (let i = 0; i < modes.length; i++) {
      const m = modes[i] as CtxMode;
      h += '<a data-ctx="' + m + '">' + (m === ctxMode ? icon("Check", 13) : "") + esc(ctxLabel(m)) + "</a>";
    }
    h += "</div>";
  }
  h += '</span><label class="ql-clip" title="' + esc(t("chat.attach")) + '">' + icon("Paperclip", 18) +
    '<input type="file" id="ql-file" multiple accept="' + FILE_ACCEPT + '"></label>' +
    '<button type="button" class="ql-go' + (canSend() ? " on" : "") + '" id="ql-send" aria-label="' + esc(t("chat.send")) + '"><span>' + esc(t("chat.send")) + "</span>" + icon("ArrowUp", 16) + "</button></div></div></div>";
  if (problem && problem.kind === "signIn") {
    h += '<div class="tl-notice info chat-problem ql-chat-problem" role="status">' + icon("SignIn", 16, "bold") + "<span>" + esc(t("chat.signIn")) + '</span><button type="button" class="tr-chip" data-openacc="1">' + esc(t("chat.signInBtn")) + "</button></div>";
  } else if (problem) h += '<div class="chat-problem ql-chat-problem">' + problemHtml(ctx, problem) + "</div>";
  return h + '<div class="ql-status" id="ql-st"></div>';
}

function canSend(): boolean {
  return !busy && (!!draft.replace(/\s+/g, "") || files.length > 0);
}

function viewChat(): string {
  const x = app === "excel";
  if (!chat.length) {
    const list = x ? EXCEL_SUGGESTIONS : SUGGESTIONS;
    let chips = "";
    for (let i = 0; i < list.length; i++) {
      const sg = list[i] as [string, string];
      chips += '<button class="ql-chip" type="button" data-idea="' + sg[1] + '"><span class="ql-dot" style="background:' + sg[0] + '"></span>' + esc(t(sg[1])) + "</button>";
    }
    return '<div class="ql-hx">' + heroBg() + '<div class="ql-hx-in"><h2 class="ql-hx-t">' + esc(t(x ? "chat.x.heroLine1" : "chat.heroLine1")) +
      '<br><span class="ql-hx-w"><em>' + esc(t("chat.heroLine2")) + '</em><span class="ql-hx-nib">' + nib(30) + "</span></span></h2>" +
      '<p class="ql-hx-sub">' + esc(t(x ? "chat.x.heroSubtitle" : "chat.heroSubtitle")) + "</p>" +
      composer(false) +
      '<div class="ql-chips">' + chips + "</div>" +
      '<ul class="ql-trust"><li>' + icon("ShieldCheck", 15, true) + esc(t(x ? "chat.x.trustUndo" : "chat.trust.confirm")) + "</li>" +
      "<li>" + icon("MagicWand", 15, true) + esc(t(x ? "chat.x.trust" : "chat.trust.word")) + "</li>" +
      "<li>" + icon("TextAa", 15, true) + esc(t("chat.trust.alphabet")) + "</li></ul></div></div>";
  }
  let h = '<div class="ql-chatbar"><button class="ql-sub-btn" id="ql-hist" type="button">' + icon("ClockCounterClockwise", 16) + esc(t("hist.open")) + "</button>" +
    '<span class="ql-sp"></span><button class="ql-sub-btn" id="ql-new" type="button">' + icon("NotePencil", 16) + esc(t("hist.newChat")) + "</button></div>";
  h += '<div class="ql-msgs">';
  for (let i = 0; i < chat.length; i++) {
    const m = chat[i] as Msg;
    const streaming = busy && m.role === "assistant" && i === chat.length - 1 && !m.applying;
    const acted = !!(m.actions && m.actions.length) || !!(m.xActions && m.xActions.length);
    h += '<div class="ql-msg ' + m.role + '">';
    if (m.atts && m.atts.length) {
      h += '<ul class="chat-files">';
      for (let k = 0; k < m.atts.length; k++) {
        const f = m.atts[k] as Att;
        h += "<li>" + fileIcon(f) + '<span title="' + esc(f.name) + '">' + esc(f.name) + "</span></li>";
      }
      h += "</ul>";
    }
    if (m.droppedFiles && m.droppedFiles.length) {
      h += '<ul class="chat-files dropped">';
      for (let k = 0; k < m.droppedFiles.length; k++) h += '<li title="' + esc(t("hist.fileDropped")) + '"><span>' + esc(m.droppedFiles[k] as string) + "</span></li>";
      h += "</ul>";
    }
    if (m.role === "user") h += m.text ? '<span class="chat-user-text">' + esc(m.text) + "</span>" : "";
    else if (streaming) h += '<div id="ql-stream">' + (m.text ? mdView(m.text) : thinking()) + "</div>";
    else if (m.text) h += mdView(m.text);
    if (m.actions && m.actions.length) h += cardHtml(t, esc, icon, m.actions, m.results, !!m.applying || busy, i);
    if (m.xActions && m.xActions.length) h += xlCardHtml(t, esc, icon, { xActions: m.xActions, xResults: m.xResults, undo: m.undo, undone: m.undone, applying: !!m.applying || busy }, i);
    if (streaming) h += '<div class="ql-acts"><button type="button" class="tr-chip" id="ql-stop">' + icon("Stop", 13, "fill") + esc(t("chat.stop")) + "</button></div>";
    else if (m.role === "assistant" && m.text) {
      h += '<div class="ql-acts"><button type="button" class="icon-btn" data-copy="' + i + '" title="' + esc(t("common.copy")) + '" aria-label="' + esc(t("common.copy")) + '">' + (m.note === "copied" ? icon("Check", 17) : icon("Copy", 17)) + "</button>" +
        // Excel puts its changes in by itself; a version without the Excel API gets the text into the cell.
        (acted || x && ctx.hasExcelApi() ? "" : '<button type="button" class="icon-btn" data-insert="' + i + '" title="' + esc(t(x ? "hist.toCell" : "common.insert")) + '" aria-label="' + esc(t(x ? "hist.toCell" : "common.insert")) + '">' + (m.note === "inserted" ? icon("Check", 17) : icon("FilePlus", 17)) + "</button>") +
        (m.truncated ? '<span class="chat-note">' + esc(t("chat.truncated")) + "</span>" : "") + "</div>";
    }
    h += "</div>";
  }
  return h + "</div>" + composer(true);
}

// ── settings (SettingsView.tsx) ───────────────────────────────────────────
/** What the sections in their own files get (kit.ts). */
const ctx: Ctx = {
  t,
  lang: () => lang,
  app: () => app,
  signedIn: () => !!user,
  api,
  publicApi: (method, path, body, done) => send(method, path, body, true, done),
  errorText,
  stream,
  goTab: (name) => {
    go(name as Tab);
  },
  openChat: (id, createdAt, messages) => {
    stopChat();
    problem = null;
    chat = messages.slice();
    chatImages = {};
    chatId = id || newId();
    chatAt = createdAt || Date.now();
    go("chat");
  },
  blobUrl: (path, done) => {
    const go = (retry: boolean) => {
      const xhr = new XMLHttpRequest();
      xhr.open("GET", __API_BASE__ + "/" + path, true);
      xhr.responseType = "blob";
      if (token) xhr.setRequestHeader("Authorization", "Bearer " + token);
      xhr.onload = () => {
        if (xhr.status === 401 && retry) return refresh((ok) => (ok ? go(false) : done(null)));
        if (xhr.status !== 200) return done(null);
        try {
          done(URL.createObjectURL(xhr.response as Blob));
        } catch (e) {
          done(null);
        }
      };
      xhr.onerror = () => done(null);
      xhr.send();
    };
    go(true);
  },
  loadUnits,
  rerender: () => render(),
  rerenderKeep: () => renderKeep(),
  refreshHeader: () => {
    const bell = document.getElementById("ql-bell");
    const badge = inboxBadge();
    const dot = bell ? bell.querySelector("i") : null;
    if (dot && !badge && dot.parentNode) dot.parentNode.removeChild(dot);
    else if (dot) dot.innerHTML = badge > 9 ? "9+" : String(badge);
  },
  openAccount: () => {
    if (!accountOpen) openAccountPage();
    leave(true);
    accountOpen = true;
    render();
    scrollPane(0);
  },
  openInbox: (to) => {
    leave();
    inboxOpen = true;
    openInbox(to);
    render();
  },
  user: () => user,
  refreshUser: () => {
    api<{ user: AuthUser }>("GET", "me", undefined, (err, res) => {
      if (err || !res || !res.user || !user) return;
      user = res.user;
      renderKeep();
    });
  },
  restoring: () => restoring,
  sessionCall,
  acceptSession,
  googleUrl: (mode) => {
    const l = window.location;
    const origin = l.origin || l.protocol + "//" + l.host;
    return __API_BASE__ + "/auth/google?mode=" + mode + "&lang=" + lang + "&client=office&origin=" + encodeURIComponent(origin) + "&app=" + app + "&device=" + encodeURIComponent(DEVICE) + "&platform=" + encodeURIComponent(platform);
  },
  signOut: logout,
  online: () => online,
  features: () => features,
  recheck: () => {
    online = "busy";
    renderKeep();
    ping();
  },
  setLang: (l) => {
    lang = l;
    try {
      localStorage.setItem("officeai.locale", l); // the same choice the main app keeps
    } catch (e) {
      // storage blocked: this session only
    }
    renderKeep();
  },
  openLink: (url) => {
    const ui = (typeof Office !== "undefined" && Office.context ? Office.context.ui : null) as unknown as { openBrowserWindow?: (u: string) => void } | null;
    try {
      if (ui && ui.openBrowserWindow) return ui.openBrowserWindow(url);
    } catch (e) {
      // fall through to window.open
    }
    window.open(url, "_blank");
  },
  isBusy: () => busy,
  setBusy,
  esc,
  icon,
  nib,
  heart,
  hero,
  status,
  copyText,
  copyRich,
  on,
  onEach: (attr, fn) => {
    const els = document.querySelectorAll("[" + attr + "]");
    for (let i = 0; i < els.length; i++) {
      (els[i] as HTMLElement).addEventListener("click", function (this: HTMLElement) {
        fn(this.getAttribute(attr) || "", this);
      });
    }
  },
  readText,
  readCells,
  writeText,
  writeHtml,
  hasWordApi: () => app === "word" && typeof Word !== "undefined" && supports("WordApi"),
  hasExcelApi: () => app === "excel" && typeof Excel !== "undefined" && supports("ExcelApi"),
};

type Field = HTMLInputElement | HTMLTextAreaElement;

/** A text box the user can type in (not a file input, checkbox or button). */
function isTextField(el: Element | null): el is Field {
  if (!el || !el.id) return false;
  const tag = el.tagName;
  if (tag === "TEXTAREA") return true;
  if (tag !== "INPUT") return false;
  const ty = ((el as HTMLInputElement).type || "text").toLowerCase();
  return ty === "text" || ty === "password" || ty === "search" || ty === "email" || ty === "tel" || ty === "number";
}

/** The focused element; Internet Explorer can throw when asked. */
function activeEl(): Element | null {
  try {
    return document.activeElement;
  } catch (e) {
    return null;
  }
}

/**
 * Redraw after something changed in the background (the server's status, the session, the inbox):
 * whatever the user has typed in any box stays, as does the box they are typing in.
 */
function renderKeep() {
  keepFields = true;
  try {
    render();
  } finally {
    keepFields = false;
  }
}
let keepFields = false;

function render() {
  const root = document.getElementById("root");
  if (!root) return;
  // draft is kept up to date as the user types (bind()): it is not read back from the box here, so
  // a render that empties it (after sending) or fills it (a suggestion) is not undone.
  // The box being typed in gets its focus and caret back after the redraw: replaced without it, the
  // pane would lose the keyboard (Internet Explorer 11 even keeps drawing a caret there). No blur()
  // first: it fires "change", and a section's change handler would run in the middle of a render.
  const act = activeEl();
  let focus: { id: string; start: number; end: number; top: number } | null = null;
  if (isTextField(act)) {
    focus = { id: act.id, start: 0, end: 0, top: act.scrollTop };
    try {
      focus.start = act.selectionStart || 0;
      focus.end = act.selectionEnd || 0;
    } catch (e) {
      // number inputs have no selection
    }
  }
  const kept: Array<[string, string]> = [];
  if (keepFields) {
    const boxes = root.querySelectorAll("input,textarea");
    for (let i = 0; i < boxes.length; i++) {
      const b = boxes[i] as Element;
      if (isTextField(b)) kept.push([b.id, b.value]);
    }
  }
  renderNow(root);
  for (let i = 0; i < kept.length; i++) {
    const k = kept[i] as [string, string];
    const el = document.getElementById(k[0]);
    if (isTextField(el) && el.value !== k[1]) el.value = k[1];
  }
  if (focus) {
    const el = document.getElementById(focus.id);
    if (isTextField(el) && !el.disabled) {
      try {
        el.focus();
        const n = el.value.length;
        if (typeof el.setSelectionRange === "function" && el.type !== "number") el.setSelectionRange(Math.min(focus.start, n), Math.min(focus.end, n));
        el.scrollTop = focus.top;
      } catch (e) {
        // the box is hidden: nothing to restore
      }
    }
  }
}

/**
 * Whether the view on screen is written with the React view's own markup (drawn by the main
 * stylesheet, scripts/legacy-css.mjs): it brings its own padding, as in the main app.
 */
function mainMarkup(): boolean {
  return !!page || accountOpen || inboxOpen || tab !== "chat";
}

/** Leave whatever header page is open (the section under it shows again). */
function leave(keepPayment?: boolean) {
  // A payment asked for from the plan window (checkout) survives the way to the account page.
  if (accountOpen && !keepPayment) resetBilling(false);
  page = "";
  accountOpen = false;
  inboxOpen = false;
  closeInbox();
  closePopover();
}

function go(to: Tab) {
  leave();
  tab = to;
  if (to === "hist") refreshHistory();
  render();
}

/** The page on screen: while it stays the same, a redraw does not play its entrance again. */
let drawnKey = "";
function viewKey(): string {
  return accountOpen ? "acc-" + (user ? "in" : accountKey()) : inboxOpen ? "inbox" : page === "donate" ? "donate-" + donateKey() : page || tab;
}

function renderNow(root: HTMLElement) {
  let body: string;
  if (accountOpen) body = accountView(ctx);
  else if (inboxOpen) body = inboxView(ctx);
  else if (page === "settings") body = settingsView(ctx);
  else if (page === "donate") body = donateView(ctx);
  else {
    if ((app === "excel" && (tab === "wr" || tab === "tl")) || (tab === "fx" && app !== "excel")) tab = "chat";
    body = tab === "chat" ? viewChat() : tab === "wr" ? writerView(ctx) : tab === "sp" ? reviewView(ctx) : tab === "tr" ? (app === "excel" ? xTranslateView(ctx) : translateView(ctx)) : tab === "tl" ? translitView(ctx)
      : tab === "tpl" ? (app === "excel" ? xtemplatesView(ctx) : templatesView(ctx)) : tab === "fm" ? (app === "excel" ? xformatView(ctx) : formatView(ctx)) : tab === "hist" ? historyView(ctx) : formulasView(ctx);
  }
  // The page is drawn anew; the nav keeps where it was scrolled to (the main app's stays mounted).
  const oldNav = root.querySelector(".ql-nav");
  const navScroll = oldNav ? oldNav.scrollLeft : 0;
  const key = viewKey();
  const still = key === drawnKey && !gateOpen();
  drawnKey = key;
  root.innerHTML = '<div class="ql' + (still ? " ql-still" : "") + '"><div class="ql-head">' + header() + tabs() + '</div><div class="ql-notices">' + noticesHtml(ctx) + '</div><div class="ql-body' + (mainMarkup() ? " flat" : "") + '">' + body + "</div>" + popoverHtml(ctx) + gateView(ctx) + "</div>";
  wrapText(root);
  fitRail(root);
  const nav = root.querySelector(".ql-nav");
  if (nav) nav.scrollLeft = navScroll;
  bind();
  bindNotices(ctx);
  bindPopover(ctx);
  bindGate(ctx);
  ctx.onEach("data-recheck", () => ctx.recheck());
  if (accountOpen) bindAccount(ctx);
  else if (inboxOpen) bindInbox(ctx);
  else if (page === "settings") bindSettings(ctx);
  else if (page === "donate") bindDonate(ctx);
  else if (tab === "wr") bindWriter(ctx);
  else if (tab === "tr" && app === "excel") bindXTranslate(ctx);
  else if (tab === "tr") bindTranslate(ctx);
  else if (tab === "tl") bindTranslit(ctx);
  else if (tab === "sp") bindReview(ctx);
  else if (tab === "tpl" && app === "excel") bindXTemplates(ctx);
  else if (tab === "tpl") bindTemplates(ctx);
  else if (tab === "fm" && app === "excel") bindXFormat(ctx);
  else if (tab === "fm") bindFormat(ctx);
  else if (tab === "hist") bindHistory(ctx);
  else if (tab === "fx") bindFormulas(ctx);
}

// ── actions ───────────────────────────────────────────────────────────────
function setBusy(b: boolean) {
  busy = b;
  const go = document.getElementById("ql-send");
  if (go) go.className = "ql-go" + (canSend() ? " on" : "");
  const btns = document.querySelectorAll(".ql-btn");
  for (let i = 0; i < btns.length; i++) (btns[i] as HTMLButtonElement).disabled = b;
}

/** Pictures attached in this conversation, by file name, for the insert_image action. */
let chatImages: Record<string, string> = {};

/** What an earlier answer did to the document, for the AI's memory of the conversation (ChatView.tsx actionsNote). */
function actionsNote(m: Msg): string {
  if (m.xActions && m.xActions.length) {
    const xt: string[] = [];
    for (let i = 0; i < m.xActions.length; i++) xt.push((m.xActions[i] as ExcelAction).tool);
    let xo = 0;
    if (m.xResults) for (let i = 0; i < m.xResults.length; i++) if ((m.xResults[i] as ExcelActionResult).ok) xo++;
    const xd = m.xResults ? "applied (" + xo + " of " + m.xResults.length + " succeeded)" : "not applied";
    return "\n\n(Workbook actions: " + xt.join(", ") + "; " + xd + (m.undone ? ", then undone by the user (the workbook is back as it was)" : "") + ".)";
  }
  if (!m.actions || !m.actions.length) return "";
  const tools: string[] = [];
  for (let i = 0; i < m.actions.length; i++) tools.push((m.actions[i] as WordAction).tool);
  let ok = 0;
  if (m.results) for (let i = 0; i < m.results.length; i++) if ((m.results[i] as ActionResult).ok) ok++;
  const done = m.results ? "applied (" + ok + " of " + m.results.length + " succeeded)" : "not applied";
  return "\n\n(Proposed document actions: " + tools.join(", ") + "; " + done + ".)";
}

function sendChat() {
  if (busy) return;
  const ta = document.getElementById("ql-q") as HTMLTextAreaElement | null;
  if (ta) draft = ta.value;
  const q = draft.replace(/^\s+|\s+$/g, "");
  if (!q && !files.length) return;
  if (!user) {
    problem = { kind: "signIn" };
    return render();
  }
  problem = null;
  const attached = files;
  // In Word the AI may change the document itself (wordchat.ts), as in the main app.
  const word = app === "word" && typeof Word !== "undefined" && supports("WordApi");
  // In Excel the whole workbook goes, and the AI may change it (xlchat.ts), as in the main app.
  const excel = app === "excel" && typeof Excel !== "undefined" && supports("ExcelApi");
  let withImage = false;
  for (let i = 0; i < attached.length; i++) {
    const f = attached[i] as Att;
    if (f.kind === "image") {
      withImage = true;
      chatImages[f.name] = f.data;
    }
  }
  const go = (context: string, outline: Outline | null, workbook?: Workbook | null) => {
    chat.push({ role: "user", text: q, atts: attached.length ? attached : undefined });
    draft = "";
    files = [];
    busy = true;
    const reply: Msg = { role: "assistant", text: "" };
    const messages: Array<{ role: string; text: string; attachments?: Att[] }> = [];
    const recent = chat.slice(-20);
    for (let i = 0; i < recent.length; i++) {
      const m = recent[i] as Msg;
      // A message of only files still asks something: say what.
      const turn: (typeof messages)[number] = { role: m.role, text: ((m.text || (m.role === "user" ? t("chat.filesOnly") : "")) + actionsNote(m)).slice(0, 8000) };
      if (m.atts && m.atts.length) turn.attachments = m.atts;
      messages.push(turn);
    }
    // The server wants the conversation to start with a user message.
    while (messages.length && (messages[0] as { role: string }).role !== "user") messages.shift();
    const body: { messages: typeof messages; selection?: string; document?: string; word?: boolean; workbook?: Workbook } = { messages };
    if (workbook) body.workbook = workbook;
    else if (word) {
      body.word = true;
      if (outline) body.document = outline.text;
      if (context) body.selection = context.slice(0, 20000);
    } else {
      if (context && ctxMode === "selection") body.selection = context.slice(0, 20000);
      if (context && ctxMode === "document") body.document = context.slice(0, 200000);
    }
    chat.push(reply);
    render();
    scrollEnd();
    const mine = chat;
    abortChat = stream("ai/chat/stream", body, (text) => {
      reply.text = text;
      showStream(text);
    }, (err, res, text) => {
      abortChat = null;
      busy = false;
      if (chat !== mine) return render();
      if (err || !res) {
        // Drop the empty answer and give the question back, so nothing is lost.
        if (!reply.text) {
          chat.pop();
          chat.pop();
          draft = draft || q;
          if (!files.length) files = attached;
        }
        problem = describe(ctx, err);
        return render(); // the box shows draft, which follows the typing
      }
      const msg = res.message as { text?: string } | undefined;
      const answer = reply;
      answer.text = msg && typeof msg.text === "string" ? msg.text : text || "";
      answer.truncated = res.truncated === true;
      const acts = word ? readActions(res.actions) : [];
      const xacts = workbook ? readXlActions(res.actions) : [];
      if (xacts.length) {
        answer.xActions = xacts;
        answer.activeSheet = (workbook as Workbook).activeSheet;
      }
      if (acts.length) {
        answer.actions = acts;
        if (outline) {
          answer.outlineParagraphs = outline.paragraphs;
          answer.outlineTexts = outline.texts;
          answer.outlineTables = outline.tables;
        }
      }
      saveChat(ctx, chatId, chatAt, chat);
      loadUnits();
      // The changes go straight into the document, as in the main app; Ctrl+Z undoes them.
      if (acts.length) runActions(chat.length - 1);
      // In Excel too; an answer that deletes a sheet, which can't be undone, waits for the user on its card.
      else if (xacts.length && !sheetsDeleted(xacts).length) runXl(chat.length - 1);
      else render();
    });
  };
  if (ctxMode === "none") return go("", null);
  if (excel) {
    readWorkbook((w) => {
      if (w && w.sheets.length) return go("", null, w);
      // The workbook couldn't be read: the selected cells as text, as before.
      readText((err, text) => go(err ? "" : (text || ""), null));
    });
    return;
  }
  if (word) {
    // As the main app: the selection alone when it is the context, else the numbered outline
    // (which the AI needs to name paragraphs); a picture always takes the outline.
    readText((err, text) => {
      const sel = !err && text && /\S/.test(text) ? text : "";
      if (ctxMode === "selection" && sel && !withImage) return go(sel, null);
      readOutline(1000000, (o) => go(sel, o && /\S/.test(o.text) ? o : null));
    });
    return;
  }
  if (ctxMode === "document") return readDocument((text) => go(text, null));
  readText((err, text) => go(err ? "" : (text || ""), null));
}

/** Make an answer's document changes (wordchat.ts) and show each one's result on its card. */
function runActions(i: number) {
  const m = chat[i];
  if (!m || !m.actions || !m.actions.length || m.applying) return;
  m.applying = true;
  render();
  applyActions(m.actions, {
    outlineParagraphs: m.outlineParagraphs, outlineTexts: m.outlineTexts, outlineTables: m.outlineTables,
    images: chatImages, tocPlaceholder: t("chat.act.tocPlaceholder"),
  }, (results) => {
    m.applying = false;
    if (results) m.results = results;
    else problem = { kind: "error", text: t("chat.act.err.failed") };
    saveChat(ctx, chatId, chatAt, chat);
    render();
  });
}

/** Make an answer's workbook changes (xlchat.ts); the card shows the results and can undo them. */
function runXl(i: number) {
  const m = chat[i];
  if (!m || !m.xActions || !m.xActions.length || m.applying || m.xResults) return;
  m.applying = true;
  render();
  applyXlActions(m.xActions, { activeSheet: m.activeSheet, images: chatImages }, (results, undo) => {
    m.applying = false;
    m.xResults = results;
    m.undo = undo;
    saveChat(ctx, chatId, chatAt, chat);
    render();
  });
}

function undoXl(i: number) {
  const m = chat[i];
  if (!m || !m.undo || m.undone || m.applying) return;
  m.applying = true;
  render();
  undoXlActions(m.undo, (ok) => {
    m.applying = false;
    if (ok) m.undone = true;
    else problem = { kind: "error", text: t("chat.xa.err.undo") };
    saveChat(ctx, chatId, chatAt, chat);
    render();
  });
}

/** The whole document (Word) or the active sheet's used cells (Excel) as text, for "Whole document". */
function readDocument(done: (text: string) => void) {
  try {
    if (app === "word" && typeof Word !== "undefined" && supports("WordApi")) {
      Word.run((c) => {
        const b = c.document.body;
        b.load("text");
        return c.sync().then(() => done(b.text || ""));
      }).catch(() => done(""));
      return;
    }
    if (app === "excel" && typeof Excel !== "undefined" && supports("ExcelApi")) {
      Excel.run((c) => {
        const r = c.workbook.worksheets.getActiveWorksheet().getUsedRange();
        r.load("values");
        return c.sync().then(() => {
          const rows = (r.values || []) as unknown[][];
          const lines: string[] = [];
          for (let i = 0; i < rows.length && i < 2000; i++) lines.push((rows[i] as unknown[]).join("\t"));
          done(lines.join("\n"));
        });
      }).catch(() => done(""));
      return;
    }
  } catch (e) {
    // fall back to the selection
  }
  readText((err, text) => done(err ? "" : (text || "")));
}

/** Read the picked files into the chat's attachments, as the main app does (files.ts). */
function attachFiles(list: FileList) {
  let pending = list.length;
  const finish = () => {
    pending--;
    if (pending <= 0) render();
  };
  for (let i = 0; i < list.length; i++) {
    const f = list[i] as File;
    if (files.length >= 10) {
      finish();
      continue;
    }
    readFile(f, (err, att) => {
      if (err || !att) problem = { kind: "error", text: t("chat.file." + (err || "unreadable"), { name: f.name }) };
      else files.push(att);
      finish();
    });
  }
}

/** "Copied" / "inserted" on the answer's button, for a moment. */
function noteAnswer(m: Msg, note: "copied" | "inserted") {
  m.note = note;
  renderKeep();
  window.setTimeout(() => {
    if (m.note !== note) return;
    m.note = undefined;
    renderKeep();
  }, 1800);
}

function insertAnswer(i: number) {
  const m = chat[i];
  if (!m) return;
  const done = (err: string | null) => {
    if (!err) return noteAnswer(m, "inserted");
    problem = { kind: "error", text: t("chat.err.insert") };
    renderKeep();
  };
  // Word gets the answer formatted (headings, lists, tables, bold); a cell gets plain text.
  if (app === "excel") writeText(mdToText(m.text), done);
  else writeHtml(mdToWordHtml(m.text), done);
}

function logout(done: () => void) {
  send("POST", "auth/logout", undefined, true, () => undefined);
  stopChat();
  token = null;
  user = null;
  chat = [];
  chatImages = {};
  resetWriter();
  resetTranslate();
  resetGlossary();
  resetReview();
  resetXTranslate();
  resetFormulas();
  resetBilling(true);
  resetTemplates();
  resetXFormat();
  resetXTemplates();
  resetHistory();
  resetInbox();
  resetDonate();
  resetNotices();
  resetAccount();
  chatId = newId();
  done();
}

/** Open a header page (or close it when it is open: back to the chat, as in the main app). */
function openPage(p: "settings" | "donate" | "account" | "inbox") {
  const was = accountOpen ? "account" : inboxOpen ? "inbox" : page;
  leave();
  if (was === p) tab = "chat";
  else if (p === "account") {
    accountOpen = true;
    openAccountPage();
    resetBilling(false);
  } else if (p === "inbox") {
    inboxOpen = true;
    openInbox();
  } else {
    page = p;
    if (p === "donate") openDonate(ctx);
  }
  render();
  scrollPane(0);
}

function bind() {
  on("ql-home", "click", () => go("chat"));
  on("ql-sync", "click", openStatus);
  on("ql-plan", "click", openPlan);
  on("ql-heart", "click", () => openPage("donate"));
  on("ql-gear", "click", () => openPage("settings"));
  on("ql-acc", "click", () => openPage("account"));
  on("ql-bell", "click", () => openPage("inbox"));
  const tabBtns = document.querySelectorAll("[data-tab]");
  for (let i = 0; i < tabBtns.length; i++) {
    (tabBtns[i] as Element).addEventListener("click", function (this: HTMLElement) {
      go(this.getAttribute("data-tab") as Tab);
      scrollPane(0);
    });
  }
  if (tab === "chat" && !page && !accountOpen && !inboxOpen) bindProblem(ctx);
  // the composer
  on("ql-send", "click", sendChat);
  on("ql-q", "keydown", (e) => {
    const k = e as KeyboardEvent;
    if (k.keyCode === 13 && !k.shiftKey) {
      k.preventDefault();
      sendChat();
    }
  });
  const syncGo = () => {
    const ta = document.getElementById("ql-q") as HTMLTextAreaElement | null;
    if (ta) draft = ta.value;
    const go = document.getElementById("ql-send");
    if (go) go.className = "ql-go" + (canSend() ? " on" : "");
  };
  on("ql-q", "input", syncGo);
  on("ql-q", "keyup", syncGo);
  // A paste, cut or drop with the mouse: Internet Explorer does not always send "input" for it.
  const later = () => window.setTimeout(syncGo, 0);
  on("ql-q", "paste", later);
  on("ql-q", "cut", later);
  on("ql-q", "drop", later);
  on("ql-ctx", "click", () => {
    ctxMenu = !ctxMenu;
    render();
  });
  const ctxItems = document.querySelectorAll("[data-ctx]");
  for (let i = 0; i < ctxItems.length; i++) {
    (ctxItems[i] as Element).addEventListener("click", function (this: HTMLElement) {
      ctxMode = this.getAttribute("data-ctx") as CtxMode;
      ctxMenu = false;
      render();
    });
  }
  on("ql-file", "change", function (this: HTMLInputElement) {
    if (this.files && this.files.length) attachFiles(this.files);
  });
  const unfile = document.querySelectorAll("[data-unfile]");
  for (let i = 0; i < unfile.length; i++) {
    (unfile[i] as Element).addEventListener("click", function (this: HTMLElement) {
      files.splice(Number(this.getAttribute("data-unfile")), 1);
      render();
    });
  }
  const ideas = document.querySelectorAll("[data-idea]");
  for (let i = 0; i < ideas.length; i++) {
    (ideas[i] as Element).addEventListener("click", function (this: HTMLElement) {
      // Clicking a suggestion fills the input; nothing is sent automatically (as in the main app).
      draft = t(this.getAttribute("data-idea") || "");
      problem = null;
      render();
      const q = document.getElementById("ql-q") as HTMLTextAreaElement | null;
      if (q) q.focus();
    });
  }
  on("ql-hist", "click", () => go("hist"));
  on("ql-stop", "click", () => {
    stopChat();
    renderKeep();
  });
  on("ql-new", "click", () => {
    stopChat();
    draft = "";
    files = [];
    problem = null;
    chat = [];
    chatImages = {};
    chatId = newId();
    chatAt = Date.now();
    render();
  });
  const ins = document.querySelectorAll("[data-insert]");
  for (let i = 0; i < ins.length; i++) {
    (ins[i] as Element).addEventListener("click", function (this: HTMLElement) {
      insertAnswer(Number(this.getAttribute("data-insert")));
    });
  }
  const xaps = document.querySelectorAll("[data-xapply]");
  for (let i = 0; i < xaps.length; i++) {
    (xaps[i] as Element).addEventListener("click", function (this: HTMLElement) {
      runXl(Number(this.getAttribute("data-xapply")));
    });
  }
  const xuns = document.querySelectorAll("[data-xundo]");
  for (let i = 0; i < xuns.length; i++) {
    (xuns[i] as Element).addEventListener("click", function (this: HTMLElement) {
      undoXl(Number(this.getAttribute("data-xundo")));
    });
  }
  const aps = document.querySelectorAll("[data-apply]");
  for (let i = 0; i < aps.length; i++) {
    (aps[i] as Element).addEventListener("click", function (this: HTMLElement) {
      runActions(Number(this.getAttribute("data-apply")));
    });
  }
  const cps = document.querySelectorAll("[data-copy]");
  for (let i = 0; i < cps.length; i++) {
    (cps[i] as Element).addEventListener("click", function (this: HTMLElement) {
      const m = chat[Number(this.getAttribute("data-copy"))];
      if (m && copyRich(m.text)) noteAnswer(m, "copied");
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
  // PowerPoint 2016 and 2019 open the pane here: they cannot add slides from a template's layouts
  // (PowerPointApi 1.3), which the presentation builder needs. Say where it works instead.
  if (h === "powerpoint") {
    showPowerPointNeeds();
    return;
  }
  // The main app's stylesheet made readable to IE11 (scripts/legacy-css.mjs, next to this script):
  // the sections written with the React views' class names look the same from it. This pane's own
  // rules (ql-*) come after it.
  const head = document.getElementsByTagName("head")[0] || document.documentElement;
  const link = document.createElement("link");
  link.rel = "stylesheet";
  link.href = fontBase().replace(/fonts\/$/, "") + "qalamly-legacy.css?v=" + __CSS_HASH__;
  head.appendChild(link);
  const style = document.createElement("style");
  style.type = "text/css";
  style.appendChild(document.createTextNode(fontFaces() + CSS + CARD_CSS + XL_CARD_CSS + UI_CSS + FORMAT_CSS + BILLING_CSS + ACCOUNT_CSS + INBOX_CSS + DONATE_CSS + SETTINGS_CSS + POPOVER_CSS));
  head.appendChild(style);
  // Auto-convert while typing, if the user left it on (translit.ts): runs whichever section is open.
  syncAutoConvert(ctx);
  // A click outside an open picker menu closes it (ui.ts).
  document.addEventListener("click", (e) => {
    closeMenus(e.target as Element | null, renderKeep);
    closePopoverOutside(e.target as Element | null, renderKeep);
  }, false);
  watchPayments(ctx);
  render();
  ping();
  window.setInterval(ping, 60 * 1000);
  refresh((ok) => {
    restoring = false;
    if (ok) {
      loadUnits();
      pollInbox(ctx);
    }
    renderKeep();
  });
  // The bell and the plan, as in the main app: once a minute while the pane is in view, and at once
  // when it comes back.
  const look = () => {
    if (document.hidden) return;
    pollInbox(ctx);
    tickBilling(ctx);
  };
  window.setInterval(() => tickBilling(ctx), 15 * 1000);
  window.setInterval(look, 60 * 1000);
  document.addEventListener("visibilitychange", look);
  void __APP_VERSION__;
}

const PPT_NEEDS: Record<Lang, { title: string; text: string }> = {
  uz: {
    title: "PowerPoint uçun qalamly",
    text: "Taqdimot yaratiş PowerPoint 2021, Microsoft 365 yoki brauzerdagi PowerPoint Online'da işlaydi. Bu versiya şablon maketlaridan slayd qöşa olmaydi.",
  },
  ru: {
    title: "qalamly для PowerPoint",
    text: "Создание презентаций работает в PowerPoint 2021, Microsoft 365 или PowerPoint Online в браузере. Эта версия не умеет добавлять слайды из макетов шаблона.",
  },
  en: {
    title: "qalamly for PowerPoint",
    text: "Building presentations works in PowerPoint 2021, Microsoft 365 or PowerPoint on the web. This version can't add slides from a template's layouts.",
  },
};

function showPowerPointNeeds() {
  const root = document.getElementById("root");
  if (!root) return;
  const t = PPT_NEEDS[lang] || PPT_NEEDS.en;
  root.innerHTML =
    '<div style="padding:24px 18px;font-family:Segoe UI,Arial,sans-serif;color:#1f2328">' +
    '<div style="width:44px;height:44px;border-radius:12px;background:#c43e1c;color:#fff;font:700 20px Segoe UI,Arial;line-height:44px;text-align:center">P</div>' +
    '<h2 style="margin:14px 0 8px;font-size:19px;font-weight:600">' + esc(t.title) + "</h2>" +
    '<p style="margin:0 0 14px;font-size:13px;line-height:1.5;color:#4b5160">' + esc(t.text) + "</p>" +
    '<a href="https://qalamly.uz" target="_blank" style="display:inline-block;padding:9px 16px;border-radius:999px;background:#0b0b0d;color:#c6f432;font-size:13px;font-weight:600;text-decoration:none">qalamly.uz</a>' +
    "</div>";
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
