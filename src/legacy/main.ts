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
import { en as MAIN_EN } from "../i18n/locales/en";
import { ru as MAIN_RU } from "../i18n/locales/ru";
import { uz as MAIN_UZ } from "../i18n/locales/uz";
import { billingView, bindBilling, resetBilling } from "./billing";
import { ICONS } from "./icons";
import type { ApiErr, Ctx, Done } from "./kit";
import { mdToHtml, mdToText } from "./md";
import { bindFormat, formatView } from "./format";
import { bindXFormat, resetXFormat, xformatView } from "./xformat";
import { bindXTemplates, resetXTemplates, xtemplatesView } from "./xtemplates";
import { bindHistory, historyView, logActivity, newId, refreshHistory, resetHistory, saveChat } from "./history";
import { bindInbox, inboxBadge, inboxView, pollInbox, resetInbox } from "./inbox";
import { bindSpell, resetSpell, spellView } from "./spell";
import { bindTemplates, resetTemplates, templatesView } from "./templates";
import { bindWriter, resetWriter, writerView } from "./writer";
import { applyActions, cardHtml, CARD_CSS, readActions, readOutline, type Outline } from "./wordchat";
import { applyXlActions, readWorkbook, readXlActions, sheetsDeleted, undoXlActions, XL_CARD_CSS, xlCardHtml, type UndoStep, type Workbook } from "./xlchat";
import type { ExcelAction, ExcelActionResult } from "../services/office/excelActions";
import type { ActionResult, WordAction } from "../services/office/wordActions";

declare const __API_BASE__: string;
declare const __APP_VERSION__: string;

// ── polyfills the shared modules need (IE11) ───────────────────────────────
/* eslint-disable no-extend-native */
// formatting/presets.ts
const NUM = Number as unknown as { isFinite?: (v: unknown) => boolean };
if (!NUM.isFinite) NUM.isFinite = (v: unknown) => typeof v === "number" && isFinite(v);
// Array.from, for the main app's Excel templates (src/modules/excelKit/excelTemplates.ts).
const ARR = Array as unknown as { from?: (src: { length: number }, fn?: (v: unknown, i: number) => unknown) => unknown[] };
if (!ARR.from) {
  ARR.from = (src: { length: number }, fn?: (v: unknown, i: number) => unknown) => {
    const out: unknown[] = [];
    const list = src as unknown as Record<number, unknown>;
    for (let i = 0; i < src.length; i++) out.push(fn ? fn(list[i], i) : list[i]);
    return out;
  };
}
// Object.values, for the main app's template search (src/modules/templates/catalog.ts).
const OBJ = Object as unknown as { values?: (o: Record<string, unknown>) => unknown[] };
if (!OBJ.values) {
  OBJ.values = (o: Record<string, unknown>) => {
    const out: unknown[] = [];
    for (const k in o) if (Object.prototype.hasOwnProperty.call(o, k)) out.push(o[k]);
    return out;
  };
}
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
  heroChat1: "Hujjatingiz uçun", heroChat2: "AI yordamçi", heroChat1X: "Jadvallaringiz uçun", heroChat2X: "AI yordamçi",
  heroChatSub: "Savol bering, matn yozdiring yoki tahrirlang — javobni bir bosişda hujjatga qöyasiz.",
  heroChatSubX: "Savol bering yoki ma'lumotni tahlil qildiring — javobni bir bosişda katakka yozasiz.",
  trEyebrow: "Tarjima · 7 til", trTitle: "Matnni", trTitleEm: "tarjima qiling", trSub: "Natijani avval köring — hujjat faqat «Almaştiriş»ni bosganingizda özgaradi.",
  tlEyebrow: "Alifbo · internetsiz", tlTitle: "Yozuvni", tlTitleEm: "bir zumda öğiring", tlSub: "Joriy lotin, yangi lotin va kirill orasida — qat'iy qoidalar asosida, AI'siz.",
  fxEyebrow: "Excel · formula", fxTitle: "Söz bilan", fxTitleEm: "formula", fxSub: "Nimani hisoblaş kerakligini yozing — formulani tayyorlab, katakka yozib beraman.",
  idea1: "Rasmiy uslubda qayta yoz", idea2: "Imlo xatolarini tuzat", idea3: "Qisqaça mazmunini yoz",
  idea1X: "Bu ustunlar nimani bildiradi?", idea2X: "Jamini qaysi formula bilan hisoblayman?", idea3X: "Bu ma'lumotdan xulosa yoz",
  ideas: "Masalan", answer: "Javob",
  lite: "Yengil",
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
  needApi: "Bu bölim uçun Office 2016 yoki yangiroq kerak.",
  xspTitle: "Kataklarni imlo böyiça", xspTitleEm: "tekşiring", xspRun: "Tekşiriş", xspNone: "Xato topilmadi.",
  xspSub: "AI matnli kataklarni öqib, imlo, grammatika va tiniş belgilari xatolarini topadi. Formulalar va raqamlarga tegilmaydi.",
  xNoText: "Tanlangan joyda matnli katak yöq.", xErr: "Excel bilan işlab bölmadi. Qayta urinib köring.",
  xTooMany: "Kataklar juda köp: kiçikroq qismini tanlang.", xUndo: "Qaytariş",
  xUndoNote: "Excel'da plagin özgarişlarini Ctrl+Z qaytarmaydi: «Qaytariş» tugmasidan foydalaning.",
  xDedupe: "{count} ta takroriy qator öçirildi.",
};

const RU: Dict = {
  heroChat1: "AI-помощник", heroChat2: "для документов", heroChat1X: "AI-помощник", heroChat2X: "для таблиц",
  heroChatSub: "Задайте вопрос, попросите написать или отредактировать текст — ответ вставляется в документ одним нажатием.",
  heroChatSubX: "Задайте вопрос или попросите разобрать данные — ответ записывается в ячейку одним нажатием.",
  trEyebrow: "Перевод · 7 языков", trTitle: "Переведите", trTitleEm: "ваш текст", trSub: "Сначала посмотрите результат — документ изменится только по кнопке «Заменить».",
  tlEyebrow: "Алфавит · без интернета", tlTitle: "Меняйте алфавит", tlTitleEm: "мгновенно", tlSub: "Между текущей латиницей, новой латиницей и кириллицей — по строгим правилам, без ИИ.",
  fxEyebrow: "Excel · формула", fxTitle: "Формула", fxTitleEm: "словами", fxSub: "Опишите, что нужно посчитать, — я составлю формулу и запишу её в ячейку.",
  idea1: "Перепиши в официальном стиле", idea2: "Исправь орфографию", idea3: "Напиши краткое содержание",
  idea1X: "Что означают эти столбцы?", idea2X: "Какой формулой посчитать итог?", idea3X: "Сделай вывод по этим данным",
  ideas: "Например", answer: "Ответ",
  lite: "Лайт",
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
  needApi: "Для этого раздела нужен Office 2016 или новее.",
  xspTitle: "Проверьте", xspTitleEm: "орфографию ячеек", xspRun: "Проверить", xspNone: "Ошибок не найдено.",
  xspSub: "ИИ читает текстовые ячейки и находит орфографические, грамматические и пунктуационные ошибки. Формулы и числа не трогает.",
  xNoText: "Там нет ячеек с текстом.", xErr: "Не удалось поработать с Excel. Попробуйте ещё раз.",
  xTooMany: "Слишком много ячеек: выберите часть поменьше.", xUndo: "Отменить",
  xUndoNote: "Ctrl+Z в Excel не отменяет изменения надстройки: используйте кнопку «Отменить».",
  xDedupe: "Удалено повторяющихся строк: {count}.",
};

const EN: Dict = {
  heroChat1: "Your document's", heroChat2: "AI assistant", heroChat1X: "Your spreadsheet's", heroChat2X: "AI assistant",
  heroChatSub: "Ask a question, have text written or edited — put the answer into the document in one click.",
  heroChatSubX: "Ask a question or have your data explained — write the answer into a cell in one click.",
  trEyebrow: "Translate · 7 languages", trTitle: "Translate", trTitleEm: "your text", trSub: "See the result first — the document changes only when you press Replace.",
  tlEyebrow: "Alphabet · offline", tlTitle: "Switch scripts", tlTitleEm: "in an instant", tlSub: "Between current Latin, new Latin and Cyrillic — by strict rules, without AI.",
  fxEyebrow: "Excel · formula", fxTitle: "Formulas", fxTitleEm: "in words", fxSub: "Describe what to calculate — I'll build the formula and write it into the cell.",
  idea1: "Rewrite in a formal style", idea2: "Fix the spelling", idea3: "Write a short summary",
  idea1X: "What do these columns mean?", idea2X: "Which formula gives the total?", idea3X: "Sum up what this data shows",
  ideas: "For example", answer: "Answer",
  lite: "Lite",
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
  needApi: "This section needs Office 2016 or later.",
  xspTitle: "Check the cells'", xspTitleEm: "spelling", xspRun: "Check", xspNone: "No mistakes found.",
  xspSub: "AI reads the text cells and finds spelling, grammar and punctuation mistakes. Formulas and numbers are left alone.",
  xNoText: "There are no text cells there.", xErr: "Could not work with Excel. Please try again.",
  xTooMany: "Too many cells: choose a smaller part.", xUndo: "Undo",
  xUndoNote: "Ctrl+Z in Excel does not undo add-in changes: use the Undo button.",
  xDedupe: "{count} duplicate rows removed.",
};

const DICTS: Record<Lang, Dict> = { uz: UZ, ru: RU, en: EN };
/** The main app's words (src/i18n), for the sections that work like its own. */
const MAIN: Record<Lang, Dict> = { uz: MAIN_UZ as Dict, ru: MAIN_RU as Dict, en: MAIN_EN as Dict };
const LANG_NAMES: Record<Lang, Record<string, string>> = {
  uz: { uz: "Özbek", ru: "Rus", en: "Ingliz", tr: "Turk", de: "Nemis", it: "Italyan", fr: "Fransuz" },
  ru: { uz: "Узбекский", ru: "Русский", en: "Английский", tr: "Турецкий", de: "Немецкий", it: "Итальянский", fr: "Французский" },
  en: { uz: "Uzbek", ru: "Russian", en: "English", tr: "Turkish", de: "German", it: "Italian", fr: "French" },
};
const TR_LANGS = ["uz", "ru", "en", "tr", "de", "it", "fr"];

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

/**
 * A streamed AI call (Server-Sent Events): the text so far goes to onText as it comes, the "done"
 * event's data to done. Internet Explorer gives the response as it grows (readyState 3).
 */
function stream(path: string, body: unknown, onText: (text: string) => void, done: (err: ApiErr | null, data?: Record<string, unknown>, text?: string) => void) {
  let tried = false;
  const go = () => {
    const xhr = new XMLHttpRequest();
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
      if (finished) return;
      finished = true;
      done(err, data, text);
    };
    const parse = () => {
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

function loadUnits() {
  if (!user) return;
  api<{ usage?: { products?: Record<string, { available?: number; free?: { remaining: number; limit: number }; subscription?: { active: boolean; unitsLeft: number } | null }> } }>("GET", "me/subscription", undefined, (err, res) => {
    const p = !err && res && res.usage && res.usage.products ? res.usage.products[app] : null;
    if (!p) return;
    const sub = p.subscription && p.subscription.active ? p.subscription : null;
    plan = { pro: !!sub, units: sub ? sub.unitsLeft : 0, left: p.free ? p.free.remaining : 0, limit: p.free ? p.free.limit : 0 };
    const el = document.getElementById("ql-plan");
    if (el && el.parentNode) {
      const box = document.createElement("span");
      box.innerHTML = planButton();
      const fresh = box.firstChild as HTMLElement;
      el.parentNode.replaceChild(fresh, el);
      fresh.addEventListener("click", openPlan);
    }
  });
}

function openPlan() {
  page = "";
  inboxOpen = false;
  accountOpen = true;
  resetBilling(false);
  render();
}

/** The server's health, for the status pill (the main app's useBackend). */
function ping() {
  const xhr = new XMLHttpRequest();
  xhr.open("GET", __API_BASE__ + "/health?_=" + new Date().getTime(), true);
  xhr.timeout = 15000;
  const done = (ok: boolean) => {
    const was = online;
    online = ok ? "ok" : "off";
    if (was === online) return;
    // Only the status pill changes: redraw it alone, so nothing the user is doing is touched.
    const el = document.getElementById("ql-sync");
    if (el && el.parentNode && page !== "settings") {
      const box = document.createElement("span");
      box.innerHTML = syncButton();
      const fresh = box.firstChild as HTMLElement;
      el.parentNode.replaceChild(fresh, el);
      fresh.addEventListener("click", openSettingsFromSync);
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
    done(r.status === Office.AsyncResultStatus.Succeeded ? null : (r.error ? r.error.message : "?"));
  });
}

function writeHtml(html: string, done: (err: string | null) => void) {
  Office.context.document.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, (r) => {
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
type Tab = "chat" | "wr" | "sp" | "tr" | "tl" | "fx" | "tpl" | "fm" | "hist";
let tab: Tab = "chat";
let accountOpen = false;
let inboxOpen = false;
let authMode: "login" | "signup" = "login";
let notice = "";
interface Msg {
  role: "user" | "assistant"; text: string; files?: string[];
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
/** This app's plan for the header's plan button: free units today, or Pro with its units. */
let plan: { pro: boolean; units: number; left: number; limit: number } | null = null;
let chat: Msg[] = [];
/** The chat's id in the history (backend/src/me/history.ts), and when it began. */
let chatId = newId();
let chatAt = Date.now();
let busy = false;
let lastResult = ""; // translate / translit output in Word
let fxResult: { formula: string; explanation: string } | null = null;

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
  const weights = [400, 600, 800];
  for (let i = 0; i < weights.length; i++) {
    const w = weights[i] as number;
    face("Inter", "inter-latin-" + w + "-normal", w, false, LATIN);
    face("Inter", "inter-latin-ext-" + w + "-normal", w, false, LATIN_EXT);
    face("Inter", "inter-cyrillic-" + w + "-normal", w, false, CYRILLIC);
  }
  face("Space Grotesk", "space-grotesk-latin-600-normal", 600, false, LATIN);
  face("Space Grotesk", "space-grotesk-latin-ext-600-normal", 600, false, LATIN_EXT);
  face("Instrument Serif", "instrument-serif-latin-400-italic", 400, true, LATIN);
  face("Instrument Serif", "instrument-serif-latin-ext-400-italic", 400, true, LATIN_EXT);
  return css;
}

const SANS = "Inter,'Segoe UI',Tahoma,Arial,sans-serif";
const DISPLAY = "'Space Grotesk',Inter,'Segoe UI',sans-serif";
const SERIF = "'Instrument Serif',Georgia,'Times New Roman',serif";
const SHADOW = "0 1px 2px rgba(16,24,40,.04),0 6px 18px rgba(16,24,40,.06)";

const CSS = [
  "html,body{height:100%}",
  "body{margin:0;font-family:" + SANS + ";font-size:14px;line-height:1.45;color:#1f2328;background:#fff;-webkit-font-smoothing:antialiased}",
  "button,input,select,textarea{font-family:" + SANS + "}",
  ".ql-ic{display:inline-block;vertical-align:middle;flex-shrink:0}",
  // header: the main app's .qa-header (Header.tsx): wordmark, status pill, plan button, heart, bell,
  // settings, account. The right padding leaves Office's corner button room.
  ".ql-head{box-shadow:0 1px 0 #e6e8ec}",
  ".ql-top{display:flex;align-items:center;padding:12px 40px 8px 14px}",
  ".ql-brand{flex-shrink:0;margin:0 8px 0 0;padding:4px 4px 4px 0;border:0;background:none;cursor:pointer}",
  ".ql-wm{display:flex;align-items:center;font-size:19px;line-height:1;color:#0b0b0d;white-space:nowrap}",
  ".ql-wm svg{display:block;margin-right:5px;overflow:visible}",
  ".ql-wm .q{font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.32em;letter-spacing:-.01em}",
  ".ql-wm .l{font-weight:800;font-size:1.05em;letter-spacing:-.045em;margin-left:.12em}",
  ".ql-sync{display:flex;flex-shrink:0;align-items:center;height:30px;padding:0 10px;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;font-size:12px;font-weight:600;white-space:nowrap;cursor:pointer}",
  ".ql-sync .ql-ic{margin-right:6px;color:#4f6b00}",
  ".ql-sync .ql-ic.ql-caret{margin:0 0 0 6px;color:#3a3f47;opacity:.7}",
  ".ql-sync.busy{color:#8b919a}.ql-sync.busy .ql-ic{color:#8b919a}",
  ".ql-sync.off{border-color:#f3dfb5;background:#fffaf0;color:#92610e}.ql-sync.off .ql-ic{color:#92610e}",
  ".ql-sp{flex-grow:1;min-width:4px}",
  // plan button: PlanButton.tsx, free (light segment + dark "Subscribe") or Pro (lime chip)
  ".ql-pl{display:flex;flex-shrink:0;align-items:stretch;height:32px;margin:0 8px 0 0;padding:0;overflow:hidden;border:1px solid #e3e3e4;border-radius:999px;background:#fff;font-size:12px;font-weight:700;white-space:nowrap;cursor:pointer;" +
    "box-shadow:0 8px 20px -12px rgba(120,170,0,.9),0 1px 3px -1px rgba(11,11,13,.12)}",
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
  ".ql-heart{position:relative;width:32px;height:32px;margin-right:2px;padding:0;overflow:hidden;border:1px solid #ebebeb;border-radius:50%;background:#fff;background-image:linear-gradient(180deg,#fff,#fbfdf3);cursor:pointer;" +
    "box-shadow:0 6px 16px -10px rgba(120,170,0,.7),0 1px 3px -1px rgba(11,11,13,.12)}",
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
  ".ql-rail{flex:1 1 0px;display:flex;flex-direction:column;align-items:center;min-width:56px;padding:4px 3px 2px;border:0;background:none;color:#3f4550;cursor:pointer}",
  ".ql-rail i{display:block;width:40px;height:34px;border-radius:11px;text-align:center;font-style:normal}",
  ".ql-rail i svg{margin-top:6px}",
  ".ql-rail:hover i{background:#eef0f3}",
  ".ql-rail b{margin-top:4px;font-size:11px;font-weight:500;line-height:1.2;text-align:center;color:#3f4550}",
  ".ql-rail.on i{background:#fff;color:#4f6b00;box-shadow:0 0 0 1px rgba(16,24,40,.08),0 3px 8px rgba(16,24,40,.1)}",
  ".ql-rail.on b{color:#1f2328;font-weight:600}",
  ".ql-body{padding:12px 12px 22px}",
  // narrow panes, as in the main app: the status pill keeps its icon, the plan button its ring and "Subscribe"
  "@media (max-width:520px){.ql-brand{margin-right:6px}.ql-sync{width:31px;padding:0;justify-content:center}.ql-sync .ql-ic{margin:0}.ql-sync-t,.ql-sync .ql-caret{display:none}" +
    ".ql-pl{margin-right:6px}.ql-pl-t{display:none}.ql-pl-seg{padding-right:3px}.ql-pl-seg .ql-ic{margin-right:3px}.ql-ring{margin-right:0}.ql-pl-crown{margin-right:0}}",
  "@media (max-width:420px){.ql-top{padding-left:10px}.ql-wm{font-size:16px}.ql-ibtn{width:30px;margin-left:0}.ql-pl-cta{padding:0 10px 0 8px}}",
  "@media (max-width:360px){.ql-pl-t2{display:none}.ql-pl-cta{padding:0 9px}.ql-pl-cta .ql-ic{margin-right:0}}",
  "@media (max-width:400px){.ql-go{width:38px;padding:0;justify-content:center}.ql-go span{display:none}.ql-go .ql-ic{margin-left:0}}",
  // hero: the soft lime / lilac / peach wash of .tr-head and .hx
  ".ql-hero{position:relative;overflow:hidden;margin-bottom:12px;padding:18px 18px 16px;border:1px solid #ebe8e1;border-radius:22px;" +
    "background-color:#fcfbf8;background-image:radial-gradient(60% 80% at 100% 0%,#eefbc4 0%,rgba(238,251,196,0) 70%),radial-gradient(50% 70% at 0% 100%,#ece7fb 0%,rgba(236,231,251,0) 70%),radial-gradient(40% 60% at 80% 100%,#fbeedd 0%,rgba(251,238,221,0) 70%)}",
  ".ql-hero.c{padding:24px 16px 20px;text-align:center}",
  ".ql-greet{display:inline-block;height:26px;padding:0 11px 0 9px;border:1px solid #e6e3dc;border-radius:999px;background:#fff;background:rgba(255,255,255,.75);color:#4b5160;font-size:12px;font-weight:600;line-height:26px;white-space:nowrap}",
  ".ql-greet .ql-ic{margin:-2px 5px 0 0;color:#4f6b00}",
  ".ql-title{margin:12px 0 6px;font-family:" + DISPLAY + ";font-size:28px;font-weight:600;line-height:1.08;letter-spacing:-.04em;color:#16181d}",
  ".ql-hero.c .ql-title{margin-top:0;font-size:28px}",
  ".ql-title em{padding:0 2px;font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.14em;letter-spacing:-.01em;color:#4f6b00;" +
    "background-image:linear-gradient(#c6f432,#c6f432);background-repeat:no-repeat;background-position:0 88%;background-size:100% 28%}",
  ".ql-hero.c .ql-title em{color:#0b0b0d;background-size:100% 40%}",
  ".ql-word{white-space:nowrap}",
  ".ql-nib{display:inline-block;margin-left:4px;vertical-align:-2px}",
  ".ql-sub{margin:0;font-size:13px;line-height:1.5;color:#6b7280}",
  ".ql-hero.c .ql-sub{margin:12px auto 0;max-width:300px;color:#3a3f47;font-size:13.5px}",
  // cards and fields
  ".ql-card{margin-bottom:12px;padding:10px;border:1px solid #e6e8ec;border-radius:20px;background:#fff;box-shadow:" + SHADOW + "}",
  ".ql-cap{display:block;margin:2px 2px 6px;font-size:10.5px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;color:#8b919a}",
  "label{display:block;margin:10px 2px 5px;font-size:12px;font-weight:600;color:#3a3f47}",
  "input[type=text],input[type=password],select{box-sizing:border-box;width:100%;height:40px;padding:0 11px;border:1px solid #e6e8ec;border-radius:12px;background:#fafbfc;color:#1f2328;font-size:14px}",
  "select{padding:0 6px}",
  "input[type=text]:focus,input[type=password]:focus,select:focus,textarea:focus{outline:0;border-color:#8db310;background:#fff}",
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
  ".ql-hx-t em{display:inline-block;margin:0 -.08em -.14em -.06em;padding:0 .14em .14em .06em;color:#0b0b0d;font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.14em;letter-spacing:-.01em;" +
    "background-image:linear-gradient(#c6f432,#c6f432);background-repeat:no-repeat;background-position:0 82%;background-size:100% 44%}",
  ".ql-hx-nib{display:inline-block;margin-left:.06em;vertical-align:-.08em;transform:rotate(18deg)}",
  ".ql-hx-sub{max-width:320px;margin:14px auto 0;color:#4b5160;font-size:14.5px;line-height:1.55}",
  ".ql-cmp{position:relative;margin-top:20px;padding:1.5px;border-radius:22px;text-align:left;background:#e2ded5;" +
    "background-image:linear-gradient(115deg,#e2ded5 0%,#e2ded5 50%,#e2f98f 62%,#c6f432 72%,#8db310 82%,#e2f98f 92%,#e2ded5 100%);box-shadow:0 1px 2px rgba(15,17,21,.05),0 30px 60px -34px rgba(15,17,21,.42)}",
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
  ".ql-go .ql-ic{margin-left:7px}",
  ".ql-go.on{border-color:#5f6168;background:#0b0b0d;background-image:linear-gradient(160deg,#2c2d31,#0b0b0d);color:#fff;cursor:pointer;box-shadow:0 10px 22px -12px rgba(11,11,13,.65)}",
  ".ql-go.on .ql-ic{color:#c6f432}",
  ".ql-go.on:hover{box-shadow:0 14px 28px -12px rgba(11,11,13,.7),0 0 0 4px rgba(198,244,50,.4)}",
  ".ql-chips{margin-top:16px}",
  ".ql-chip{display:inline-block;margin:0 3px 7px;padding:7px 13px 7px 11px;border:1px solid #e6e3dc;border-radius:999px;background:#fff;background:rgba(255,255,255,.86);color:#2b2f36;font-size:13px;font-weight:500;line-height:1.3;text-align:left;cursor:pointer;box-shadow:0 1px 2px rgba(15,17,21,.04)}",
  ".ql-chip:hover{border-color:#8db310;background:#f4fcdb}",
  ".ql-dot{display:inline-block;width:8px;height:8px;margin-right:8px;border-radius:50%;vertical-align:0;box-shadow:0 0 0 3px rgba(15,17,21,.04)}",
  ".ql-trust{margin:18px 0 0;padding:0;list-style:none;color:#6b7280;font-size:12px}",
  ".ql-trust li{display:inline-block;margin:0 8px 6px}",
  ".ql-trust .ql-ic{margin:-2px 6px 0 0;color:#4f6b00}",
  ".ql-notice{margin-top:10px;padding:10px 12px;border:1px solid #dff58f;border-radius:12px;background:#f4fcdb;color:#4f6b00;font-size:12.5px;font-weight:500;text-align:left}",
  ".ql-notice .ql-ic{margin:-2px 7px 0 0}",
  ".ql-notice .ql-btn.sec{margin:0 0 0 8px;height:26px;line-height:24px}",
  ".ql-chatbar{display:flex;align-items:center;margin:0 0 10px}",
  ".ql-sub-btn{display:inline-block;height:28px;padding:0 8px;border:0;border-radius:6px;background:none;color:#3a3f47;font-size:12.5px;font-weight:500;cursor:pointer}",
  ".ql-sub-btn:hover{background:#eef0f3}",
  ".ql-sub-btn .ql-ic{margin:-2px 6px 0 0}",
  ".ql-check{flex-grow:1;margin:0;font-size:12px;font-weight:500;color:#3a3f47;cursor:pointer}",
  ".ql-check input{margin:0 6px 0 0;vertical-align:-2px}",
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
  ".ql-msgs{margin-bottom:12px}",
  ".ql-msg{margin:0 0 10px;padding:9px 13px;border-radius:16px;white-space:pre-wrap;word-wrap:break-word;line-height:1.5}",
  ".ql-msg.user{margin-left:15%;background:#f4fcdb}",
  ".ql-msg.assistant{margin-right:5%;border:1px solid #e6e8ec;background:#fff}",
  ".ql-msg>b{display:block;margin-bottom:3px;font-size:11px;font-weight:600;color:#8b919a}",
  ".ql-acts{white-space:normal}",
  // results and notices: the main app's .tr-pane.out and .tl-notice
  ".ql-out{margin-top:10px;padding:10px 12px;border:1px solid #dff58f;border-radius:16px;background:#f4fcdb;color:#0b0b0d;white-space:pre-wrap;word-wrap:break-word;max-height:300px;overflow:auto;line-height:1.55}",
  ".ql-code{font-family:Consolas,'Courier New',monospace;font-size:13.5px}",
  ".ql-status{margin-top:10px;font-size:12.5px;line-height:1.45;color:#6b7280}",
  ".ql-status:empty{display:none}",
  ".ql-status.err{padding:9px 11px;border-radius:12px;background:#fef2f2;color:#b91c1c}",
  ".ql-status.ok{padding:9px 11px;border-radius:12px;background:#f4fcdb;color:#4f6b00}",
  ".ql-info{margin:14px 0 12px;padding:10px 12px;border:1px solid #dff58f;border-radius:12px;background:#f4fcdb;color:#4f6b00;font-size:12.5px;line-height:1.45}",
  ".ql-info a{color:#0b0b0d;font-weight:600}",
  ".ql-units{display:inline-block;margin:0 0 12px;padding:3px 10px;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;font-size:12px;font-weight:600}",
  ".ql-units:empty{display:none}",
  ".ql-units .ql-ic{margin:-2px 5px 0 0;color:#4f6b00}",
  // account
  ".ql-h{margin:2px 2px 4px;font-family:" + DISPLAY + ";font-size:22px;font-weight:600;letter-spacing:-.035em;color:#0b0b0d}",
  ".ql-switch{margin:12px 0 0;text-align:center;font-size:12.5px}",
  ".ql-switch a{color:#4f6b00;font-weight:600;cursor:pointer;text-decoration:underline}",
  ".ql-sep{margin:16px 0 4px;text-align:center;color:#8b919a;font-size:12px}",
  ".ql-dev{margin:8px 0;padding:10px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff;font-weight:500}",
  ".ql-dev input{margin-right:6px;vertical-align:middle}",
  ".ql-small{font-size:11.5px;color:#6b7280}",
  // language switch: the main app's segmented control
  ".ql-langs{margin-top:20px;text-align:center}",
  ".ql-seg{display:inline-block;padding:3px;border-radius:10px;background:#eef0f3}",
  ".ql-seg a{display:inline-block;padding:4px 12px;border-radius:7px;color:#8b919a;font-size:12px;font-weight:600;cursor:pointer;text-decoration:none}",
  ".ql-seg a:hover{color:#0b0b0d}",
  ".ql-seg a.on{background:#fff;color:#0b0b0d;box-shadow:0 1px 2px rgba(16,24,40,.08),0 1px 1px rgba(16,24,40,.04)}",
  ".ql-seg-wide{display:block;margin-bottom:4px;text-align:center}",
  ".ql-seg-wide a{display:inline-block;width:48%;box-sizing:border-box;text-align:center}",
  // answers in Markdown (chat, writer)
  ".ql-md{white-space:normal}",
  ".ql-md p{margin:0 0 8px}",
  ".ql-md h1,.ql-md h2,.ql-md h3{margin:10px 0 6px;font-family:" + DISPLAY + ";font-weight:600;letter-spacing:-.02em;color:#0b0b0d}",
  ".ql-md h1{font-size:18px}.ql-md h2{font-size:16px}.ql-md h3{font-size:14.5px}",
  ".ql-md ul,.ql-md ol{margin:0 0 8px;padding-left:20px}",
  ".ql-md li{margin:2px 0}",
  ".ql-md code{padding:1px 4px;border-radius:5px;background:#eef0f3;font-family:Consolas,'Courier New',monospace;font-size:12.5px}",
  ".ql-out.ql-md{white-space:normal}",
  // writer: operation chips and quick phrases
  ".ql-ops{margin:0 0 8px}",
  ".ql-op{display:inline-block;margin:0 4px 6px 0;padding:6px 10px 6px 8px;border:1px solid #e6e8ec;border-radius:11px;background:#fff;color:#2b2f36;font-size:12.5px;font-weight:500;line-height:1.3;cursor:pointer}",
  ".ql-op .ql-ic{margin:-2px 6px 0 0;color:#4f6b00}",
  ".ql-op:hover{border-color:#8db310;background:#f4fcdb}",
  ".ql-op.on{border-color:#0b0b0d;background:#0b0b0d;color:#fff}",
  ".ql-op.on .ql-ic{color:#c6f432}",
  ".ql-quick{margin:8px 0 0}",
  ".ql-chip.sm{margin:0 4px 6px 0;padding:4px 10px;font-size:12px}",
  ".ql-chip.on{border-color:#8db310;background:#f4fcdb;color:#4f6b00}",
  // spelling
  ".ql-bar{height:4px;margin-top:8px;border-radius:4px;background:#eef0f3;overflow:hidden}",
  ".ql-bar i{display:block;height:4px;background:#8db310}",
  ".ql-sum{margin:12px 2px 2px;font-size:13px}",
  ".ql-issues{margin:10px 0 8px;padding:0;list-style:none}",
  ".ql-issue{margin:0 0 8px;padding:10px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff}",
  ".ql-issue.fixed{border-color:#dff58f;background:#f8fdeb}",
  ".ql-issue.skipped,.ql-issue.failed{opacity:.65}",
  ".ql-issue-top{cursor:pointer}",
  ".ql-kind{display:inline-block;margin-right:6px;padding:1px 8px;border-radius:999px;background:#eef0f3;color:#3a3f47;font-size:11px;font-weight:600}",
  ".ql-kind.spelling{background:#fef2f2;color:#b91c1c}",
  ".ql-kind.grammar{background:#ece7fb;color:#5b3fb5}",
  ".ql-kind.punctuation{background:#fbeedd;color:#9a5b13}",
  ".ql-fix{margin-top:6px;font-size:14px;word-wrap:break-word}",
  ".ql-fix s{color:#b91c1c}",
  ".ql-fix b{color:#4f6b00}",
  ".ql-st-fixed{color:#4f6b00}.ql-st-failed{color:#b91c1c}",
  // subscriptions
  ".ql-plan{margin:10px 0;padding:12px;border:1px solid #e6e8ec;border-radius:16px;background:#fafbfc}",
  ".ql-plan.here{border-color:#dff58f;background:#fcfef5}",
  ".ql-plan-top b{margin-left:6px;font-size:14.5px}",
  ".ql-plan-st{margin:8px 0 2px;font-size:13px;color:#3a3f47}",
  ".ql-plan-st.on{color:#4f6b00;font-weight:600}",
  ".ql-pays{margin:6px 0 0;padding:0;list-style:none}",
  ".ql-pays li{display:flex;align-items:flex-start;margin:0 0 8px;font-size:12.5px}",
  ".ql-pays li .ql-ic{margin:2px 8px 0 0}",
  ".ql-pays li.approved .ql-ic{color:#4f6b00}.ql-pays li.rejected .ql-ic{color:#b91c1c}.ql-pays li.pending .ql-ic{color:#9a5b13}",
  ".ql-pay-head{display:flex;align-items:center;margin-bottom:8px}",
  ".ql-pay-head .ql-btn.sec{margin:0 8px 0 0}",
  ".ql-pay-head b{margin-left:6px;font-size:14.5px}",
  ".ql-step{position:relative;margin:12px 0;padding-left:30px}",
  ".ql-step>b{display:block;margin:2px 0 8px}",
  ".ql-step-n{position:absolute;left:0;top:0;width:22px;height:22px;border-radius:50%;background:#0b0b0d;color:#c6f432;font-size:12px;font-weight:700;line-height:22px;text-align:center}",
  ".ql-tier{display:flex;align-items:center;width:100%;box-sizing:border-box;margin:0 0 6px;padding:9px 11px;border:1px solid #e6e8ec;border-radius:12px;background:#fff;color:#1f2328;font-size:13px;text-align:left;cursor:pointer}",
  ".ql-tier>span{flex-grow:1}",
  ".ql-tier .ql-tier-p{flex-grow:0;white-space:nowrap;margin-left:8px;font-size:12px}",
  ".ql-tier.on{border-color:#0b0b0d;box-shadow:0 0 0 1px #0b0b0d}",
  ".ql-paycard{margin:8px 0;padding:12px;border-radius:14px;background:#0b0b0d;color:#fff}",
  ".ql-paycard .ql-small{display:block;color:#c6f432}",
  ".ql-copyline{display:inline-block;margin:4px 0;padding:0;border:0;background:none;color:inherit;font-size:16px;cursor:pointer}",
  ".ql-copyline .ql-ic{margin:-3px 0 0 8px;opacity:.7}",
  ".ql-paysum{margin:8px 0 2px;font-size:13px}",
  ".ql-paysum .ql-copyline{margin-left:8px;color:#0b0b0d}",
  ".ql-file{display:block;position:relative;overflow:hidden;margin:0 0 8px;padding:10px 12px;border:1px dashed #b9bec5;border-radius:12px;background:#fafbfc;font-weight:500;cursor:pointer}",
  ".ql-file .ql-ic{margin:-2px 8px 0 0;color:#4f6b00}",
  ".ql-file.has{border-style:solid;border-color:#8db310;background:#f4fcdb}",
  ".ql-file input{position:absolute;left:0;top:0;width:100%;height:100%;opacity:0;filter:alpha(opacity=0);cursor:pointer}",
  ".ql-done{padding:12px 4px;text-align:center}",
  ".ql-done .ql-ic{color:#4f6b00}",
  ".ql-done h3{margin:8px 0 6px;font-family:" + DISPLAY + ";font-size:18px}",
  ".ql-btn.danger{border-color:#e5484d;color:#b91c1c}",
  // templates
  ".ql-cats{margin-top:8px}",
  ".ql-cats a{display:inline-block;margin:0 4px 4px 0;padding:4px 11px;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;font-size:12px;font-weight:600;cursor:pointer}",
  ".ql-cats a.on{border-color:#0b0b0d;background:#0b0b0d;color:#fff}",
  ".ql-tpl{display:flex;align-items:flex-start;width:100%;box-sizing:border-box;margin:0 0 8px;padding:11px 12px;border:1px solid #e6e8ec;border-radius:16px;background:#fff;color:#1f2328;font-size:13px;text-align:left;cursor:pointer;box-shadow:0 1px 2px rgba(16,24,40,.04)}",
  ".ql-tpl:hover{border-color:#8db310;background:#fcfef5}",
  ".ql-tpl.on{border-color:#8db310;background:#f4fcdb}",
  ".ql-tpl[disabled],.ql-op[disabled]{opacity:.6;cursor:default}",
  ".ql-xnote .ql-status{margin:0 0 6px}",
  ".ql-tpl-ic{flex-shrink:0;width:34px;height:34px;margin-right:10px;border-radius:10px;background:#f4fcdb;color:#4f6b00;text-align:center}",
  ".ql-tpl-ic .ql-ic{margin-top:7px}",
  ".ql-plan-list{margin:8px 0;padding-left:20px}",
  ".ql-plan-list li{margin:0 0 6px}",
  ".ql-live{max-height:220px;font-size:12.5px}",
  ".ql-doc{max-height:420px;background:#fff;border-color:#e6e8ec;color:#1f2328}",
  // formatting
  ".ql-presets{margin-bottom:6px}",
  ".ql-preset{display:flex;align-items:center;width:100%;box-sizing:border-box;margin:0 0 6px;padding:10px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff;color:#1f2328;font-size:13px;text-align:left;cursor:pointer}",
  ".ql-preset .ql-ic{margin-right:10px;color:#4f6b00}",
  ".ql-preset.on{border-color:#0b0b0d;box-shadow:0 0 0 1px #0b0b0d}",
  ".ql-page{margin:4px auto 6px;padding:22px 18px 22px 26px;max-width:260px;min-height:300px;border:1px solid #e6e8ec;background:#fff;box-shadow:0 6px 18px rgba(16,24,40,.08);overflow:hidden}",
  ".ql-page p{color:#1f2328}",
  ".ql-stepper{display:flex;align-items:center;margin:10px 2px 0}",
  ".ql-stepper>.ql-small{flex-grow:1;font-weight:600;color:#3a3f47}",
  ".ql-stepper button{width:30px;height:30px;border:1px solid #e6e8ec;border-radius:9px;background:#fff;font-size:15px;cursor:pointer}",
  ".ql-stepper input{width:58px;height:30px;margin:0 4px;padding:0 4px;border:1px solid #e6e8ec;border-radius:9px;text-align:center;font-size:13px}",
  ".ql-seg a .ql-ic{margin-top:-2px}",
  // history
  ".ql-hist{margin:10px 0 6px;padding:0;list-style:none}",
  ".ql-hist-g{margin:12px 2px 4px;font-size:10.5px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;color:#8b919a}",
  ".ql-hist-i{display:flex;align-items:flex-start;margin:0 0 6px;padding:9px 11px;border:1px solid #e6e8ec;border-radius:12px;background:#fff;cursor:pointer}",
  ".ql-hist-i:hover{border-color:#8db310;background:#fcfef5}",
  ".ql-hist-t{flex-grow:1;min-width:0;margin-right:8px;overflow:hidden;word-wrap:break-word}",
  ".ql-in{background:#fafbfc;border-color:#e6e8ec;max-height:160px}",
  ".ql-empty{padding:18px 8px;text-align:center}",
  // inbox
  ".ql-notes{margin:10px 0 0;padding:0;list-style:none}",
  ".ql-note{margin:0 0 8px;padding:11px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff}",
  ".ql-note.new{border-color:#dff58f;background:#fcfef5}",
  ".ql-note h4{margin:8px 0 4px;font-size:14px}",
  ".ql-note p{margin:0;font-size:13px;color:#3a3f47}",
  ".ql-note.warning .ql-kind{background:#fef2f2;color:#b91c1c}.ql-note.promo .ql-kind{background:#ece7fb;color:#5b3fb5}.ql-note.update .ql-kind{background:#f4fcdb;color:#4f6b00}",
  ".ql-team{margin:12px 2px 6px;color:#3a3f47}",
  ".ql-team .ql-ic{margin:-2px 6px 0 0;color:#4f6b00}",
  ".ql-chatbox{max-height:340px;overflow-y:auto;padding:2px}",
  ".ql-time{display:block;margin-top:3px;font-size:10.5px;color:#8b919a}",
  ".ql-pic{display:block;max-width:100%;border-radius:10px}",
  ".ql-attach{position:relative;overflow:hidden;display:inline-block;width:32px;height:32px;margin:0;border-radius:9px;color:#3a3f47;text-align:center;cursor:pointer}",
  ".ql-attach:hover{background:#eef0f3}",
  ".ql-attach .ql-ic{margin-top:7px}",
  ".ql-attach input{position:absolute;left:0;top:0;width:100%;height:100%;opacity:0;filter:alpha(opacity=0);cursor:pointer}",
  "[data-ibimg]{cursor:pointer;text-decoration:underline}",
  // settings (SettingsView.tsx)
  ".ql-sec{margin:14px 2px 0}",
  ".ql-sec h3{margin:0 0 8px;font-size:12.5px;font-weight:700;color:#3a3f47}",
  ".ql-sec h3 .ql-ic{margin:-2px 6px 0 0;color:#4f6b00}",
  ".ql-lang{display:flex;align-items:center;width:100%;box-sizing:border-box;margin:0 0 6px;padding:10px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff;color:#1f2328;text-align:left;cursor:pointer}",
  ".ql-lang:hover{border-color:#cfd3d9}",
  ".ql-lang.on{border-color:#8db310;background:#fcfef5;box-shadow:0 0 0 1px #8db310}",
  ".ql-lang-code{flex-shrink:0;width:34px;height:34px;margin-right:10px;border-radius:10px;background:#eef0f3;color:#3a3f47;font-size:12px;font-weight:700;line-height:34px;text-align:center}",
  ".ql-lang.on .ql-lang-code{background:#0b0b0d;color:#c6f432}",
  ".ql-lang-t{flex-grow:1}",
  ".ql-lang-t b{display:block;font-size:13.5px}",
  ".ql-lang-t span{font-size:12px;color:#6b7280}",
  ".ql-radio{flex-shrink:0;width:18px;height:18px;border:1.5px solid #cfd3d9;border-radius:50%;text-align:center;color:#0b0b0d}",
  ".ql-lang.on .ql-radio{border-color:#8db310;background:#c6f432}",
  ".ql-radio .ql-ic{margin-top:2px}",
  ".ql-tile{margin:0 0 8px;padding:11px 12px;border:1px solid #e6e8ec;border-radius:14px;background:#fff}",
  ".ql-tile-h{display:flex;align-items:center}",
  ".ql-tile-ic{flex-shrink:0;width:34px;height:34px;margin-right:10px;border-radius:10px;background:#eef3fe;color:#2b6de8;text-align:center}",
  ".ql-tile-ic.x{background:#e8f6ee;color:#21a366}.ql-tile-ic.s{background:#f4fcdb;color:#4f6b00}",
  ".ql-tile-ic .ql-ic{margin-top:7px}",
  ".ql-tile-n{display:block;font-weight:600;font-size:13.5px}",
  ".ql-st-pill{display:inline-block;margin-top:2px;padding:1px 8px;border-radius:999px;background:#f4fcdb;color:#4f6b00;font-size:11.5px;font-weight:600}",
  ".ql-st-pill.off{background:#fffaf0;color:#92610e}.ql-st-pill.busy{background:#eef0f3;color:#8b919a}",
  ".ql-priv{margin:0;padding:0;list-style:none}",
  ".ql-priv li{display:flex;align-items:flex-start;margin:0 0 8px;font-size:13px;color:#3a3f47}",
  ".ql-priv li span{flex-shrink:0;width:28px;height:28px;margin-right:10px;border-radius:9px;background:#f4fcdb;color:#4f6b00;text-align:center}",
  ".ql-priv li span .ql-ic{margin-top:6px}",
  ".ql-about{margin:18px 0 0;padding:16px;border:1px solid #e6e8ec;border-radius:16px;text-align:center}",
  ".ql-about .ql-wm{display:inline-block;font-size:24px}",
  ".ql-about .ql-wm svg{display:inline-block;vertical-align:middle}",
  ".ql-about span{display:block;margin-top:6px;font-size:12px;color:#6b7280}",
  ".ql-about .ql-wm span{display:inline;margin:0;font-size:inherit;color:inherit}",
  // donate (DonateView.tsx)
  ".ql-dn-kick{display:inline-block;padding:3px 10px;border-radius:999px;background:#0b0b0d;color:#c6f432;font-size:11.5px;font-weight:600}",
  ".ql-dn-goal{margin:12px 0 0;padding:12px;border:1px solid #e6e8ec;border-radius:16px;background:#fff}",
  ".ql-dn-goal b{font-family:" + DISPLAY + ";font-size:18px}",
  ".ql-sums{margin:6px 0 4px}",
  ".ql-sum{display:inline-block;width:48%;box-sizing:border-box;margin:0 1% 8px;padding:10px;border:1px solid #e6e8ec;border-radius:14px;background:#fff;color:#1f2328;text-align:left;vertical-align:top;cursor:pointer}",
  ".ql-sum b{display:block;font-family:" + DISPLAY + ";font-size:16px}",
  ".ql-sum span{font-size:11.5px;color:#6b7280}",
  ".ql-sum.on{border-color:#0b0b0d;box-shadow:0 0 0 1px #0b0b0d}",
  ".ql-dn-check{display:block;margin:10px 2px 0;font-size:12.5px;font-weight:500;cursor:pointer}",
  ".ql-dn-check input{margin:0 6px 0 0;vertical-align:-2px}",
].join("\n");

/** A Phosphor icon as inline SVG; `duo` draws the duotone version when there is one. */
function icon(name: string, size: number, duo?: boolean): string {
  const paths = (duo && ICONS[name + "Duo"]) || ICONS[name] || [];
  let h = '<svg class="ql-ic" width="' + size + '" height="' + size + '" viewBox="0 0 256 256" fill="currentColor" aria-hidden="true" focusable="false">';
  for (let i = 0; i < paths.length; i++) {
    const d = paths[i] as string;
    h += d.charAt(0) === "~" ? '<path d="' + d.slice(1) + '" opacity="0.2"/>' : '<path d="' + d + '"/>';
  }
  return h + "</svg>";
}

/** The mascot nib, the same drawing as src/components/Logo.tsx. */
function nib(height: number): string {
  return '<svg height="' + height + '" width="' + Math.round(height * 216 / 366) + '" viewBox="-8 -8 216 366" aria-hidden="true" focusable="false">' +
    '<defs><linearGradient id="ql-nib-' + height + '" x1="0" y1="0" x2="0.4" y2="1"><stop offset="0" stop-color="#2c2d31"/><stop offset="1" stop-color="#0b0b0d"/></linearGradient></defs>' +
    '<path d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 130-64 190-4 8-12 8-16 0C80 280 30 220 12 160 2 120 0 70 4 40 7 22 16 15 30 12z" fill="url(#ql-nib-' + height + ')" stroke="#5f6168" stroke-width="7" stroke-linejoin="round"/>' +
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
  if (plan && plan.pro) {
    return '<button class="ql-pl pro" id="ql-plan" type="button" title="Pro"><span class="ql-pl-crown">' + icon("Crown", 13) + '</span><span class="ql-pl-t">Pro</span>' +
      '<span class="ql-pl-u">' + plan.units + "</span></button>";
  }
  return '<button class="ql-pl" id="ql-plan" type="button" title="' + esc(t("pl.ariaFree")) + '"><span class="ql-pl-seg">' +
    (user && plan ? ring(plan.left, plan.limit) : icon("Sparkle", 13)) + '<span class="ql-pl-t">' + esc(t("pl.free")) + "</span></span>" +
    '<span class="ql-pl-cta">' + icon("Crown", 14) + '<span class="ql-pl-t2">' + esc(t("pl.cta")) + "</span></span></button>";
}

/** The header's server status pill (the main app's useBackend). */
function syncButton(): string {
  const st = online === "ok" ? ["", "CloudCheck", "header.status.connected"] : online === "off" ? [" off", "CloudSlash", "header.status.disconnected"] : [" busy", "CircleNotch", "header.status.checking"];
  return '<button class="ql-sync' + st[0] + '" id="ql-sync" type="button" title="' + esc(t("header.status.details")) + '">' + icon(st[1] as string, 15, true) + "<span class=\"ql-sync-t\">" + esc(t(st[2] as string)) + "</span>" +
    icon("CaretDown", 11).replace('class="ql-ic"', 'class="ql-ic ql-caret"') + "</button>";
}

function openSettingsFromSync() {
  ping();
  openPage("settings");
}

function header(): string {
  const badge = inboxBadge();
  return '<div class="ql-top"><button class="ql-brand" id="ql-home" type="button" title="' + esc(t("nav.chat")) + '"><span class="ql-wm" role="img" aria-label="qalamly">' + nib(24) +
    '<span class="q">qalam</span><span class="l">ly</span></span></button>' +
    syncButton() + '<span class="ql-sp"></span>' + planButton() +
    '<span class="ql-hact"><button class="ql-heart' + (page === "donate" ? " on" : "") + '" id="ql-heart" type="button" title="' + esc(t("nav.donate")) + '"><span><i>' + heart(15) + "</i></span></button>" +
    '<button class="ql-ibtn' + (inboxOpen ? " on" : "") + '" id="ql-bell" type="button" title="' + esc(t("ib.bell")) + '">' + icon("Bell", 20, inboxOpen) + (badge ? "<i>" + badge + "</i>" : "") + "</button>" +
    '<button class="ql-ibtn' + (page === "settings" ? " on" : "") + '" id="ql-gear" type="button" title="' + esc(t("nav.settings")) + '">' + icon("GearSix", 20, page === "settings") + "</button>" +
    '<button class="ql-ibtn' + (accountOpen ? " on" : "") + '" id="ql-acc" type="button" title="' + esc(t("nav.account")) + '">' + icon("UserCircle", 21, accountOpen) + "</button></span></div>";
}

/** A notice above every view (e.g. "signed out on this device"). */
function notes(): string {
  return notice ? '<p class="ql-status err">' + esc(notice) + "</p>" : "";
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

function needLogin(): string {
  return '<div class="ql-card"><p class="ql-sub" style="margin:4px 4px 0">' + esc(t("needLogin")) + "</p>" +
    '<button class="ql-btn wide" id="ql-go-login" type="button">' + icon("SignIn", 18) + esc(t("login")) + "</button></div>";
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
let problem: "" | "signIn" | string = "";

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
    '<input type="file" id="ql-file" multiple accept="image/png,image/jpeg,image/gif,image/webp,application/pdf,.txt,.md,.csv,.json,.xml,.html,.htm"></label>' +
    '<button type="button" class="ql-go' + (canSend() ? " on" : "") + '" id="ql-send" aria-label="' + esc(t("chat.send")) + '"><span>' + esc(t("chat.send")) + "</span>" + icon("ArrowUp", 16) + "</button></div></div></div>";
  if (problem === "signIn") {
    h += '<div class="ql-notice">' + icon("SignIn", 16) + esc(t("chat.signIn")) + '<button class="ql-btn sec" id="ql-go-login" type="button">' + esc(t("chat.signInBtn")) + "</button></div>";
  } else if (problem) {
    h += '<p class="ql-status err">' + esc(problem) + "</p>";
  }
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
    h += '<div class="ql-msg ' + m.role + '">' + (m.role === "assistant" ? '<div class="ql-md">' + mdToHtml(m.text) + "</div>" : esc(m.text));
    if (m.files && m.files.length) h += '<div class="ql-small">' + icon("Paperclip", 12) + " " + esc(m.files.join(", ")) + "</div>";
    if (m.actions && m.actions.length) h += cardHtml(t, esc, icon, m.actions, m.results, !!m.applying || busy, i);
    if (m.xActions && m.xActions.length) h += xlCardHtml(t, esc, icon, { xActions: m.xActions, xResults: m.xResults, undo: m.undo, undone: m.undone, applying: !!m.applying || busy }, i);
    if (m.role === "assistant" && !(m.actions && m.actions.length) && !(m.xActions && m.xActions.length)) {
      h += '<div class="ql-acts"><button class="ql-btn sec" type="button" data-insert="' + i + '">' + icon("ArrowRight", 13) + esc(t(x ? "insertX" : "insert")) + "</button>" +
        '<button class="ql-btn sec" type="button" data-copy="' + i + '">' + icon("Copy", 13) + esc(t("copy")) + "</button></div>";
    }
    h += "</div>";
  }
  return h + "</div>" + composer(true);
}

// ── settings (SettingsView.tsx) ───────────────────────────────────────────
const GREETING: Record<Lang, string> = { uz: "Salom! Qalaysiz?", en: "Hello! How are you?", ru: "Привет! Как дела?" };
const LOCALE_NAMES: Record<Lang, string> = { uz: "Oʻzbekcha", ru: "Русский", en: "English" };

function viewSettings(): string {
  const x = app === "excel";
  let h = '<div class="ql-hero"><span class="ql-greet">' + icon("GearSix", 14, true) + esc(t("set.eyebrow")) + "</span>" +
    '<h2 class="ql-title">' + esc(t("set.title")) + " <em>" + esc(t("set.titleEm")) + "</em> " + esc(t("set.titleEnd")) + "</h2>" +
    '<p class="ql-sub">' + esc(t("set.sub")) + "</p></div>";
  h += '<div class="ql-sec"><h3>' + icon("Globe", 15) + esc(t("set.language")) + "</h3>";
  const list: Lang[] = ["uz", "en", "ru"];
  for (let i = 0; i < list.length; i++) {
    const l = list[i] as Lang;
    h += '<button type="button" class="ql-lang' + (l === lang ? " on" : "") + '" data-lang="' + l + '"><span class="ql-lang-code">' + l.toUpperCase() + "</span>" +
      '<span class="ql-lang-t"><b>' + esc(LOCALE_NAMES[l]) + "</b><span>" + esc(GREETING[l]) + '</span></span><span class="ql-radio">' + (l === lang ? icon("Check", 11) : "") + "</span></button>";
  }
  h += "</div>";
  const srv = online === "ok" ? ["", "set.ok"] : online === "off" ? [" off", "set.unreachable"] : [" busy", "set.checking"];
  h += '<div class="ql-sec"><h3>' + icon("ShieldCheck", 15) + esc(t("set.connection")) + "</h3>" +
    '<div class="ql-tile"><div class="ql-tile-h"><span class="ql-tile-ic' + (x ? " x" : "") + '">' + icon(x ? "MicrosoftExcelLogo" : "MicrosoftWordLogo", 20) + "</span>" +
    '<span><span class="ql-tile-n">' + esc(t(x ? "set.excel" : "set.word")) + '</span><span class="ql-st-pill">' + esc(t("set.ok")) + "</span></span></div></div>" +
    '<div class="ql-tile"><div class="ql-tile-h"><span class="ql-tile-ic s">' + icon("CloudCheck", 20, true) + "</span>" +
    '<span><span class="ql-tile-n">' + esc(t("set.server")) + '</span><span class="ql-st-pill' + srv[0] + '">' + esc(t(srv[1] as string)) + "</span></span></div></div></div>";
  const priv: Array<[string, string]> = [["Key", "set.p.keys"], ["PaperPlaneTilt", "set.p.send"], ["FloppyDiskBack", "set.p.store"], ["Eye", "set.p.confirm"]];
  h += '<div class="ql-sec"><h3>' + icon("LockSimple", 15) + esc(t("set.privacy")) + '</h3><ul class="ql-priv">';
  for (let i = 0; i < priv.length; i++) h += "<li><span>" + icon((priv[i] as [string, string])[0], 16, true) + "</span>" + esc(t((priv[i] as [string, string])[1])) + "</li>";
  h += "</ul></div>";
  return h + '<div class="ql-about"><span class="ql-wm" role="img" aria-label="qalamly">' + nib(28) + '<span class="q">qalam</span><span class="l">ly</span></span>' +
    "<span>" + esc(t("set.addin")) + "</span><span>" + esc(t("set.version")) + " " + esc(__APP_VERSION__) + "</span></div>";
}

// ── donate (DonateView.tsx) ───────────────────────────────────────────────
interface DonateInfo { enabled: boolean; methods: Array<{ id: string; number: string; holder: string }>; presets: number[]; min: number; max: number; receiptMaxMb: number; goal: { amount: number; raised: number; supporters: number } }
let dnInfo: DonateInfo | null = null;
let dnLoading = false;
let dnSum = 0;
let dnStep: "pick" | "pay" | "done" = "pick";
let dnFile: { name: string; data: string } | null = null;
let dnErr = "";

function som(n: number): string {
  return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
}

function loadDonate() {
  if (dnLoading) return;
  dnLoading = true;
  send<DonateInfo>("GET", "donations", undefined, false, (err, res) => {
    dnLoading = false;
    if (!err && res) {
      dnInfo = res;
      if (!dnSum && res.presets && res.presets.length) dnSum = res.presets[Math.min(1, res.presets.length - 1)] as number;
    }
    if (page === "donate") render();
  });
}

function viewDonate(): string {
  let h = '<div class="ql-hero c"><span class="ql-dn-kick">' + esc(t("dn.kicker")) + "</span>" +
    '<h2 class="ql-title" style="margin-top:12px">' + esc(t("dn.title")) + ' <span class="ql-heart-big">' + heart(26) + "</span></h2>" +
    '<p class="ql-sub">' + esc(t("dn.story")) + "</p>";
  const d = dnInfo;
  if (d && d.goal && d.goal.amount > 0) {
    const left = Math.max(0, d.goal.amount - d.goal.raised);
    const pct = Math.min(100, Math.round((d.goal.raised / d.goal.amount) * 100));
    h += '<div class="ql-dn-goal" style="text-align:left"><span class="ql-cap">' + esc(t("dn.goal")) + "</span><b>" + som(d.goal.raised) + "</b> / " + som(d.goal.amount) + " " + esc(t("dn.som")) +
      '<div class="ql-bar"><i style="width:' + pct + '%"></i></div><p class="ql-small" style="margin:6px 0 0">' +
      esc(left > 0 ? t("dn.goalLeft", { left: som(left) }) : t("dn.goalDone")) + " · " + esc(t("dn.helped", { n: d.goal.supporters })) + "</p></div>";
  }
  h += "</div>";
  if (!d) return h + '<p class="ql-status">' + esc(t("set.loading")) + "</p>";
  if (dnStep === "done") {
    return h + '<div class="ql-card ql-done">' + heart(40) + "<h3>" + esc(user && user.name ? t("dn.thanksTitle", { name: user.name }) : t("dn.thanksTitleAnon")) + "</h3>" +
      '<p class="ql-sub">' + esc(t("dn.thanksText")) + '</p><p class="ql-small">' + esc(t("dn.thanksPending")) + "</p></div>";
  }
  if (dnStep === "pay") {
    h += '<div class="ql-card"><button class="ql-btn sec" id="ql-dn-back" type="button" style="margin-top:0">' + icon("ArrowLeft", 13) + esc(t("dn.back")) + "</button>" +
      '<h2 class="ql-h" style="margin-top:10px">' + esc(t("dn.payTitle", { sum: som(dnSum) })) + '</h2><p class="ql-small">' + esc(t("dn.payHint")) + "</p>";
    for (let i = 0; i < d.methods.length; i++) {
      const m = d.methods[i] as { id: string; number: string; holder: string };
      h += '<div class="ql-paycard"><span class="ql-small">' + esc(m.id.toUpperCase()) + '</span><button class="ql-copyline" type="button" data-dncopy="' + esc(m.number) + '">' +
        esc(m.number.replace(/\D/g, "").replace(/(\d{4})(?=\d)/g, "$1 ")) + icon("Copy", 14) + '</button><span class="ql-small">' + esc(t("dn.holder")) + ": " + esc(m.holder) + "</span></div>";
    }
    if (!user) {
      return h + '<p class="ql-notice">' + icon("SignIn", 16) + esc(t("dn.signIn")) + '<button class="ql-btn sec" id="ql-go-login" type="button">' + esc(t("dn.signInBtn")) + "</button></p></div>";
    }
    h += '<label class="ql-file' + (dnFile ? " has" : "") + '">' + icon(dnFile ? "CheckCircle" : "Receipt", 16) + esc(dnFile ? dnFile.name : t("dn.drop")) +
      '<input type="file" id="ql-dn-file" accept="image/png,image/jpeg,image/webp,application/pdf"></label>' +
      '<p class="ql-small">' + esc(dnFile ? t("dn.change") : t("dn.dropSub", { mb: d.receiptMaxMb })) + "</p>" +
      "<label>" + esc(t("dn.name")) + '</label><input type="text" id="ql-dn-name" maxlength="60" placeholder="' + esc(t("dn.namePh")) + '" value="' + esc(user.name || "") + '">' +
      "<label>" + esc(t("dn.message")) + '</label><input type="text" id="ql-dn-msg" maxlength="300" placeholder="' + esc(t("dn.messagePh")) + '">' +
      '<label class="ql-dn-check"><input type="checkbox" id="ql-dn-pub" checked>' + esc(t("dn.public")) + "</label>" +
      '<button class="ql-btn wide" id="ql-dn-send" type="button">' + esc(t("dn.send")) + "</button>" +
      (dnErr ? '<p class="ql-status err">' + esc(dnErr) + "</p>" : "") + '<div class="ql-status" id="ql-st"></div></div>';
    return h;
  }
  h += '<div class="ql-card"><span class="ql-cap">' + esc(t("dn.pick")) + '</span><div class="ql-sums">';
  for (let i = 0; i < d.presets.length; i++) {
    const v = d.presets[i] as number;
    h += '<button type="button" class="ql-sum' + (v === dnSum ? " on" : "") + '" data-dnsum="' + v + '"><b>' + som(v) + " " + esc(t("dn.som")) + "</b><span>" + esc(t("dn.preset." + i)) + "</span></button>";
  }
  h += "</div><label>" + esc(t("dn.custom")) + '</label><input type="text" id="ql-dn-sum" placeholder="' + esc(t("dn.customHint", { min: som(d.min) })) + '">' +
    '<button class="ql-btn wide" id="ql-dn-next" type="button">' + heart(16) + " " + esc(dnSum ? t("dn.next", { sum: som(dnSum) }) : t("dn.nextEmpty")) + "</button>" +
    (dnErr ? '<p class="ql-status err">' + esc(dnErr) + "</p>" : "") +
    '<p class="ql-small" style="margin:10px 2px 0">' + icon("ShieldCheck", 13) + " " + esc(t("dn.safe")) + "</p></div>";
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
  const h = hero("Translate", "trEyebrow", "trTitle", "trTitleEm", "trSub");
  if (!user) return h + needLogin();
  return h + '<div class="ql-card"><span class="ql-cap">' + esc(t("trTo")) + '</span><select id="ql-trto">' + langOptions(trTarget) + "</select>" +
    '<button class="ql-btn wide" id="ql-tr" type="button">' + icon("Translate", 18) + esc(t(app === "excel" ? "trRunX" : "trRun")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div><div id="ql-res"></div></div>';
}

let tlTarget: Script = "new";
function viewTl(): string {
  const opt = (v: Script, k: string) => '<option value="' + v + '"' + (tlTarget === v ? " selected" : "") + ">" + esc(t(k)) + "</option>";
  return hero("TextAa", "tlEyebrow", "tlTitle", "tlTitleEm", "tlSub") +
    '<div class="ql-card"><span class="ql-cap">' + esc(t("tlTo")) + '</span><select id="ql-tlto">' + opt("old", "tlOld") + opt("new", "tlNew") + opt("cyr", "tlCyr") + "</select>" +
    '<button class="ql-btn wide" id="ql-tl" type="button">' + icon("TextAa", 18) + esc(t(app === "excel" ? "tlRunX" : "tlRun")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div><div id="ql-res"></div></div>' +
    '<p class="ql-sub" style="padding:0 4px">' + esc(t("tlNote")) + "</p>";
}

function viewFx(): string {
  const h = hero("Function", "fxEyebrow", "fxTitle", "fxTitleEm", "fxSub");
  if (!user) return h + needLogin();
  let c = '<div class="ql-card"><textarea id="ql-fxq" placeholder="' + esc(t("fxHint")) + '"></textarea>' +
    '<button class="ql-btn wide" id="ql-fx" type="button">' + icon("Function", 18) + esc(t("fxRun")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div>';
  if (fxResult) {
    c += '<div class="ql-out ql-code">' + esc(fxResult.formula) + "</div>" +
      (fxResult.explanation ? '<p class="ql-status">' + esc(fxResult.explanation) + "</p>" : "") +
      '<button class="ql-btn sec" id="ql-fxw" type="button">' + icon("ArrowRight", 13) + esc(t("fxWrite")) + "</button>" +
      '<button class="ql-btn sec" id="ql-fxc" type="button">' + icon("Copy", 13) + esc(t("copy")) + "</button>";
  }
  return h + c + "</div>";
}

let tg: { id: string; botUrl: string; phone: string; timer: number | null; expired: boolean; verified: boolean } | null = null;

function viewAccount(): string {
  if (user) {
    return '<div class="ql-card"><h2 class="ql-h">' + esc(user.name || t("account")) + '</h2><p class="ql-sub" style="margin:0 2px">' + esc(user.email || user.phone || "") + "</p>" +
      '<button class="ql-btn sec" id="ql-back" type="button">' + icon("ArrowLeft", 13) + esc(t("nav.back")) + "</button>" +
      '<button class="ql-btn sec" id="ql-logout" type="button">' + icon("SignOut", 13) + esc(t("logout")) + "</button></div>" + billingView(ctx);
  }
  if (tg) {
    let h = '<div class="ql-card"><p class="ql-sub" style="margin:2px">' + esc(t("tgWait")) + "</p>" +
      '<a class="ql-btn wide" href="' + esc(tg.botUrl) + '" target="_blank">' + icon("PaperPlaneRight", 18) + esc(t("tgOpen")) + "</a>" +
      "<label>" + esc(t("tgCode")) + '</label><input type="text" id="ql-tgcode" maxlength="6">' +
      '<button class="ql-btn wide" id="ql-tgv" type="button">' + esc(t("tgVerify")) + "</button>";
    if (tg.expired) h += '<p class="ql-status err">' + esc(t("tgExpired")) + "</p>";
    return h + '<div class="ql-status" id="ql-st"></div><p class="ql-switch"><a id="ql-tgback">←</a></p></div>';
  }
  const signup = authMode === "signup";
  return '<div class="ql-card"><h2 class="ql-h">' + esc(t(signup ? "signup" : "login")) + "</h2>" +
    "<label>" + esc(t("loginField")) + '</label><input type="text" id="ql-login" autocomplete="username">' +
    "<label>" + esc(t("password")) + '</label><input type="password" id="ql-pass" autocomplete="' + (signup ? "new-password" : "current-password") + '">' +
    (signup ? "<label>" + esc(t("name")) + '</label><input type="text" id="ql-name">' : "") +
    '<button class="ql-btn wide" id="ql-auth" type="button">' + icon("SignIn", 18) + esc(t(signup ? "submitSignup" : "submitLogin")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div>' +
    '<div class="ql-sep">' + esc(t("orTelegram")) + "</div>" +
    "<label>" + esc(t("phone")) + '</label><input type="text" id="ql-phone" placeholder="+998 90 123 45 67">' +
    '<button class="ql-btn sec wide" id="ql-tg" type="button">' + icon("PaperPlaneRight", 14) + esc(t("viaTelegram")) + "</button>" +
    '<p class="ql-switch"><a id="ql-mode">' + esc(t(signup ? "login" : "signup")) + "</a></p></div>";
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
  let h = '<div class="ql-card"><h2 class="ql-h">' + esc(t("devTitle")) + '</h2><p class="ql-sub" style="margin:0 2px">' + esc(deviceLimit.message || t("devText")) + "</p>";
  for (let i = 0; i < deviceLimit.devices.length; i++) {
    const d = deviceLimit.devices[i] as (typeof deviceLimit.devices)[number];
    const what = [d.app === "excel" ? "Excel" : d.app === "word" ? "Word" : "", d.platform || "", d.os || "", d.browser || ""].join(" ").replace(/\s+/g, " ");
    h += '<label class="ql-dev"><input type="checkbox" name="ql-dev" value="' + esc(d.id) + '"' + (i < deviceLimit.remove ? " checked" : "") + ">" + esc(what) +
      '<br><span class="ql-small">' + esc(t("devLast", { d: (d.lastUsedAt || "").slice(0, 10) })) + "</span></label>";
  }
  if (deviceLimit.swaps && deviceLimit.swaps.max) h += '<p class="ql-small">' + esc(t("devSwaps", { u: deviceLimit.swaps.used, m: deviceLimit.swaps.max })) + "</p>";
  return h + '<button class="ql-btn wide" id="ql-claim" type="button">' + esc(t("devRemove")) + '</button><div class="ql-status" id="ql-st"></div></div>';
}

/** What the sections in their own files get (kit.ts). */
const ctx: Ctx = {
  t,
  lang: () => lang,
  app: () => app,
  signedIn: () => !!user,
  api,
  errorText,
  stream,
  goTab: (name) => {
    tab = name as Tab;
    accountOpen = false;
    inboxOpen = false;
    render();
  },
  openChat: (id, createdAt, messages) => {
    chat = messages.slice();
    chatImages = {};
    chatId = id;
    chatAt = createdAt;
    tab = "chat";
    render();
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
  openAccount: () => {
    accountOpen = true;
    render();
  },
  isBusy: () => busy,
  setBusy,
  esc,
  icon,
  hero,
  needLogin,
  status,
  copyText,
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

function renderNow(root: HTMLElement) {
  let body: string;
  if (deviceLimit) body = notes() + viewDevices();
  else if (accountOpen) body = notes() + viewAccount();
  else if (inboxOpen) body = inboxView(ctx);
  else if (page === "settings") body = viewSettings();
  else if (page === "donate") body = viewDonate();
  else {
    if ((app === "excel" && (tab === "wr" || tab === "tl")) || (tab === "fx" && app !== "excel")) tab = "chat";
    body = notes() + (tab === "chat" ? viewChat() : tab === "wr" ? writerView(ctx) : tab === "sp" ? spellView(ctx) : tab === "tr" ? viewTr() : tab === "tl" ? viewTl()
      : tab === "tpl" ? (app === "excel" ? xtemplatesView(ctx) : templatesView(ctx)) : tab === "fm" ? (app === "excel" ? xformatView(ctx) : formatView(ctx)) : tab === "hist" ? historyView(ctx) : viewFx());
  }
  root.innerHTML = '<div class="ql"><div class="ql-head">' + header() + (deviceLimit ? "" : tabs()) + '</div><div class="ql-body">' + body + "</div></div>";
  bind();
  if (accountOpen && user) bindBilling(ctx);
  else if (accountOpen || page) return;
  else if (inboxOpen) bindInbox(ctx);
  else if (tab === "wr") bindWriter(ctx);
  else if (tab === "sp") bindSpell(ctx);
  else if (tab === "tpl" && app === "excel") bindXTemplates(ctx);
  else if (tab === "tpl") bindTemplates(ctx);
  else if (tab === "fm" && app === "excel") bindXFormat(ctx);
  else if (tab === "fm") bindFormat(ctx);
  else if (tab === "hist") bindHistory(ctx);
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
    problem = "signIn";
    return render();
  }
  problem = "";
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
    chat.push({ role: "user", text: q, files: attached.length ? attached.map((f) => f.name) : undefined });
    draft = "";
    files = [];
    busy = true;
    render();
    status("ql-st", t("thinking"));
    // Earlier turns go as text; this turn carries its files.
    const messages: Array<{ role: string; text: string; attachments?: Att[] }> = [];
    const recent = chat.slice(-20);
    for (let i = 0; i < recent.length; i++) {
      const m = recent[i] as Msg;
      messages.push({ role: m.role, text: ((m.text || (m.files ? m.files.join(", ") : "")) + actionsNote(m)).slice(0, 8000) });
    }
    if (attached.length) (messages[messages.length - 1] as { attachments?: Att[] }).attachments = attached;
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
    api<{ message?: { text?: string }; actions?: unknown }>("POST", "ai/chat", body, (err, res) => {
      busy = false;
      if (err || !res || !res.message) {
        chat.pop();
        draft = q;
        files = attached;
        problem = err ? errorText(err) : t("chat.err.generic");
        return render();
      }
      const answer: Msg = { role: "assistant", text: String(res.message.text || "") };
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
      chat.push(answer);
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
    else problem = t("chat.act.err.failed");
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
    else problem = t("chat.xa.err.undo");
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

const TEXT_EXT = /\.(txt|md|csv|json|xml|html?|log|tsv)$/i;
const IMAGE_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" };

/** Read the picked files into the chat's attachments: images and PDFs as base64, text as text. */
function attachFiles(list: FileList) {
  let pending = list.length;
  const finish = () => {
    pending--;
    if (pending <= 0) render();
  };
  for (let i = 0; i < list.length; i++) {
    const f = list[i] as File;
    const ext = (f.name.split(".").pop() || "").toLowerCase();
    if (files.length >= 10 || f.size > 20 * 1024 * 1024) {
      finish();
      continue;
    }
    const reader = new FileReader();
    if (TEXT_EXT.test(f.name)) {
      reader.onload = () => {
        const text = String(reader.result || "").slice(0, 120000);
        if (/\S/.test(text)) files.push({ kind: "text", name: f.name, text });
        finish();
      };
      reader.onerror = finish;
      reader.readAsText(f);
      continue;
    }
    const mediaType = IMAGE_TYPES[ext];
    if (!mediaType && ext !== "pdf") {
      finish();
      continue;
    }
    reader.onload = () => {
      const url = String(reader.result || "");
      const data = url.slice(url.indexOf(",") + 1);
      if (data) files.push(mediaType ? { kind: "image", name: f.name, mediaType, data } : { kind: "pdf", name: f.name, data });
      finish();
    };
    reader.onerror = finish;
    reader.readAsDataURL(f);
  }
}

function insertAnswer(i: number) {
  const m = chat[i];
  if (!m) return;
  const done = (err: string | null) => status("ql-st", err ? t("errOffice", { m: err }) : t(app === "excel" ? "insertedX" : "inserted"), err ? "err" : "ok");
  // Word gets the answer formatted (headings, lists, bold); a cell gets plain text.
  if (app === "excel") writeText(mdToText(m.text), done);
  else writeHtml(mdToHtml(m.text), done);
}

function showResult(text: string, kind: "tr" | "tl") {
  lastResult = text;
  const res = $("ql-res");
  res.innerHTML = '<div class="ql-out">' + esc(text) + "</div>" +
    '<button class="ql-btn sec" id="ql-rep" type="button">' + icon("ArrowRight", 13) + esc(t("replace")) + "</button>" +
    '<button class="ql-btn sec" id="ql-cp" type="button">' + icon("Copy", 13) + esc(t("copy")) + "</button>";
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
        logActivity(ctx, "cellsTranslate", "auto \u2192 " + trTarget, texts.join("\n"), res.translations.join("\n"));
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
      logActivity(ctx, "translate", "auto \u2192 " + trTarget, text, res.translations[0] || "");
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
    const out = toScript(text, tlTarget);
    showResult(out, "tl");
    logActivity(ctx, "translit", detectScript(text) + " \u2192 " + tlTarget, text, out);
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
      logActivity(ctx, "formula", q.slice(0, 80), q, res.formula, res.explanation || "");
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
  plan = null;
  chat = [];
  chatImages = {};
  accountOpen = false;
  resetWriter();
  resetSpell();
  resetBilling(true);
  resetTemplates();
  resetXFormat();
  resetXTemplates();
  resetHistory();
  resetInbox();
  inboxOpen = false;
  chatId = newId();
  render();
}

/** Open a header page (settings, donate), or close it when it is open. */
function openPage(p: "settings" | "donate") {
  page = page === p ? "" : p;
  accountOpen = false;
  inboxOpen = false;
  dnErr = "";
  if (page === "donate") {
    dnStep = "pick";
    loadDonate();
  }
  render();
}

function bind() {
  on("ql-home", "click", () => {
    page = "";
    accountOpen = false;
    inboxOpen = false;
    tab = "chat";
    render();
  });
  on("ql-sync", "click", openSettingsFromSync);
  on("ql-plan", "click", openPlan);
  on("ql-heart", "click", () => openPage("donate"));
  on("ql-gear", "click", () => openPage("settings"));
  on("ql-acc", "click", () => {
    accountOpen = !accountOpen;
    inboxOpen = false;
    page = "";
    resetBilling(false);
    render();
  });
  on("ql-bell", "click", () => {
    inboxOpen = !inboxOpen;
    accountOpen = false;
    page = "";
    render();
  });
  const tabBtns = document.querySelectorAll("[data-tab]");
  for (let i = 0; i < tabBtns.length; i++) {
    (tabBtns[i] as Element).addEventListener("click", function (this: HTMLElement) {
      tab = this.getAttribute("data-tab") as Tab;
      page = "";
      accountOpen = false;
      inboxOpen = false;
      if (tab === "hist") refreshHistory();
      render();
    });
  }
  on("ql-go-login", "click", () => {
    problem = "";
    page = "";
    accountOpen = true;
    render();
  });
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
      problem = "";
      render();
      const q = document.getElementById("ql-q") as HTMLTextAreaElement | null;
      if (q) q.focus();
    });
  }
  on("ql-hist", "click", () => {
    tab = "hist";
    refreshHistory();
    render();
  });
  bindDonate();
  on("ql-new", "click", () => {
    problem = "";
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
      if (m) status("ql-st", copyText(mdToText(m.text)) ? t("copied") : t("errGeneric"), "ok");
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

function bindDonate() {
  const sums = document.querySelectorAll("[data-dnsum]");
  for (let i = 0; i < sums.length; i++) {
    (sums[i] as Element).addEventListener("click", function (this: HTMLElement) {
      dnSum = Number(this.getAttribute("data-dnsum")) || 0;
      dnErr = "";
      render();
    });
  }
  on("ql-dn-sum", "keyup", function (this: HTMLInputElement) {
    const n = Number(this.value.replace(/\D/g, ""));
    if (n > 0) {
      dnSum = n;
      const next = document.getElementById("ql-dn-next");
      if (next) next.innerHTML = heart(16) + " " + esc(t("dn.next", { sum: som(n) }));
    }
  });
  on("ql-dn-next", "click", () => {
    const d = dnInfo;
    if (!d) return;
    if (!dnSum || dnSum < d.min || dnSum > d.max) {
      dnErr = t("dn.minErr", { min: som(d.min), max: som(d.max) });
      return render();
    }
    dnErr = "";
    dnStep = "pay";
    render();
  });
  on("ql-dn-back", "click", () => {
    dnStep = "pick";
    dnErr = "";
    render();
  });
  const copies = document.querySelectorAll("[data-dncopy]");
  for (let i = 0; i < copies.length; i++) {
    (copies[i] as Element).addEventListener("click", function (this: HTMLElement) {
      copyText(this.getAttribute("data-dncopy") || "");
      status("ql-st", t("dn.copied"), "ok");
    });
  }
  on("ql-dn-file", "change", function (this: HTMLInputElement) {
    const f = this.files && this.files[0];
    if (!f || !dnInfo) return;
    if (f.size > dnInfo.receiptMaxMb * 1024 * 1024) {
      dnErr = t("dn.tooBig", { mb: dnInfo.receiptMaxMb });
      return render();
    }
    const reader = new FileReader();
    reader.onload = () => {
      const url = String(reader.result || "");
      dnFile = { name: f.name, data: url.slice(url.indexOf(",") + 1) };
      dnErr = "";
      render();
    };
    reader.readAsDataURL(f);
  });
  on("ql-dn-send", "click", () => {
    const d = dnInfo;
    if (!d || busy) return;
    if (!dnFile) {
      dnErr = t("dn.needReceipt");
      return render();
    }
    const name = val("ql-dn-name").replace(/^\s+|\s+$/g, "");
    const message = val("ql-dn-msg").replace(/^\s+|\s+$/g, "");
    const body: { amount: number; method: string; name?: string; message?: string; public: boolean; receipt: { data: string } } = {
      amount: dnSum, method: d.methods.length ? (d.methods[0] as { id: string }).id : "", public: ($("ql-dn-pub") as HTMLInputElement).checked, receipt: { data: dnFile.data },
    };
    if (name) body.name = name;
    if (message) body.message = message;
    setBusy(true);
    status("ql-st", t("dn.sending"));
    api("POST", "donations", body, (err) => {
      setBusy(false);
      if (err) {
        dnErr = err.message || t("dn.sendErr");
        return render();
      }
      dnFile = null;
      dnStep = "done";
      render();
    });
  });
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
  style.appendChild(document.createTextNode(fontFaces() + CSS + CARD_CSS + XL_CARD_CSS));
  (document.getElementsByTagName("head")[0] || document.documentElement).appendChild(style);
  render();
  ping();
  window.setInterval(ping, 60 * 1000);
  refresh((ok) => {
    if (ok) {
      loadUnits();
      pollInbox(ctx);
    }
    renderKeep();
  });
  // The bell: a look at the inbox every five minutes.
  window.setInterval(() => pollInbox(ctx), 5 * 60 * 1000);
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
