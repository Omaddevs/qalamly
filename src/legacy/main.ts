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

declare const __API_BASE__: string;
declare const __APP_VERSION__: string;

// ── polyfills alifbo.ts needs ─────────────────────────────────────────────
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
  liteNote: "Office 2016/2019 uçun versiya. Çatning agent amallari (hujjatni AI özi tahrirlaşi) hozirça Microsoft 365, Office 2021+ yoki brauzerdagi Word/Excel'da.",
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
  liteNote: "Версия для Office 2016/2019. Действия агента в чате (AI сам правит документ) пока — в Microsoft 365, Office 2021+ или Word/Excel в браузере.",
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
  liteNote: "The version for Office 2016/2019. The chat's agent actions (the AI editing the document itself) are for now in Microsoft 365, Office 2021+ or Word/Excel on the web.",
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

let units: number | null = null;
function loadUnits() {
  if (!user) return;
  api<{ usage?: { products?: Record<string, { available?: number }> } }>("GET", "me/subscription", undefined, (err, res) => {
    const p = !err && res && res.usage && res.usage.products ? res.usage.products[app] : null;
    units = p && typeof p.available === "number" ? p.available : null;
    const el = document.getElementById("ql-units");
    if (el) el.innerHTML = units === null ? "" : icon("Sparkle", 13) + esc(t("units", { n: units }));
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
interface Msg { role: "user" | "assistant"; text: string }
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
  "body{margin:0;font-family:" + SANS + ";font-size:13.5px;line-height:1.45;color:#1f2328;background:#f7f8fa;-webkit-font-smoothing:antialiased}",
  "button,input,select,textarea{font-family:" + SANS + "}",
  ".ql-ic{display:inline-block;vertical-align:middle;flex-shrink:0}",
  // header: wordmark, lite pill, account pill. The right padding leaves Office's corner button room.
  ".ql-top{display:flex;align-items:center;padding:12px 40px 8px 14px}",
  ".ql-wm{display:flex;align-items:center;font-size:19px;line-height:1;color:#0b0b0d;white-space:nowrap}",
  ".ql-wm svg{display:block;margin-right:5px;overflow:visible}",
  ".ql-wm .q{font-family:" + SERIF + ";font-style:italic;font-weight:400;font-size:1.32em;letter-spacing:-.01em}",
  ".ql-wm .l{font-weight:800;font-size:1.05em;letter-spacing:-.045em;margin-left:.12em}",
  ".ql-badge{overflow:hidden;min-width:0;text-overflow:ellipsis;margin-left:8px;padding:3px 8px;border-radius:999px;background:#0b0b0d;color:#c6f432;font-size:10.5px;font-weight:600;line-height:1.2;white-space:nowrap}",
  ".ql-sp{flex-grow:1;min-width:4px}",
  ".ql-acc{display:flex;flex-shrink:0;align-items:center;max-width:42%;height:30px;padding:0 10px 0 8px;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;font-size:12.5px;font-weight:600;cursor:pointer;box-shadow:0 1px 2px rgba(16,24,40,.04)}",
  ".ql-acc:hover{background:#eef0f3}",
  ".ql-acc .ql-ic{margin-right:6px;color:#4f6b00}",
  ".ql-acc span{overflow:hidden;white-space:nowrap;text-overflow:ellipsis}",
  ".ql-acc.in{border-color:#0b0b0d;background:#0b0b0d;color:#fff}",
  ".ql-acc.in .ql-ic{color:#c6f432}",
  // navigation: the main app's icon rail
  ".ql-nav{display:flex;padding:2px 6px 8px;border-bottom:1px solid #e6e8ec}",
  ".ql-rail{flex:1 1 0px;display:flex;flex-direction:column;align-items:center;padding:2px;border:0;background:none;color:#3a3f47;cursor:pointer}",
  ".ql-rail i{display:block;width:40px;height:34px;border-radius:11px;text-align:center;font-style:normal}",
  ".ql-rail i svg{margin-top:6px}",
  ".ql-rail:hover i{background:#eef0f3}",
  ".ql-rail b{margin-top:3px;font-size:11px;font-weight:400;line-height:1.2;text-align:center;color:#3a3f47}",
  ".ql-rail.on i{background:#fff;color:#4f6b00;box-shadow:0 0 0 1px rgba(16,24,40,.08),0 3px 8px rgba(16,24,40,.1)}",
  ".ql-rail.on b{color:#1f2328;font-weight:600}",
  ".ql-body{padding:14px 14px 22px}",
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
  ".ql-composer{padding:2px;border-radius:22px;background:#e2ded5;background-image:linear-gradient(135deg,#e2ded5 0%,#e2ded5 45%,#c6f432 75%,#e2f98f 100%);box-shadow:0 1px 2px rgba(15,17,21,.05),0 24px 48px -30px rgba(15,17,21,.42)}",
  ".ql-composer-in{padding:6px 8px 8px;border-radius:20px;background:#fff}",
  ".ql-composer textarea{border:0;border-radius:12px;padding:8px 6px;min-height:70px;font-size:14.5px}",
  ".ql-tools{display:flex;align-items:center;margin:0 2px;padding-top:8px;border-top:1px solid #f1efea}",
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
  // ideas under the composer: the main app's .hx-chip
  ".ql-ideas{margin:12px 0 4px;text-align:center}",
  ".ql-chip{display:inline-block;margin:0 3px 7px;padding:6px 13px 6px 11px;border:1px solid #e6e3dc;border-radius:999px;background:#fff;color:#2b2f36;font-size:12.5px;font-weight:500;line-height:1.3;cursor:pointer;box-shadow:0 1px 2px rgba(15,17,21,.04)}",
  ".ql-chip:hover{border-color:#8db310;background:#f4fcdb}",
  ".ql-dot{display:inline-block;width:8px;height:8px;margin-right:7px;border-radius:50%;vertical-align:0}",
  // chat
  ".ql-msgs{margin-bottom:12px}",
  ".ql-msg{margin:0 0 10px;padding:9px 13px;border-radius:16px;white-space:pre-wrap;word-wrap:break-word;line-height:1.5}",
  ".ql-msg.user{margin-left:15%;background:#f4fcdb}",
  ".ql-msg.assistant{margin-right:5%;border:1px solid #e6e8ec;background:#fff}",
  ".ql-msg b{display:block;margin-bottom:3px;font-size:11px;font-weight:600;color:#8b919a}",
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
  // eight sections fit a narrow pane: the rail scrolls sideways when it must
  ".ql-nav{overflow-x:auto;overflow-y:hidden}",
  ".ql-rail{min-width:46px}",
  ".ql-rail i{width:36px}",
  ".ql-rail b{font-size:10.5px}",
  // header bell
  ".ql-bell{position:relative;flex-shrink:0;width:30px;height:30px;margin-right:6px;padding:0;border:1px solid #e6e8ec;border-radius:999px;background:#fff;color:#3a3f47;cursor:pointer}",
  ".ql-bell:hover,.ql-bell.on{background:#eef0f3}",
  ".ql-bell .ql-ic{margin-top:-2px}",
  ".ql-bell i{position:absolute;top:-4px;right:-4px;min-width:16px;height:16px;padding:0 3px;border-radius:8px;background:#e5484d;color:#fff;font-size:10px;font-style:normal;font-weight:700;line-height:16px;box-sizing:border-box}",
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

function header(): string {
  const who = user ? (user.name || user.email || user.phone || t("account")) : t("login");
  return '<div class="ql-top"><span class="ql-wm" role="img" aria-label="qalamly">' + nib(24) + '<span class="q">qalam</span><span class="l">ly</span></span>' +
    '<span class="ql-badge">' + esc(t("lite")) + '</span><span class="ql-sp"></span>' +
    (user ? '<button class="ql-bell' + (inboxOpen ? " on" : "") + '" id="ql-bell" type="button" title="' + esc(t("ib.bell")) + '">' + icon("Bell", 17) +
      (inboxBadge() ? "<i>" + inboxBadge() + "</i>" : "") + "</button>" : "") +
    '<button class="ql-acc' + (user ? "" : " in") + '" id="ql-acc" type="button">' + icon(user ? "User" : "SignIn", 15) + "<span>" + esc(who) + "</span></button></div>";
}

/** The lite note, a notice and the units left: above every view. */
function notes(): string {
  return (notice ? '<p class="ql-status err">' + esc(notice) + "</p>" : "") +
    (user ? '<div class="ql-units" id="ql-units">' + (units === null ? "" : icon("Sparkle", 13) + esc(t("units", { n: units }))) + "</div>" : "");
}

function liteNote(): string {
  return '<p class="ql-info">' + esc(t("liteNote")) + ' <a href="https://qalamly.uz/support.html" target="_blank">' + esc(t("more")) + "</a></p>";
}

function tabs(): string {
  // The main app's order (src/types/navigation.ts), of the sections the lite pane has.
  const list: Array<[Tab, string, string]> = app === "excel"
    ? [["chat", "tabChat", "ChatCircleDots"], ["fx", "tabFx", "Function"], ["tr", "tabTr", "Translate"], ["sp", "nav.spell", "SealCheck"], ["tl", "tabTl", "TextAa"], ["tpl", "nav.templates", "FilePlus"],
      ["fm", "nav.format", "PaintBrush"],
      ["hist", "nav.history", "ClockCounterClockwise"]]
    : [["chat", "tabChat", "ChatCircleDots"], ["tr", "tabTr", "Translate"], ["tl", "tabTl", "TextAa"], ["sp", "nav.spell", "SealCheck"], ["tpl", "nav.templates", "FilePlus"],
      ["wr", "nav.writer", "PenNib"], ["fm", "nav.format", "Paragraph"], ["hist", "nav.history", "ClockCounterClockwise"]];
  let h = '<div class="ql-nav">';
  for (let i = 0; i < list.length; i++) {
    const item = list[i] as [Tab, string, string];
    const isOn = tab === item[0];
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

const IDEA_DOTS = ["#c6f432", "#a78bfa", "#fdba74"];

function viewChat(): string {
  const x = app === "excel";
  let h = "";
  if (!chat.length) {
    h += '<div class="ql-hero c"><h2 class="ql-title">' + esc(t(x ? "heroChat1X" : "heroChat1")) + '<br><span class="ql-word"><em>' + esc(t(x ? "heroChat2X" : "heroChat2")) + "</em>" +
      '<span class="ql-nib">' + nib(26) + "</span></span></h2>" +
      '<p class="ql-sub">' + esc(t(x ? "heroChatSubX" : "heroChatSub")) + "</p></div>";
  }
  if (!user) return h + needLogin();
  if (chat.length) {
    h += '<div class="ql-msgs">';
    for (let i = 0; i < chat.length; i++) {
      const m = chat[i] as Msg;
      h += '<div class="ql-msg ' + m.role + '"><b>' + esc(m.role === "user" ? t("you") : t("ai")) + "</b>" +
        (m.role === "assistant" ? '<div class="ql-md">' + mdToHtml(m.text) + "</div>" : esc(m.text));
      if (m.role === "assistant") {
        h += '<div class="ql-acts"><button class="ql-btn sec" type="button" data-insert="' + i + '">' + icon("ArrowRight", 13) + esc(t(x ? "insertX" : "insert")) + "</button>" +
          '<button class="ql-btn sec" type="button" data-copy="' + i + '">' + icon("Copy", 13) + esc(t("copy")) + "</button></div>";
      }
      h += "</div>";
    }
    h += "</div>";
  }
  h += '<div class="ql-composer"><div class="ql-composer-in"><textarea id="ql-q" placeholder="' + esc(t("chatHint")) + '"></textarea>' +
    '<div class="ql-tools"><label class="ql-check"><input type="checkbox" id="ql-sel" checked>' + esc(t(x ? "withSelX" : "withSel")) + "</label>" +
    '<button class="ql-btn send" id="ql-send" type="button">' + icon("PaperPlaneRight", 16) + esc(t("send")) + "</button></div></div></div>" +
    '<div class="ql-status" id="ql-st"></div>';
  if (chat.length) {
    h += '<button class="ql-btn sec" id="ql-new" type="button">' + icon("ChatCircleDots", 13) + esc(t("newChat")) + "</button>";
  } else {
    h += '<div class="ql-ideas">';
    for (let i = 1; i <= 3; i++) {
      const k = "idea" + i + (x ? "X" : "");
      h += '<button class="ql-chip" type="button" data-idea="' + k + '"><span class="ql-dot" style="background:' + IDEA_DOTS[i - 1] + '"></span>' + esc(t(k)) + "</button>";
    }
    h += "</div>";
  }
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

function langs(): string {
  const list: Lang[] = ["uz", "ru", "en"];
  let h = '<div class="ql-langs"><span class="ql-seg">';
  for (let i = 0; i < list.length; i++) {
    const l = list[i] as Lang;
    h += '<a data-lang="' + l + '"' + (l === lang ? ' class="on"' : "") + ">" + l.toUpperCase() + "</a>";
  }
  return h + "</span></div>";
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

function render() {
  const root = document.getElementById("root");
  if (!root) return;
  let body: string;
  if (deviceLimit) body = notes() + viewDevices();
  else if (accountOpen) body = notes() + viewAccount() + liteNote();
  else if (inboxOpen) body = inboxView(ctx);
  else {
    if ((app === "excel" && tab === "wr") || (tab === "fx" && app !== "excel")) tab = "chat";
    body = notes() + (tab === "chat" ? viewChat() : tab === "wr" ? writerView(ctx) : tab === "sp" ? spellView(ctx) : tab === "tr" ? viewTr() : tab === "tl" ? viewTl()
      : tab === "tpl" ? (app === "excel" ? xtemplatesView(ctx) : templatesView(ctx)) : tab === "fm" ? (app === "excel" ? xformatView(ctx) : formatView(ctx)) : tab === "hist" ? historyView(ctx) : viewFx()) + liteNote();
  }
  root.innerHTML = '<div class="ql">' + header() + (deviceLimit || accountOpen || inboxOpen ? "" : tabs()) + '<div class="ql-body">' + body + langs() + "</div></div>";
  bind();
  if (accountOpen && user) bindBilling(ctx);
  else if (accountOpen) return;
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
      saveChat(ctx, chatId, chatAt, chat);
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
  units = null;
  chat = [];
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

function bind() {
  on("ql-acc", "click", () => {
    accountOpen = !accountOpen;
    inboxOpen = false;
    resetBilling(false);
    render();
  });
  on("ql-bell", "click", () => {
    inboxOpen = !inboxOpen;
    accountOpen = false;
    render();
  });
  const tabBtns = document.querySelectorAll("[data-tab]");
  for (let i = 0; i < tabBtns.length; i++) {
    (tabBtns[i] as Element).addEventListener("click", function (this: HTMLElement) {
      tab = this.getAttribute("data-tab") as Tab;
      if (tab === "hist") refreshHistory();
      render();
    });
  }
  on("ql-go-login", "click", () => {
    accountOpen = true;
    render();
  });
  on("ql-send", "click", sendChat);
  const ideas = document.querySelectorAll("[data-idea]");
  for (let i = 0; i < ideas.length; i++) {
    (ideas[i] as Element).addEventListener("click", function (this: HTMLElement) {
      const q = $("ql-q") as HTMLTextAreaElement;
      q.value = t(this.getAttribute("data-idea") || "");
      q.focus();
    });
  }
  on("ql-new", "click", () => {
    chat = [];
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
  style.appendChild(document.createTextNode(fontFaces() + CSS));
  (document.getElementsByTagName("head")[0] || document.documentElement).appendChild(style);
  render();
  refresh((ok) => {
    if (ok) {
      loadUnits();
      pollInbox(ctx);
    }
    render();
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
