// What the bot says to users, in Uzbek (common Latin), Russian and English, and its keyboards.
// The admin side (admin.ts, payments.ts) is in Uzbek only, like the web panel.

import type { Lang } from "../errors.js";

export const SITE = "https://qalamly.uz";
export const PANEL_URL = `${SITE}/admin/`;
/** The team's own Telegram, as on the site: for people without an account. */
export const CONTACT_URL = "https://t.me/omadbek_egamberdiyev";

export const BOT_LANGS: { id: Lang; label: string }[] = [
  { id: "uz", label: "🇺🇿 Oʻzbekcha" },
  { id: "ru", label: "🇷🇺 Русский" },
  { id: "en", label: "🇬🇧 English" },
];

export const esc = (s: unknown) => String(s ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c] as string);

/** DD.MM.YYYY in Tashkent (UTC+5 all year). */
export function dateTk(iso: string): string {
  const [y, m, d] = new Date(Date.parse(iso) + 5 * 3600_000).toISOString().slice(0, 10).split("-");
  return `${d}.${m}.${y}`;
}

const uz = {
  pickLang: "Tilni tanlang · Выберите язык · Choose a language",
  langSaved: "✅ Til saqlandi.",
  intro: [
    "Salom! Men <b>qalamly</b> botiman.",
    "",
    "qalamly Word, Excel va PowerPoint ichida ishlaydigan AI yordamchi: matn yozadi, tarjima qiladi, imloni tekshiradi, formula va jadvallar tuzadi, akademik taqdimot yozadi.",
    "",
    "Bu yerda obunangizni koʻrishingiz, matnni Kirill ↔ Lotin oʻgirishingiz va jamoaga yozishingiz mumkin.",
  ].join("\n"),
  menu: "Kerakli boʻlimni tanlang 👇",
  install: "⬇️ Oʻrnatish",
  sub: "💳 Obunam",
  alifbo: "🔤 Kirill ↔ Lotin",
  support: "🆘 Yordam",
  prices: "💰 Narxlar",
  lang: "🌐 Til",
  installText: "<b>qalamly'ni oʻrnatish</b>\n\nKompyuteringizda saytni oching va qurilmangizni tanlang: Windows, Mac yoki brauzerdagi Office. Saytda har bir qadam koʻrsatilgan.\n\nKeyin Word, Excel yoki PowerPoint'da qalamly'ni oching va hisobingizga kiring.",
  openSite: "🌐 qalamly.uz",
  needPhone: "Buning uchun hisobingizni ulang: pastdagi tugma orqali telefon raqamingizni yuboring.",
  sendPhone: "📱 Raqamni yuborish",
  badPhone: "Hozircha faqat +998 bilan boshlanadigan raqamlar ulanadi. Savolingiz boʻlsa, jamoaga yozing:",
  writeTeam: "✉️ Jamoaga yozish",
  linked: "✅ Hisobingiz ulandi.",
  noAccount: "<b>{phone}</b> raqami bilan hisob topilmadi.\n\nAdd-in'ga email yoki Google orqali kirgan boʻlsangiz, obunangiz oʻsha hisobda: uni add-in → Hisob boʻlimida koʻring. Aks holda shu raqam bilan yangi hisob oching.",
  newAccount: "➕ Yangi hisob ochish",
  created: "✅ Hisob ochildi. Word, Excel yoki PowerPoint'da qalamly'ni oching va shu raqam bilan Telegram orqali kiring.",
  startAgain: "Soʻrov eskirgan. Raqamingizni qaytadan yuboring.",
  blocked: "Hisobingiz bloklangan. Savolingiz boʻlsa, jamoaga yozing.",
  subTitle: "💳 <b>Obunangiz</b>",
  subActive: "✅ <b>{app}</b>: {date} gacha, {units} AI birlik qoldi",
  subDaily: "      Bugun: tarjima {tu} / {tl}, imlo {su} / {sl} belgi",
  subFree: "▫️ <b>{app}</b>: obuna yoʻq, hozir {left} ta bepul AI birlik bor",
  subPending: "⏳ Tekshirilayotgan toʻlovlar: {n}",
  subHow: "Obuna olish yoki uzaytirish: add-in → Hisob → Obuna.",
  pricesTitle: "💰 <b>Narxlar</b> ({days} kun uchun)",
  priceLine: "{tier}: {price} soʻm, {units} AI birlik",
  priceLong: "      3 oyga {m3} soʻm, 1 yilga {m12} soʻm",
  priceDaily: "Har bir tarifda birlik sarflanmaydi: kuniga {tr} belgi tarjima va {sp} belgi imlo tekshiruvi",
  priceFree: "Bepul: haftasiga {n} AI birlik",
  pricesHow: "Word, Excel va PowerPoint alohida sotib olinadi. Toʻlash: add-in → Hisob → Obuna.",
  askText: "Oʻzbekcha matn yuboring. Kirillni lotinga, lotinni kirillga oʻgiraman.",
  askSupport: "Savolingiz yoki muammoni yozing. Skrinshot ham yuborishingiz mumkin. Xabaringiz jamoaga boradi.\n\nTugatish: /cancel",
  supportSent: "✅ Yuborildi. Jamoa javobi shu yerga keladi.",
  supportOnly: "Yordamga faqat matn va rasm (5 MB gacha) yuborish mumkin.",
  cancelled: "Bekor qilindi.",
  error: "Xato yuz berdi. Birozdan keyin qayta urinib koʻring.",
  cmdStart: "Bosh menyu",
  cmdSub: "Obuna va AI birliklar",
  cmdAlifbo: "Kirill ↔ Lotin",
  cmdHelp: "Jamoaga yozish",
  cmdLang: "Tilni oʻzgartirish",
  short: "Word, Excel va PowerPoint uchun AI yordamchi: obuna, Kirill ↔ Lotin va yordam.",
};

export type TextKey = keyof typeof uz;

const ru: Record<TextKey, string> = {
  pickLang: uz.pickLang,
  langSaved: "✅ Язык сохранён.",
  intro: [
    "Здравствуйте! Я бот <b>qalamly</b>.",
    "",
    "qalamly — AI-помощник внутри Word, Excel и PowerPoint: пишет тексты, переводит, проверяет орфографию, составляет формулы и таблицы, пишет академические презентации.",
    "",
    "Здесь можно посмотреть подписку, перевести узбекский текст с кириллицы на латиницу и обратно и написать команде.",
  ].join("\n"),
  menu: "Выберите раздел 👇",
  install: "⬇️ Установить",
  sub: "💳 Моя подписка",
  alifbo: "🔤 Кириллица ↔ Латиница",
  support: "🆘 Помощь",
  prices: "💰 Цены",
  lang: "🌐 Язык",
  installText: "<b>Установка qalamly</b>\n\nОткройте сайт на компьютере и выберите устройство: Windows, Mac или Office в браузере. Каждый шаг показан на сайте.\n\nЗатем откройте qalamly в Word, Excel или PowerPoint и войдите в аккаунт.",
  openSite: "🌐 qalamly.uz",
  needPhone: "Для этого подключите аккаунт: отправьте свой номер телефона кнопкой ниже.",
  sendPhone: "📱 Отправить номер",
  badPhone: "Пока можно подключить только номера, начинающиеся с +998. Если есть вопрос, напишите команде:",
  writeTeam: "✉️ Написать команде",
  linked: "✅ Аккаунт подключён.",
  noAccount: "Аккаунт с номером <b>{phone}</b> не найден.\n\nЕсли вы входите в надстройку через email или Google, подписка находится в том аккаунте: смотрите её в надстройке → Аккаунт. Если нет, создайте новый аккаунт с этим номером.",
  newAccount: "➕ Создать аккаунт",
  created: "✅ Аккаунт создан. Откройте qalamly в Word, Excel или PowerPoint и войдите через Telegram с этим номером.",
  startAgain: "Запрос устарел. Отправьте номер ещё раз.",
  blocked: "Ваш аккаунт заблокирован. Если есть вопрос, напишите команде.",
  subTitle: "💳 <b>Ваша подписка</b>",
  subActive: "✅ <b>{app}</b>: до {date}, осталось AI-единиц: {units}",
  subDaily: "      Сегодня: перевод {tu} / {tl}, орфография {su} / {sl} символов",
  subFree: "▫️ <b>{app}</b>: подписки нет, бесплатных AI-единиц сейчас: {left}",
  subPending: "⏳ Платежей на проверке: {n}",
  subHow: "Оформить или продлить: надстройка → Аккаунт → Подписка.",
  pricesTitle: "💰 <b>Цены</b> (за {days} дней)",
  priceLine: "{tier}: {price} сум, AI-единиц: {units}",
  priceLong: "      3 месяца: {m3} сум, 1 год: {m12} сум",
  priceDaily: "В каждом тарифе без единиц: {tr} символов перевода и {sp} символов проверки орфографии в день",
  priceFree: "Бесплатно: AI-единиц в неделю: {n}",
  pricesHow: "Word, Excel и PowerPoint покупаются отдельно. Оплата: надстройка → Аккаунт → Подписка.",
  askText: "Отправьте узбекский текст. Кириллицу переведу в латиницу, латиницу — в кириллицу.",
  askSupport: "Опишите вопрос или проблему. Можно отправить и скриншот. Сообщение получит наша команда.\n\nЗакончить: /cancel",
  supportSent: "✅ Отправлено. Ответ команды придёт сюда.",
  supportOnly: "В помощь можно отправить только текст и картинки (до 5 МБ).",
  cancelled: "Отменено.",
  error: "Произошла ошибка. Попробуйте чуть позже.",
  cmdStart: "Главное меню",
  cmdSub: "Подписка и AI-единицы",
  cmdAlifbo: "Кириллица ↔ Латиница",
  cmdHelp: "Написать команде",
  cmdLang: "Сменить язык",
  short: "AI-помощник для Word, Excel и PowerPoint: подписка, Кириллица ↔ Латиница и помощь.",
};

const en: Record<TextKey, string> = {
  pickLang: uz.pickLang,
  langSaved: "✅ Language saved.",
  intro: [
    "Hello! I'm the <b>qalamly</b> bot.",
    "",
    "qalamly is an AI assistant inside Word, Excel and PowerPoint: it writes, translates, checks spelling, builds formulas and tables, and writes academic presentations.",
    "",
    "Here you can see your subscription, convert Uzbek text between Cyrillic and Latin, and write to the team.",
  ].join("\n"),
  menu: "Choose a section 👇",
  install: "⬇️ Install",
  sub: "💳 My subscription",
  alifbo: "🔤 Cyrillic ↔ Latin",
  support: "🆘 Help",
  prices: "💰 Prices",
  lang: "🌐 Language",
  installText: "<b>Installing qalamly</b>\n\nOpen the site on your computer and choose your device: Windows, Mac or Office in the browser. The site shows every step.\n\nThen open qalamly in Word, Excel or PowerPoint and sign in.",
  openSite: "🌐 qalamly.uz",
  needPhone: "Connect your account for this: send your phone number with the button below.",
  sendPhone: "📱 Send my number",
  badPhone: "Only numbers starting with +998 can be connected for now. If you have a question, write to the team:",
  writeTeam: "✉️ Write to the team",
  linked: "✅ Your account is connected.",
  noAccount: "There is no account with the number <b>{phone}</b>.\n\nIf you sign in to the add-in with email or Google, your subscription is in that account: see it in the add-in → Account. Otherwise, create a new account with this number.",
  newAccount: "➕ Create an account",
  created: "✅ Account created. Open qalamly in Word, Excel or PowerPoint and sign in through Telegram with this number.",
  startAgain: "That request has expired. Please send your number again.",
  blocked: "Your account is blocked. If you have a question, write to the team.",
  subTitle: "💳 <b>Your subscription</b>",
  subActive: "✅ <b>{app}</b>: until {date}, {units} AI units left",
  subDaily: "      Today: translation {tu} / {tl}, spell-check {su} / {sl} characters",
  subFree: "▫️ <b>{app}</b>: no subscription, {left} free AI units available now",
  subPending: "⏳ Payments being checked: {n}",
  subHow: "To subscribe or renew: add-in → Account → Subscription.",
  pricesTitle: "💰 <b>Prices</b> (for {days} days)",
  priceLine: "{tier}: {price} soum, {units} AI units",
  priceLong: "      3 months: {m3} soum, 1 year: {m12} soum",
  priceDaily: "Every plan, without units: {tr} characters of translation and {sp} of spell-check a day",
  priceFree: "Free: {n} AI units a week",
  pricesHow: "Word, Excel and PowerPoint are sold separately. To pay: add-in → Account → Subscription.",
  askText: "Send Uzbek text. I'll turn Cyrillic into Latin and Latin into Cyrillic.",
  askSupport: "Describe your question or problem. You can send a screenshot too. Your message goes to the team.\n\nTo finish: /cancel",
  supportSent: "✅ Sent. The team's answer will come here.",
  supportOnly: "Only text and pictures (up to 5 MB) can be sent to support.",
  cancelled: "Cancelled.",
  error: "Something went wrong. Please try again shortly.",
  cmdStart: "Main menu",
  cmdSub: "Subscription and AI units",
  cmdAlifbo: "Cyrillic ↔ Latin",
  cmdHelp: "Write to the team",
  cmdLang: "Change language",
  short: "AI assistant for Word, Excel and PowerPoint: subscription, Cyrillic ↔ Latin and help.",
};

const TEXTS: Record<Lang, Record<TextKey, string>> = { uz, ru, en };

/** Text `key` in `lang`; the values put into it are escaped for Telegram's HTML. */
export const t = (lang: Lang, key: TextKey, vars: Record<string, string | number> = {}) =>
  TEXTS[lang][key].replace(/\{(\w+)\}/g, (m, k: string) => (k in vars ? esc(vars[k]) : m));

export const isLang = (v: unknown): v is Lang => v === "uz" || v === "ru" || v === "en";

/** The language of someone who has not picked one: Telegram's own, else Uzbek. */
export const langFromTelegram = (code: string | undefined): Lang => {
  const c = String(code ?? "").toLowerCase().slice(0, 2);
  return isLang(c) ? c : "uz";
};

const MENU = ["install", "sub", "alifbo", "support", "prices", "lang"] as const;
export type MenuItem = (typeof MENU)[number];

/** Every language's button labels, so an old keyboard works after the language changes. */
const BUTTONS = new Map<string, MenuItem>(BOT_LANGS.flatMap(({ id }) => MENU.map((k) => [TEXTS[id][k], k] as const)));
export const menuItem = (text: string): MenuItem | undefined => BUTTONS.get(text);

export const mainKeyboard = (lang: Lang) => {
  const b = (k: MenuItem) => ({ text: t(lang, k) });
  return {
    keyboard: [[b("install"), b("sub")], [b("alifbo"), b("support")], [b("prices"), b("lang")]],
    resize_keyboard: true,
    is_persistent: true,
  };
};

export const langKeyboard = { inline_keyboard: [BOT_LANGS.map((l) => ({ text: l.label, callback_data: `lang:${l.id}` }))] };
