// Every error leaves the server as { error: { code, message } }. The code is stable and
// machine-readable (the add-in reacts to some of them); the message is in the language the
// client asked for with the X-Lang header (uz, en, ru). Uzbek follows the add-in's spelling.

export type Lang = "uz" | "en" | "ru";

const MESSAGES = {
  BAD_REQUEST: {
    uz: "Soʻrov notoʻgʻri tuzilgan.", en: "The request is malformed.", ru: "Неверный запрос.",
  },
  VALIDATION: {
    uz: "Maʼlumotlar notoʻgʻri: {details}", en: "Invalid data: {details}", ru: "Неверные данные: {details}",
  },
  GLOSSARY_FULL: {
    uz: "Glossariy toʻldi: {limit} ta atama. Yangisini qoʻshish uchun keraksizini oʻchiring yoki obuna oling.",
    en: "The glossary is full: {limit} terms. Delete one you don't need or subscribe to add more.",
    ru: "Глоссарий заполнен: {limit} терминов. Удалите ненужный или оформите подписку.",
  },
  NOT_FOUND: { uz: "Topilmadi.", en: "Not found.", ru: "Не найдено." },
  HISTORY_SYNC_OFF: {
    uz: "Tarixni sinxronlash oʻchirilgan.", en: "History sync is off.", ru: "Синхронизация истории выключена.",
  },
  RATE_LIMITED: {
    uz: "Juda koʻp soʻrov. Birozdan keyin qayta urinib koʻring.",
    en: "Too many requests. Please try again shortly.",
    ru: "Слишком много запросов. Попробуйте чуть позже.",
  },
  INTERNAL: {
    uz: "Serverda xato yuz berdi. Qayta urinib koʻring.",
    en: "Something went wrong on the server. Please try again.",
    ru: "Ошибка на сервере. Попробуйте ещё раз.",
  },
  UNAUTHORIZED: {
    uz: "Avval hisobingizga kiring.", en: "Please sign in first.", ru: "Сначала войдите в аккаунт.",
  },
  NO_SESSION: {
    uz: "Sessiya topilmadi. Qayta kiring.", en: "No session. Please sign in again.", ru: "Сессия не найдена. Войдите снова.",
  },
  BAD_LOGIN: {
    uz: "Email yoki +998 bilan telefon raqamini kiriting.",
    en: "Enter an e-mail or a +998 phone number.",
    ru: "Введите e-mail или номер телефона +998.",
  },
  WEAK_PASSWORD: {
    uz: "Parol kamida 8 ta belgidan iborat boʻlsin.",
    en: "The password must be at least 8 characters.",
    ru: "Пароль должен быть не короче 8 символов.",
  },
  ACCOUNT_EXISTS: {
    uz: "Bu hisob allaqachon mavjud. Kirish orqali davom eting.",
    en: "This account already exists. Please sign in.",
    ru: "Такой аккаунт уже есть. Войдите в него.",
  },
  ACCOUNT_NOT_FOUND: {
    uz: "Bunday hisob topilmadi. Yangi hisob yarating.",
    en: "No account found. Create one first.",
    ru: "Аккаунт не найден. Создайте новый.",
  },
  BAD_CREDENTIALS: {
    uz: "Login yoki parol notoʻgʻri.", en: "Wrong login or password.", ru: "Неверный логин или пароль.",
  },
  NO_PASSWORD: {
    uz: "Bu hisobda parol yoʻq. Google yoki Telegram orqali kiring.",
    en: "This account has no password. Sign in with Google or Telegram.",
    ru: "У этого аккаунта нет пароля. Войдите через Google или Telegram.",
  },
  BAD_PHONE: {
    uz: "Telefon raqami +998 XX XXX XX XX koʻrinishida boʻlsin.",
    en: "The phone number must look like +998 XX XXX XX XX.",
    ru: "Номер должен быть в формате +998 XX XXX XX XX.",
  },
  TG_NOT_CONFIGURED: {
    uz: "Telegram orqali kirish hozircha yoqilmagan.",
    en: "Telegram sign-in is not enabled yet.",
    ru: "Вход через Telegram пока не включён.",
  },
  TG_EXPIRED: {
    uz: "Soʻrov muddati tugadi. Qaytadan boshlang.",
    en: "This request has expired. Please start again.",
    ru: "Срок запроса истёк. Начните заново.",
  },
  TG_TOO_MANY: {
    uz: "Juda koʻp urinish. Birozdan keyin qayta boshlang.",
    en: "Too many attempts. Please start again later.",
    ru: "Слишком много попыток. Начните позже.",
  },
  TG_BAD_CODE: {
    uz: "Kod notoʻgʻri. Telegram'dagi kodni tekshiring.",
    en: "Wrong code. Check the code in Telegram.",
    ru: "Неверный код. Проверьте код в Telegram.",
  },
  TG_NOT_VERIFIED: {
    uz: "Avval Telegram botida raqamingizni tasdiqlang.",
    en: "Confirm your number in the Telegram bot first.",
    ru: "Сначала подтвердите номер в Telegram-боте.",
  },
  GOOGLE_NOT_CONFIGURED: {
    uz: "Google orqali kirish hozircha yoqilmagan.",
    en: "Google sign-in is not enabled yet.",
    ru: "Вход через Google пока не включён.",
  },
  GOOGLE_FAILED: {
    uz: "Google orqali kirib boʻlmadi. Qayta urinib koʻring.",
    en: "Google sign-in failed. Please try again.",
    ru: "Не удалось войти через Google. Попробуйте ещё раз.",
  },
  SIGNIN_EXPIRED: {
    uz: "Kirish havolasi eskirgan. qalamly panelida qaytadan boshlang.",
    en: "This sign-in link has expired. Start again in the qalamly pane.",
    ru: "Ссылка для входа устарела. Начните заново в панели qalamly.",
  },
  AI_NOT_CONFIGURED: {
    uz: "AI xizmati vaqtincha ishlamayapti — biz tuzatyapmiz. Birozdan keyin qayta urinib koʻring.",
    en: "The AI service is temporarily down — we are fixing it. Please try again a little later.",
    ru: "AI-сервис временно не работает — мы уже чиним. Попробуйте чуть позже.",
  },
  AI_BUSY: {
    uz: "AI hozir band. Bir daqiqadan keyin qayta urinib koʻring.",
    en: "The AI is busy right now. Please try again in a minute.",
    ru: "AI сейчас занят. Попробуйте через минуту.",
  },
  AI_UNAVAILABLE: {
    uz: "AI xizmatiga ulanib boʻlmadi. Qayta urinib koʻring.",
    en: "Could not reach the AI service. Please try again.",
    ru: "Не удалось связаться с AI-сервисом. Попробуйте ещё раз.",
  },
  AI_REFUSED: {
    uz: "AI bu soʻrovni bajarmadi. Soʻrovni boshqacha yozib koʻring.",
    en: "The AI declined this request. Try wording it differently.",
    ru: "AI отказался выполнять запрос. Попробуйте сформулировать иначе.",
  },
  MEDIA_UNAVAILABLE: {
    uz: "Rasmlarni hozir olib boʻlmadi. Birozdan keyin qayta urinib koʻring yoki oʻz rasmingizni qoʻying.",
    en: "Pictures can't be fetched right now. Try again shortly or use your own picture.",
    ru: "Сейчас не удалось получить изображения. Повторите чуть позже или вставьте своё изображение.",
  },
  AI_BAD_OUTPUT: {
    uz: "AI javobi notoʻgʻri chiqdi. Qayta urinib koʻring.",
    en: "The AI returned an unusable answer. Please try again.",
    ru: "AI вернул некорректный ответ. Попробуйте ещё раз.",
  },
  ACCOUNT_BLOCKED: {
    uz: "Hisobingiz bloklangan. Savollar boʻlsa, qalamly.uz/support.html orqali yozing.",
    en: "Your account is blocked. If you have questions, write to us via qalamly.uz/support.html.",
    ru: "Ваш аккаунт заблокирован. По вопросам пишите через qalamly.uz/support.html.",
  },
  FORBIDDEN: { uz: "Ruxsat yoʻq.", en: "Not allowed.", ru: "Нет доступа." },
  ADMIN_OFF: {
    uz: "Admin paroli sozlanmagan (serverda ADMIN_PASSWORD).",
    en: "The admin password is not set (ADMIN_PASSWORD on the server).",
    ru: "Пароль администратора не задан (ADMIN_PASSWORD на сервере).",
  },
  ADMIN_LOCKED: {
    uz: "Koʻp marta notoʻgʻri parol kiritildi. {minutes} daqiqadan keyin urinib koʻring.",
    en: "Too many wrong passwords. Try again in {minutes} min.",
    ru: "Слишком много неверных паролей. Попробуйте через {minutes} мин.",
  },
  ADMIN_BAD_PASSWORD: { uz: "Parol notoʻgʻri.", en: "Wrong password.", ru: "Неверный пароль." },
  LOGIN_TAKEN: {
    uz: "Bu {login} boshqa hisobda bor.", en: "This {login} belongs to another account.", ru: "Этот {login} уже у другого аккаунта.",
  },
  NO_TELEGRAM: {
    uz: "Bu hisob Telegramga ulanmagan: xabar yuborib boʻlmaydi.",
    en: "This account is not linked to Telegram, so no message can be sent.",
    ru: "Аккаунт не привязан к Telegram: сообщение отправить нельзя.",
  },
  TG_SEND_FAILED: {
    uz: "Telegram xabarni qabul qilmadi (foydalanuvchi botni toʻxtatgan boʻlishi mumkin).",
    en: "Telegram did not accept the message (the user may have stopped the bot).",
    ru: "Telegram не принял сообщение (возможно, пользователь остановил бота).",
  },
  LAST_LOGIN_METHOD: {
    uz: "Bu hisobga kirishning yagona yoʻli — uni olib tashlab boʻlmaydi.",
    en: "This is the account's only way to sign in; it can't be removed.",
    ru: "Это единственный способ входа в аккаунт — его нельзя убрать.",
  },
  QUOTA_EXCEEDED: {
    uz: "{app} uchun bu haftalik bepul AI limiti ({limit} birlik) tugadi. Dushanba kuni yangilanadi yoki oylik obuna oling (Hisob boʻlimi).",
    en: "This week's free AI limit for {app} ({limit} units) is used up. It resets on Monday, or get a monthly subscription (Account).",
    ru: "Бесплатный недельный лимит AI для {app} ({limit} единиц) исчерпан. Он обновится в понедельник, или оформите подписку (Аккаунт).",
  },
  FREE_PAUSED: {
    uz: "Bepul AI hozircha toʻxtatilgan: umumiy bepul limit tugadi. Keyinroq urinib koʻring yoki oylik obuna oling (Hisob boʻlimi).",
    en: "Free AI is paused for now: the shared free limit is used up. Try again later, or get a monthly subscription (Account).",
    ru: "Бесплатный AI временно приостановлен: общий бесплатный лимит исчерпан. Попробуйте позже или оформите подписку (Аккаунт).",
  },
  SUB_UNITS_EXCEEDED: {
    uz: "{app} obunangizdagi AI birliklari tugadi. Keyingi oyni hoziroq toʻlab, davom etishingiz mumkin (Hisob boʻlimi).",
    en: "Your {app} subscription's AI units are used up. Pay for the next month now to go on (Account).",
    ru: "Единицы AI в подписке {app} закончились. Оплатите следующий месяц, чтобы продолжить (Аккаунт).",
  },
  PAY_METHOD_OFF: {
    uz: "Bu karta orqali toʻlov hozir qabul qilinmaydi.",
    en: "Payments to this card are not accepted right now.",
    ru: "Оплата на эту карту сейчас не принимается.",
  },
  RECEIPT_TYPE: {
    uz: "Chek rasm (JPG, PNG, WEBP, HEIC) yoki PDF boʻlishi kerak.",
    en: "The receipt must be an image (JPG, PNG, WEBP, HEIC) or a PDF.",
    ru: "Чек должен быть изображением (JPG, PNG, WEBP, HEIC) или PDF.",
  },
  RECEIPT_TOO_BIG: {
    uz: "Chek fayli {mb} MB dan katta boʻlmasin.",
    en: "The receipt must be at most {mb} MB.",
    ru: "Файл чека должен быть не больше {mb} МБ.",
  },
  RECEIPT_TX_USED: {
    uz: "Shu tranzaksiya raqamli chek bilan boshqa toʻlov ({id}) allaqachon tasdiqlangan.",
    en: "Another payment ({id}) with this receipt's transaction number is already approved.",
    ru: "Другой платёж ({id}) с этим номером транзакции уже подтверждён.",
  },
  RECEIPT_DUPLICATE: {
    uz: "Bu chek avval yuborilgan.",
    en: "This receipt has already been sent.",
    ru: "Этот чек уже был отправлен.",
  },
  PAYMENTS_PENDING: {
    uz: "Sizda {max} ta tekshirilayotgan toʻlov bor. Ular koʻrib chiqilishini kuting.",
    en: "You have {max} payments being checked. Please wait until they are reviewed.",
    ru: "У вас {max} платежа на проверке. Дождитесь их рассмотрения.",
  },
  NOT_PENDING: {
    uz: "Bu toʻlov allaqachon koʻrib chiqilgan.",
    en: "This payment has already been reviewed.",
    ru: "Этот платёж уже рассмотрен.",
  },
  NOT_APPROVED: {
    uz: "Faqat tasdiqlangan toʻlovni bekor qilish mumkin.",
    en: "Only an approved payment can be revoked.",
    ru: "Отменить можно только подтверждённый платёж.",
  },
  DONATE_OFF: {
    uz: "Donat vaqtincha yopiq.",
    en: "Donations are paused for now.",
    ru: "Пожертвования временно закрыты.",
  },
  DONATE_RANGE: {
    uz: "Summa {min} dan {max} soʻmgacha boʻlishi kerak.",
    en: "The amount must be between {min} and {max} UZS.",
    ru: "Сумма должна быть от {min} до {max} сум.",
  },
  DONATE_PENDING: {
    uz: "Sizda {max} ta tekshirilayotgan donat bor. Ular koʻrib chiqilishini kuting.",
    en: "You already have {max} gifts being checked. Please wait for them.",
    ru: "У вас уже {max} пожертвования на проверке. Дождитесь их рассмотрения.",
  },
  DONATION_REJECTED: {
    uz: "Rad etilgan donatga tashakkurnoma yozib boʻlmaydi.",
    en: "A rejected gift cannot get a thank-you note.",
    ru: "Нельзя отправить благодарность за отклонённое пожертвование.",
  },
  SUPPORT_LIMIT: {
    uz: "Bugun juda koʻp xabar yubordingiz. Jamoa javobini kuting yoki ertaga yozing.",
    en: "You have sent a lot of messages today. Please wait for the team's answer or write tomorrow.",
    ru: "Сегодня вы отправили слишком много сообщений. Дождитесь ответа команды или напишите завтра.",
  },
  IMAGE_TYPE: {
    uz: "Rasm PNG, JPG, WEBP yoki GIF boʻlishi kerak.",
    en: "The picture must be a PNG, JPG, WEBP or GIF.",
    ru: "Изображение должно быть в формате PNG, JPG, WEBP или GIF.",
  },
  IMAGE_TOO_BIG: {
    uz: "Rasm {mb} MB dan katta boʻlmasin.",
    en: "The picture must be at most {mb} MB.",
    ru: "Изображение должно быть не больше {mb} МБ.",
  },
  SUPPORT_IMAGE_LIMIT: {
    uz: "Bugun juda koʻp rasm yubordingiz. Ertaga yana yuborishingiz mumkin.",
    en: "You have sent a lot of pictures today. You can send more tomorrow.",
    ru: "Сегодня вы отправили слишком много изображений. Можно будет снова завтра.",
  },
  DEVICE_LIMIT: {
    uz: "Hisobingiz boshqa qurilmada ochiq. Obuna bitta qurilmada ishlaydi: kirish uchun avvalgi qurilmani oʻchiring.",
    en: "Your account is open on another device. A subscription works on one device: remove the other one to sign in here.",
    ru: "Аккаунт открыт на другом устройстве. Подписка работает на одном устройстве: удалите прежнее, чтобы войти здесь.",
  },
  DEVICE_REMOVED: {
    uz: "Hisobingizga boshqa qurilmadan kirildi, bu qurilma chiqarildi.",
    en: "Your account was opened on another device, so this one was signed out.",
    ru: "В аккаунт вошли с другого устройства, поэтому здесь выполнен выход.",
  },
  DEVICE_HOLD_EXPIRED: {
    uz: "Kutish muddati tugadi. Qaytadan kiring.",
    en: "This took too long. Please sign in again.",
    ru: "Время ожидания истекло. Войдите снова.",
  },
  DEVICE_SWAP_LIMIT: {
    uz: "Qurilmani juda koʻp almashtirdingiz. Keyingi imkoniyat: {date}. Shoshilinch boʻlsa, qalamly.uz orqali biz bilan bogʻlaning.",
    en: "You have switched devices too often. Next chance: {date}. If it's urgent, contact us at qalamly.uz.",
    ru: "Вы слишком часто меняли устройство. Следующая возможность: {date}. Если срочно, напишите нам через qalamly.uz.",
  },
} as const satisfies Record<string, Record<Lang, string>>;

export type ErrorCode = keyof typeof MESSAGES;

export class AppError extends Error {
  constructor(
    public readonly code: ErrorCode,
    public readonly status: number,
    public readonly params: Record<string, string | number> = {},
    /** More for the client, sent inside the error body (e.g. the devices to choose from). */
    public readonly data?: Record<string, unknown>,
  ) {
    super(code);
    this.name = "AppError";
  }
}

export function errorMessage(code: ErrorCode, lang: Lang, params: Record<string, string | number> = {}): string {
  return MESSAGES[code][lang].replace(/\{(\w+)\}/g, (m, k: string) => (k in params ? String(params[k]) : m));
}

/** The client's language from X-Lang (or Accept-Language), defaulting to Uzbek. */
export function langOf(headers: Record<string, string | string[] | undefined>): Lang {
  const raw = String(headers["x-lang"] ?? headers["accept-language"] ?? "").toLowerCase().slice(0, 2);
  return raw === "en" || raw === "ru" ? raw : "uz";
}
