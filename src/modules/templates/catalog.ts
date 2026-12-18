import type { Locale } from "../../i18n";
import { convert, detectScript } from "../transliteration/alifbo";

const toNewLatin = (text: string) => convert(text, detectScript(text), "new");

// Built-in template catalogue (metadata only). In a later version the same
// shape is served by the backend (GET /templates), so templates can be managed
// without shipping a new add-in build.

export type TemplateCategory = "official" | "business" | "personal";
export const TEMPLATE_CATEGORIES: readonly TemplateCategory[] = ["official", "business", "personal"];

/** Page layout used to draw the thumbnail preview. */
export type TemplateLayout = "titlePage" | "article" | "letter" | "report" | "minutes" | "contract" | "cv" | "slides";

export interface TemplateInfo {
  id: string;
  category: TemplateCategory;
  layout: TemplateLayout;
  /** Languages the template document is available in. */
  languages: readonly Locale[];
  format: "DOCX";
  title: Record<Locale, string>;
  description: Record<Locale, string>;
}

const ALL: readonly Locale[] = ["uz", "ru", "en"];

type Entry = [id: string, category: TemplateCategory, layout: TemplateLayout, title: Record<Locale, string>, description: Record<Locale, string>];

// Uzbek texts use the add-in's own orthography (ö, ğ, ş, ç), like the rest of the interface.
const ENTRIES: Entry[] = [
  // ── Office paperwork ────────────────────────────────────────
  ["application", "official", "letter",
    { uz: "Ariza", en: "Application", ru: "Заявление" },
    { uz: "Rahbar nomiga ariza: ta’til, işga qabul, ötkaziş va boşqa sörovlar.", en: "Application to a manager: leave, hiring, transfer and other requests.", ru: "Заявление на имя руководителя: отпуск, приём, перевод и другие просьбы." }],
  ["explanatory-note", "official", "letter",
    { uz: "Tuşuntiriş xati", en: "Explanatory note", ru: "Объяснительная записка" },
    { uz: "Keçikiş, kelmaslik yoki boşqa holat böyiça rasmiy tuşuntiriş.", en: "A formal explanation of a delay, absence or other incident.", ru: "Официальное объяснение опоздания, отсутствия или другого случая." }],
  ["memo", "official", "letter",
    { uz: "Bildirişnoma (xizmat xati)", en: "Internal memo", ru: "Служебная записка" },
    { uz: "Taşkilot içida rahbarga taklif, sörov yoki ma’lumot.", en: "A proposal, request or report to a manager inside the organisation.", ru: "Предложение, просьба или информация руководителю внутри организации." }],
  ["power-of-attorney", "official", "contract",
    { uz: "Işonçnoma", en: "Power of attorney", ru: "Доверенность" },
    { uz: "Vakolatlar röyxati, muddat va imzolar bilan işonçnoma.", en: "Power of attorney with the list of powers, term and signatures.", ru: "Доверенность с перечнем полномочий, сроком и подписями." }],
  ["order", "official", "report",
    { uz: "Buyruq", en: "Order", ru: "Приказ" },
    { uz: "Rahbar buyruği: asos, «Buyuraman», topşiriqlar va mas’ullar.", en: "Director's order: grounds, instructions, owners and deadlines.", ru: "Приказ руководителя: основание, «Приказываю», поручения и ответственные." }],
  ["act", "official", "minutes",
    { uz: "Dalolatnoma", en: "Act (certificate of record)", ru: "Акт" },
    { uz: "Qabul qiliş, topşiriş, tekşiruv yoki hisobdan çiqariş dalolatnomasi.", en: "Act of acceptance, handover, inspection or write-off.", ru: "Акт приёма-передачи, проверки или списания." }],
  ["certificate", "official", "letter",
    { uz: "Ma’lumotnoma", en: "Certificate", ru: "Справка" },
    { uz: "Iş joyi, maoş yoki boşqa faktni tasdiqlovçi ma’lumotnoma.", en: "A certificate confirming employment, salary or another fact.", ru: "Справка с места работы, о зарплате или другом факте." }],
  ["reference", "official", "letter",
    { uz: "Tavsifnoma", en: "Character reference", ru: "Характеристика" },
    { uz: "Xodim haqida: faoliyati, yutuqlari va şaxsiy fazilatlari.", en: "About an employee: career, achievements and personal qualities.", ru: "О сотруднике: деятельность, достижения и личные качества." }],
  ["appeal", "official", "letter",
    { uz: "Murojaat (şikoyat)", en: "Appeal / complaint", ru: "Обращение (жалоба)" },
    { uz: "Davlat organi yoki taşkilotga aniq va xuşmuomala murojaat.", en: "A clear, polite appeal to a state body or organisation.", ru: "Чёткое и вежливое обращение в госорган или организацию." }],
  ["meeting-minutes", "official", "minutes",
    { uz: "Yiğiliş bayonnomasi", en: "Meeting minutes", ru: "Протокол собрания" },
    { uz: "Iştirokçilar, kun tartibi, eşitildi, qaror qilindi va mas’ullar.", en: "Attendees, agenda, discussion, decisions and owners.", ru: "Участники, повестка дня, слушали, постановили и ответственные." }],
  // ── Business ────────────────────────────────────────────────
  ["business-letter", "business", "letter",
    { uz: "Rasmiy xat", en: "Business letter", ru: "Деловое письмо" },
    { uz: "Blankali rasmiy xat: rekvizitlar, sana, raqam, murojaat va imzo.", en: "Letterhead business letter: details, date, reference, salutation and signature.", ru: "Деловое письмо на бланке: реквизиты, дата, номер, обращение и подпись." }],
  ["proposal", "business", "report",
    { uz: "Tijorat taklifi", en: "Commercial proposal", ru: "Коммерческое предложение" },
    { uz: "Muammo, yeçim, bosqiçlar, narx jadvali va aloqa ma’lumotlari.", en: "Problem, solution, stages, price table and contact details.", ru: "Проблема, решение, этапы, таблица цен и контакты." }],
  ["contract", "business", "contract",
    { uz: "Şartnoma", en: "Contract", ru: "Договор" },
    { uz: "Tomonlar, predmet, majburiyatlar, tölov, muddat va rekvizitlar. Huquqiy maslahat örnini bosmaydi.", en: "Parties, subject, obligations, payment, term and details. Not a substitute for legal advice.", ru: "Стороны, предмет, обязанности, оплата, срок и реквизиты. Не заменяет юридическую консультацию." }],
  ["report", "business", "report",
    { uz: "Hisobot", en: "Report", ru: "Отчёт" },
    { uz: "Qisqaça xulosa, natijalar jadvali, tahlil va tavsiyalar.", en: "Executive summary, results table, analysis and recommendations.", ru: "Краткое резюме, таблица результатов, анализ и рекомендации." }],
  ["business-plan", "business", "titlePage",
    { uz: "Biznes-reja", en: "Business plan", ru: "Бизнес-план" },
    { uz: "Bozor tahlili, marketing, moliyaviy reja va xavflar: bölimma-bölim yoziladi.", en: "Market, marketing, financial plan and risks, written section by section.", ru: "Рынок, маркетинг, финансовый план и риски: пишется по разделам." }],
  ["press-release", "business", "article",
    { uz: "Press-reliz", en: "Press release", ru: "Пресс-релиз" },
    { uz: "Yangilik sarlavhasi, asosiy fakt, iqtibos va OAV uçun aloqa.", en: "Headline, key facts, a quote and media contact.", ru: "Заголовок, ключевые факты, цитата и контакты для СМИ." }],
  ["job-description", "business", "contract",
    { uz: "Lavozim yöriqnomasi", en: "Job description", ru: "Должностная инструкция" },
    { uz: "Talablar, vazifalar, huquqlar va javobgarlik: tasdiqlaş bloki bilan.", en: "Requirements, duties, rights and responsibility, with an approval block.", ru: "Требования, обязанности, права и ответственность, с грифом утверждения." }],
  ["regulation", "business", "contract",
    { uz: "Nizom", en: "Regulation", ru: "Положение" },
    { uz: "Bölim, mukofotlaş yoki tanlov haqidagi içki nizom.", en: "Internal regulation on a department, bonuses or a competition.", ru: "Внутреннее положение об отделе, премировании или конкурсе." }],
  // ── Personal ────────────────────────────────────────────────
  ["cv", "personal", "cv",
    { uz: "CV (batafsil)", en: "CV", ru: "CV (подробное)" },
    { uz: "Ta’lim, iş tajribasi, loyihalar, könikmalar va tillar.", en: "Education, experience, projects, skills and languages in full detail.", ru: "Образование, опыт, проекты, навыки и языки." }],
  ["resume", "personal", "cv",
    { uz: "Rezyume (qisqa)", en: "Resume", ru: "Резюме (краткое)" },
    { uz: "Bir sahifalik rezyume: maqsad, tajriba, könikmalar va aloqa.", en: "One-page resume: objective, experience, skills and contact.", ru: "Резюме на одну страницу: цель, опыт, навыки и контакты." }],
  ["cover-letter", "personal", "letter",
    { uz: "Qöşimça xat (cover letter)", en: "Cover letter", ru: "Сопроводительное письмо" },
    { uz: "Işga ariza bilan yuboriladigan qisqa va ta’sirli xat.", en: "A short, persuasive letter sent with a job application.", ru: "Короткое убедительное письмо к отклику на вакансию." }],
  ["recommendation-letter", "personal", "letter",
    { uz: "Tavsiyanoma", en: "Recommendation letter", ru: "Рекомендательное письмо" },
    { uz: "Tavsiya beruvçi, nomzod bilan tanişlik, yutuqlar va tavsiya.", en: "Referee, relationship to the candidate, achievements and endorsement.", ru: "Рекомендатель, знакомство с кандидатом, достижения и рекомендация." }],
  ["invitation", "personal", "letter",
    { uz: "Taklifnoma", en: "Invitation", ru: "Приглашение" },
    { uz: "Tadbirga rasmiy taklif: sana, vaqt, joy va dastur.", en: "Formal invitation to an event: date, time, venue and programme.", ru: "Официальное приглашение: дата, время, место и программа." }],
  ["greeting", "personal", "letter",
    { uz: "Tabriknoma", en: "Congratulations", ru: "Поздравление" },
    { uz: "Yubiley, bayram yoki yutuq munosabati bilan tabrik.", en: "Congratulations on an anniversary, holiday or achievement.", ru: "Поздравление с юбилеем, праздником или достижением." }],
  ["thank-you-letter", "personal", "letter",
    { uz: "Minnatdorçilik xati", en: "Letter of thanks", ru: "Благодарственное письмо" },
    { uz: "Hamkor, xodim yoki homiyga rasmiy minnatdorçilik.", en: "Official thanks to a partner, employee or sponsor.", ru: "Официальная благодарность партнёру, сотруднику или спонсору." }],
];

export const TEMPLATES: readonly TemplateInfo[] = ENTRIES.map(([id, category, layout, title, description]) => ({
  id, category, layout, languages: ALL, format: "DOCX", title, description,
}));

/** Case-insensitive search over titles and descriptions in every language. */
export function searchTemplates(
  templates: readonly TemplateInfo[],
  query: string,
  category: TemplateCategory | "all" = "all",
): TemplateInfo[] {
  const raw = query.trim().toLocaleLowerCase();
  // Uzbek users type in current Latin (sh, oʻ), new Latin (ş, ö) or Cyrillic: compare in new Latin too.
  // No Set here: the Office 2016 pane (src/legacy, Internet Explorer 11) runs this too.
  const newLatin = raw ? toNewLatin(raw) : "";
  const queries = !raw ? [] : newLatin === raw ? [raw] : [raw, newLatin];
  return templates.filter((tpl) => {
    if (category !== "all" && tpl.category !== category) return false;
    if (!queries.length) return true;
    return [...Object.values(tpl.title), ...Object.values(tpl.description)].some((text) => {
      const lower = text.toLocaleLowerCase();
      const variants = [lower, toNewLatin(lower)];
      return queries.some((q) => variants.some((v) => v.includes(q)));
    });
  });
}
