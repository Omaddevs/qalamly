import type { Locale } from "../../i18n";
import { convert, detectScript } from "../transliteration/alifbo";

const toNewLatin = (text: string) => convert(text, detectScript(text), "new");

// Built-in template catalogue (metadata only). In a later version the same
// shape is served by the backend (GET /templates), so templates can be managed
// without shipping a new add-in build.

export type TemplateCategory = "academic" | "business" | "personal";
export const TEMPLATE_CATEGORIES: readonly TemplateCategory[] = ["academic", "business", "personal"];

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

export const TEMPLATES: readonly TemplateInfo[] = [
  // ── Academic ────────────────────────────────────────────────
  {
    id: "independent-work", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Mustaqil iş", en: "Independent work", ru: "Самостоятельная работа" },
    description: {
      uz: "Titul varaği, reja, kiriş, asosiy qism, xulosa va adabiyotlar röyxati.",
      en: "Title page, outline, introduction, main part, conclusion and references.",
      ru: "Титульный лист, план, введение, основная часть, заключение и литература.",
    },
  },
  {
    id: "coursework", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Kurs işi", en: "Coursework", ru: "Курсовая работа" },
    description: {
      uz: "Boblar va paragraflarga bölingan kurs işi tuzilmasi, mundarija bilan.",
      en: "Coursework structure with chapters, sections and a table of contents.",
      ru: "Структура курсовой работы с главами, параграфами и оглавлением.",
    },
  },
  {
    id: "bachelor-thesis", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Bitiruv malakaviy işi (bakalavr)", en: "Bachelor's thesis", ru: "Выпускная квалификационная работа (бакалавр)" },
    description: {
      uz: "Annotatsiya, kiriş, uç bob, xulosa, adabiyotlar va ilovalar.",
      en: "Abstract, introduction, three chapters, conclusion, references and appendices.",
      ru: "Аннотация, введение, три главы, заключение, литература и приложения.",
    },
  },
  {
    id: "master-thesis", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Magistrlik dissertatsiyasi", en: "Master's thesis", ru: "Магистерская диссертация" },
    description: {
      uz: "Mavzuning dolzarbligi, maqsad va vazifalar, ilmiy yangilik, boblar va xulosa.",
      en: "Relevance, aims and objectives, novelty, chapters and conclusion.",
      ru: "Актуальность, цели и задачи, научная новизна, главы и заключение.",
    },
  },
  {
    id: "dissertation", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Dissertatsiya", en: "Dissertation", ru: "Диссертация" },
    description: {
      uz: "Doktorlik (PhD/DSc) dissertatsiyasi tuzilmasi: avtoreferat bölimlari bilan.",
      en: "Doctoral (PhD/DSc) dissertation structure, including summary sections.",
      ru: "Структура докторской (PhD/DSc) диссертации с разделами автореферата.",
    },
  },
  {
    id: "research-article", category: "academic", layout: "article", languages: ALL, format: "DOCX",
    title: { uz: "Ilmiy maqola", en: "Research article", ru: "Научная статья" },
    description: {
      uz: "Annotatsiya, kalit sözlar, kiriş, metodlar, natijalar, muhokama, adabiyotlar.",
      en: "Abstract, keywords, introduction, methods, results, discussion, references.",
      ru: "Аннотация, ключевые слова, введение, методы, результаты, обсуждение, литература.",
    },
  },
  {
    id: "abstract", category: "academic", layout: "titlePage", languages: ALL, format: "DOCX",
    title: { uz: "Referat", en: "Abstract (essay)", ru: "Реферат" },
    description: {
      uz: "Titul varaği, mundarija, kiriş, mavzu böyiça bölimlar va xulosa.",
      en: "Title page, contents, introduction, topic sections and conclusion.",
      ru: "Титульный лист, содержание, введение, разделы по теме и заключение.",
    },
  },
  {
    id: "textbook", category: "academic", layout: "report", languages: ALL, format: "DOCX",
    title: { uz: "Darslik", en: "Textbook", ru: "Учебник" },
    description: {
      uz: "Boblar, mavzular, nazorat savollari va glossariy bilan darslik tuzilmasi.",
      en: "Textbook structure with chapters, topics, review questions and a glossary.",
      ru: "Структура учебника: главы, темы, контрольные вопросы и глоссарий.",
    },
  },
  {
    id: "study-guide", category: "academic", layout: "report", languages: ALL, format: "DOCX",
    title: { uz: "Öquv qöllanma", en: "Study guide", ru: "Учебное пособие" },
    description: {
      uz: "Mavzular böyiça qisqa nazariya, misollar, topşiriqlar va testlar.",
      en: "Short theory per topic, examples, assignments and tests.",
      ru: "Краткая теория по темам, примеры, задания и тесты.",
    },
  },
  {
    id: "presentation-notes", category: "academic", layout: "slides", languages: ALL, format: "DOCX",
    title: { uz: "Taqdimot matni", en: "Presentation script", ru: "Текст к презентации" },
    description: {
      uz: "Har bir slayd uçun sarlavha, asosiy fikrlar va sözlovçi matni.",
      en: "Per-slide title, key points and speaker notes.",
      ru: "Для каждого слайда: заголовок, тезисы и текст выступления.",
    },
  },
  // ── Business ────────────────────────────────────────────────
  {
    id: "business-letter", category: "business", layout: "letter", languages: ALL, format: "DOCX",
    title: { uz: "Rasmiy xat", en: "Business letter", ru: "Деловое письмо" },
    description: {
      uz: "Blankali rasmiy xat: rekvizitlar, sana, raqam, murojaat va imzo.",
      en: "Letterhead business letter: details, date, reference, salutation and signature.",
      ru: "Деловое письмо на бланке: реквизиты, дата, номер, обращение и подпись.",
    },
  },
  {
    id: "application", category: "business", layout: "letter", languages: ALL, format: "DOCX",
    title: { uz: "Ariza", en: "Official application", ru: "Заявление" },
    description: {
      uz: "Rahbar nomiga ariza: kimga, kimdan, matn, sana va imzo.",
      en: "Application addressed to a manager: to, from, body, date and signature.",
      ru: "Заявление на имя руководителя: кому, от кого, текст, дата и подпись.",
    },
  },
  {
    id: "report", category: "business", layout: "report", languages: ALL, format: "DOCX",
    title: { uz: "Hisobot", en: "Report", ru: "Отчёт" },
    description: {
      uz: "Qisqaça xulosa, natijalar, jadvallar, tahlil va tavsiyalar.",
      en: "Executive summary, results, tables, analysis and recommendations.",
      ru: "Краткое резюме, результаты, таблицы, анализ и рекомендации.",
    },
  },
  {
    id: "meeting-minutes", category: "business", layout: "minutes", languages: ALL, format: "DOCX",
    title: { uz: "Yiğiliş bayonnomasi", en: "Meeting minutes", ru: "Протокол собрания" },
    description: {
      uz: "Iştirokçilar, kun tartibi, eşitildi, qaror qilindi va mas’ullar.",
      en: "Attendees, agenda, discussion, decisions and owners.",
      ru: "Участники, повестка дня, слушали, постановили и ответственные.",
    },
  },
  {
    id: "contract", category: "business", layout: "contract", languages: ALL, format: "DOCX",
    title: { uz: "Şartnoma şabloni", en: "Contract template", ru: "Шаблон договора" },
    description: {
      uz: "Tomonlar, şartnoma predmeti, majburiyatlar, tölov, muddat va rekvizitlar. Huquqiy maslahat örnini bosmaydi.",
      en: "Parties, subject, obligations, payment, term and details. Not a substitute for legal advice.",
      ru: "Стороны, предмет, обязанности, оплата, срок и реквизиты. Не заменяет юридическую консультацию.",
    },
  },
  {
    id: "proposal", category: "business", layout: "report", languages: ALL, format: "DOCX",
    title: { uz: "Tijorat taklifi", en: "Proposal", ru: "Коммерческое предложение" },
    description: {
      uz: "Muammo, taklif etilayotgan yeçim, bosqiçlar, narx va aloqa ma’lumotlari.",
      en: "Problem, proposed solution, timeline, pricing and contact details.",
      ru: "Проблема, предлагаемое решение, этапы, стоимость и контакты.",
    },
  },
  // ── Personal ────────────────────────────────────────────────
  {
    id: "cv", category: "personal", layout: "cv", languages: ALL, format: "DOCX",
    title: { uz: "CV (rezyume, batafsil)", en: "CV", ru: "CV (подробное)" },
    description: {
      uz: "Ta’lim, iş tajribasi, ilmiy işlar, könikmalar va tillar: batafsil format.",
      en: "Education, experience, publications, skills and languages in full detail.",
      ru: "Образование, опыт, публикации, навыки и языки в подробном формате.",
    },
  },
  {
    id: "resume", category: "personal", layout: "cv", languages: ALL, format: "DOCX",
    title: { uz: "Rezyume (qisqa)", en: "Resume", ru: "Резюме (краткое)" },
    description: {
      uz: "Bir sahifalik rezyume: maqsad, tajriba, könikmalar va aloqa.",
      en: "One-page resume: objective, experience, skills and contact.",
      ru: "Резюме на одну страницу: цель, опыт, навыки и контакты.",
    },
  },
  {
    id: "recommendation-letter", category: "personal", layout: "letter", languages: ALL, format: "DOCX",
    title: { uz: "Tavsiyanoma", en: "Recommendation letter", ru: "Рекомендательное письмо" },
    description: {
      uz: "Tavsiya beruvçi, nomzod bilan tanişlik, yutuqlar va tavsiya.",
      en: "Referee, relationship to the candidate, achievements and endorsement.",
      ru: "Рекомендатель, знакомство с кандидатом, достижения и рекомендация.",
    },
  },
];

/** Case-insensitive search over titles and descriptions in every language. */
export function searchTemplates(
  templates: readonly TemplateInfo[],
  query: string,
  category: TemplateCategory | "all" = "all",
): TemplateInfo[] {
  const raw = query.trim().toLocaleLowerCase();
  // Uzbek users type in current Latin (sh, oʻ), new Latin (ş, ö) or Cyrillic: compare in new Latin too.
  const queries = raw ? [...new Set([raw, toNewLatin(raw)])] : [];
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
