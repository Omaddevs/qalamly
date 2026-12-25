// Builds the public site from landing/ into dist-site/: node scripts/build-site.mjs
// Every page gets one address per language (/support.html, /ru/support.html, /kk/support.html …) with the
// text already in the HTML, and what search engines and AI answer engines need: canonical, hreflang,
// social preview, structured data (with the questions and prices of the page), robots.txt, sitemap.xml,
// llms.txt and llms-full.txt. landing/ itself is never changed.

import { execFileSync } from "node:child_process";
import { cpSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { T } from "../landing/texts.mjs";
import * as kaa from "../landing/texts/kaa.mjs";
import * as kk from "../landing/texts/kk.mjs";
import * as ky from "../landing/texts/ky.mjs";
import * as tg from "../landing/texts/tg.mjs";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const SRC = join(ROOT, "landing");
const OUT = join(ROOT, "dist-site");
const SITE = "https://qalamly.uz";
// Languages with everything (texts, titles, documents) in one file of landing/texts/.
const FILES = { kaa, kk, ky, tg };
for (const [l, f] of Object.entries(FILES)) T[l] = f.t;
const LANGS = ["uz", "kaa", "kk", "ky", "tg", "ru", "en"];
// hreflang takes two-letter codes only, and Karakalpak has none: its pages are in the sitemap without it.
const HREFLANGS = LANGS.filter((l) => l.length === 2);
const LOCALE = { uz: "uz_UZ", kaa: "kaa_UZ", kk: "kk_KZ", ky: "ky_KG", tg: "tg_TJ", ru: "ru_RU", en: "en_US" };
// What the language button shows.
const CODE = { uz: "UZ", kaa: "QQ", kk: "KZ", ky: "KG", tg: "TJ", ru: "RU", en: "EN" };
const PAGES = ["index.html", "install.html", "support.html", "privacy.html", "terms.html"];

// Uzbek titles and descriptions are in the pages themselves.
const META = {
  ru: {
    "index.html": ["AI-помощник для Word, Excel и PowerPoint | qalamly", "AI-помощник внутри Word, Excel и PowerPoint: переводит текст, меняет кириллицу на латиницу, проверяет орфографию, пишет формулы и академические презентации. Начните бесплатно."],
    "install.html": ["Как установить qalamly в Word, Excel и PowerPoint: видеоинструкция", "Видеоинструкция: как добавить qalamly в Word, Excel и PowerPoint на Windows, Mac и в браузере. Кнопки показаны на русском, английском или узбекском, как у вас."],
    "support.html": ["Как установить qalamly в Word, Excel и PowerPoint — помощь", "Установка надстройки qalamly в Word, Excel и PowerPoint на Windows, Mac и в браузере: пошаговая и видеоинструкция, решение проблем, подписка и оплата."],
    "privacy.html": ["Политика конфиденциальности — qalamly", "Политика конфиденциальности надстройки qalamly для Word, Excel и PowerPoint: какие данные собираются, зачем они нужны и сколько хранятся."],
    "terms.html": ["Условия использования — qalamly", "Условия использования надстройки qalamly для Word, Excel и PowerPoint: аккаунт, подписка, оплата и возврат денег."],
  },
  en: {
    "index.html": ["AI assistant for Word, Excel and PowerPoint | qalamly", "An AI assistant inside Word, Excel and PowerPoint: translates text, converts Uzbek Cyrillic to Latin, checks spelling, writes formulas and academic presentations. Start free."],
    "install.html": ["Install qalamly in Word, Excel and PowerPoint: video guide", "Video guide: add qalamly to Word, Excel and PowerPoint on Windows, Mac and the web. Buttons are shown in English, Russian or Uzbek, as on your computer."],
    "support.html": ["How to install qalamly in Word, Excel and PowerPoint — help", "Install the qalamly add-in in Word, Excel and PowerPoint on Windows, Mac and the web: step-by-step and video guides, troubleshooting, subscription and payment."],
    "privacy.html": ["Privacy policy — qalamly", "Privacy policy of the qalamly add-in for Word, Excel and PowerPoint: what data is collected, why it is needed and how long it is kept."],
    "terms.html": ["Terms of use — qalamly", "Terms of use of the qalamly add-in for Word, Excel and PowerPoint: account, subscription, payment and refunds."],
  },
};

const esc = (s) => s.replace(/&(?!#?\w+;)/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
const urlOf = (lang, page) => `${SITE}/${lang === "uz" ? "" : `${lang}/`}${page === "index.html" ? "" : page}`;

/** data-i18n-attr="aria-label:key": the same for an attribute's value. */
function translateAttrs(html, lang, page) {
  return html.replace(/<[a-z][^>]*\bdata-i18n-attr="([\w-]+):([^"]+)"[^>]*>/g, (tag, name, key) => {
    if (!(key in T[lang])) throw new Error(`${page}: no ${lang} text for ${key}`);
    return tag.replace(new RegExp(` ${name}="[^"]*"`), () => ` ${name}="${esc(T[lang][key])}"`);
  });
}

/** Where the <name> element whose content starts at `start` closes, counting nested ones. */
function closeOf(html, name, start) {
  const same = new RegExp(`<(/?)${name}\\b[^>]*>`, "g");
  same.lastIndex = start;
  let depth = 1;
  let end = -1;
  for (let t; depth && (t = same.exec(html)); ) {
    depth += t[1] ? -1 : 1;
    end = t.index;
  }
  return depth ? -1 : end;
}

const OPEN = /<([a-z][a-z0-9]*)\b[^>]*\bdata-i18n="([^"]+)"[^>]*>/g;

/** Put the dictionary's text into every element with data-i18n. Missing keys stop the build. */
function translate(html, lang, page) {
  const open = new RegExp(OPEN);
  let out = "";
  let at = 0;
  const missing = [];
  for (let m; (m = open.exec(html)); ) {
    const [tag, name, key] = m;
    const start = m.index + tag.length;
    const end = closeOf(html, name, start);
    if (end < 0) throw new Error(`${page}: <${name} data-i18n="${key}"> is not closed`);
    if (!(key in T[lang])) { missing.push(key); continue; }
    out += html.slice(at, start) + T[lang][key];
    at = open.lastIndex = end;
  }
  if (missing.length) throw new Error(`${page}: no ${lang} text for ${[...new Set(missing)].join(", ")}`);
  return out + html.slice(at);
}

// ── What the landing page says, as plain text, for structured data and llms.txt ──

/** The Uzbek texts are the source HTML itself: key → content, and data-i18n-attr values. */
const UZ = (() => {
  const html = readFileSync(join(SRC, "index.html"), "utf8");
  const out = {};
  const open = new RegExp(OPEN);
  for (let m; (m = open.exec(html)); ) {
    const start = m.index + m[0].length;
    if (!(m[2] in out)) out[m[2]] = html.slice(start, closeOf(html, m[1], start));
  }
  for (const [tag, name, key] of html.matchAll(/<[a-z][^>]*\bdata-i18n-attr="([\w-]+):([^"]+)"[^>]*>/g)) {
    const v = new RegExp(` ${name}="([^"]*)"`).exec(tag);
    if (v && !(key in out)) out[key] = v[1];
  }
  return out;
})();
const plain = (h) => h.replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&").replace(/\s+/g, " ").trim();
const say = (lang, key) => plain((lang === "uz" ? UZ : T[lang])[key] ?? "");
const FAQ = Object.keys(UZ).filter((k) => /^d\.q\d+$/.test(k)).map((k) => [k, k.replace("q", "a")]);
const FEATURES = Object.keys(UZ).filter((k) => /^d\.r\d+$/.test(k));
// The page's default prices (the API may later show others): tier → [name key, so'm a month, what it gives].
const PRICES = Object.fromEntries([...readFileSync(join(SRC, "index.html"), "utf8").matchAll(/data-pr-price="(\w+)">([\d\s\u00a0]+)</g)].map(([, id, n]) => [id, Number(n.replace(/\D/g, ""))]));
const INDEX = readFileSync(join(SRC, "index.html"), "utf8");
const UNITS = Object.fromEntries([...INDEX.matchAll(/data-pr-units="(\w+)">(\d+)</g)].map(([, id, n]) => [id, Number(n)]));
const DAILY = Number((/data-pr-daily>([\d\s\u00a0]+)</.exec(INDEX)?.[1] ?? "").replace(/\D/g, ""));
const WEEKLY = Number(/data-pr-free>(\d+)</.exec(INDEX)?.[1]);
// What a tier gives, in words: the ticks, then what the units come to in Word, Excel and PowerPoint.
const tierText = (id) => (lang) => {
  const apps = `Word: ${say(lang, `d.pr.w.${id}`)}. Excel: ${say(lang, `d.pr.x.${id}`)}. PowerPoint: ${say(lang, `d.pr.p.${id}`)}.`;
  return id === "free"
    ? `${say(lang, "d.pr.w.always")}. ${WEEKLY} ${say(lang, "d.pr.week")}. ${apps}`
    : `${new Intl.NumberFormat("ru-RU").format(DAILY).replace(/\s/g, " ")} ${say(lang, "d.pr.daily")}. ${UNITS[id]} ${say(lang, "d.pr.month")}. ${apps}`;
};
const TIERS = [["free", "pr.free.t", 0, tierText("free")], ...Object.entries(PRICES).map(([id, n]) => [id, `pr.${id}.t`, n, tierText(id)])];
const tierName = (lang, key) => say(lang, key) || key.split(".")[1].replace(/^./, (c) => c.toUpperCase());
if (!FAQ.length || FEATURES.length < 5 || TIERS.length < 3 || !DAILY || !WEEKLY || Object.keys(UNITS).length !== TIERS.length - 1) throw new Error("index.html: questions, features or prices not found");

function structuredData(lang, page, title, description) {
  const org = {
    "@type": "Organization", "@id": `${SITE}/#org`, name: "qalamly", url: `${SITE}/`, logo: `${SITE}/assets/icon-512.png`,
    sameAs: ["https://t.me/qalamai_uz"],
    contactPoint: { "@type": "ContactPoint", contactType: "customer support", url: "https://t.me/omadbek_egamberdiyev", availableLanguage: ["uz", "ru", "en"] },
  };
  const site = { "@type": "WebSite", "@id": `${SITE}/#site`, name: "qalamly", alternateName: "qalamly.uz", url: `${SITE}/`, publisher: { "@id": org["@id"] }, inLanguage: LANGS };
  const url = urlOf(lang, page);
  const graph = page === "index.html"
    ? [org, site, {
        "@type": "SoftwareApplication",
        name: "qalamly",
        url,
        description,
        image: `${SITE}/assets/og-${lang}.png`,
        applicationCategory: "BusinessApplication",
        operatingSystem: "Windows, macOS, Web",
        softwareRequirements: "Microsoft Word / Excel 2016+, PowerPoint (Microsoft 365, Office 2024), Microsoft 365",
        inLanguage: LANGS,
        featureList: FEATURES.map((k) => `${say(lang, k)}: ${say(lang, `${k}.d`)}`),
        offers: TIERS.map(([, name, price, what]) => ({
          "@type": "Offer",
          name: tierName(lang, name),
          price: String(price),
          priceCurrency: "UZS",
          description: what(lang),
          ...(price ? { priceSpecification: { "@type": "UnitPriceSpecification", price, priceCurrency: "UZS", unitCode: "MON" } } : {}),
        })),
        publisher: { "@id": org["@id"] },
      }, {
        "@type": "FAQPage",
        inLanguage: lang,
        mainEntity: FAQ.map(([q, a]) => ({ "@type": "Question", name: say(lang, q), acceptedAnswer: { "@type": "Answer", text: say(lang, a) } })),
      }]
    : [{
        "@type": "BreadcrumbList",
        itemListElement: [
          { "@type": "ListItem", position: 1, name: "qalamly", item: urlOf(lang, "index.html") },
          { "@type": "ListItem", position: 2, name: title.replace(/ — qalamly$/, ""), item: url },
        ],
      }];
  return JSON.stringify({ "@context": "https://schema.org", "@graph": graph }).replace(/</g, "\\u003c");
}

// "/" opens in the language the visitor picked in the menu, and old ?lang=ru links keep working.
// Nothing is guessed from the browser: search engines must get Uzbek here.
const langScript = (page) => `<script>(function(){var q=/[?&]lang=(${LANGS.join("|")})\\b/.exec(location.search),l="";if(q)l=q[1];else try{l=localStorage.getItem("qalam-lang-pick")}catch(e){}if(/^(${LANGS.slice(1).join("|")})$/.test(l))location.replace("/"+l+"/${page === "index.html" ? "" : page}"+location.hash)})()</script>`;

function build(page, lang) {
  let html = readFileSync(join(SRC, page), "utf8");
  if (lang !== "uz") {
    const [title, description] = (FILES[lang]?.meta ?? META[lang])[page];
    html = translate(translateAttrs(html, lang, page), lang, page)
      .replace('<html lang="uz">', `<html lang="${lang}">`)
      .replace(/<title>.*?<\/title>/, () => `<title>${esc(title)}</title>`)
      .replace(/(<meta name="description" content=")[^"]*/, (_, a) => a + esc(description))
      .replace(/(data-set-lang="(\w+)"[^>]*aria-checked=")\w+/g, (_, a, l) => a + (l === lang))
      .replace('<span class="lang-code">UZ</span>', `<span class="lang-code">${CODE[lang]}</span>`);
  }
  // The documents hold one article per language: keep this page's.
  const own = FILES[lang]?.docs[page];
  if (own) html = html.replace(/<article data-lang="uz"[\s\S]*?<\/article>/, () => `<article data-lang="${lang}" lang="${lang}">${own}\n  </article>`);
  html = html.replace(/<article data-lang="(\w+)"[\s\S]*?<\/article>\s*/g, (all, l) => (l === lang ? all.replace(/^<article data-lang="\w+"(?: class="on")?/, `<article data-lang="${l}" class="on"`) : ""));
  // /ru/, /en/ and the others share the files at the root.
  html = html.replace(/\b(href|src)="(assets\/|manifest|qalamly-windows)/g, '$1="/$2');

  const title = /<title>(.*?)<\/title>/.exec(html)[1];
  const description = /<meta name="description" content="([^"]*)"/.exec(html)[1];
  const image = `${SITE}/assets/og-${lang}.png`;
  const head = [
    `<link rel="canonical" href="${urlOf(lang, page)}">`,
    ...(HREFLANGS.includes(lang) ? [
      ...HREFLANGS.map((l) => `<link rel="alternate" hreflang="${l}" href="${urlOf(l, page)}">`),
      `<link rel="alternate" hreflang="x-default" href="${urlOf("uz", page)}">`,
    ] : []),
    '<meta name="robots" content="index, follow, max-image-preview:large">',
    '<meta property="og:type" content="website">',
    '<meta property="og:site_name" content="qalamly">',
    `<meta property="og:locale" content="${LOCALE[lang]}">`,
    ...LANGS.filter((l) => l !== lang).map((l) => `<meta property="og:locale:alternate" content="${LOCALE[l]}">`),
    `<meta property="og:url" content="${urlOf(lang, page)}">`,
    `<meta property="og:title" content="${title}">`,
    `<meta property="og:description" content="${description}">`,
    `<meta property="og:image" content="${image}">`,
    '<meta property="og:image:width" content="1200">',
    '<meta property="og:image:height" content="630">',
    '<meta name="twitter:card" content="summary_large_image">',
    `<script type="application/ld+json">${structuredData(lang, page, title, description)}</script>`,
  ];
  if (lang === "uz") html = html.replace('<meta charset="utf-8">', () => `<meta charset="utf-8">\n  ${langScript(page)}`);
  html = html.replace("</head>", () => `  ${head.join("\n  ")}\n</head>`);

  const dir = lang === "uz" ? OUT : join(OUT, lang);
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, page), html);
  return html;
}

// A text missing in one language would otherwise show up only on its page.
for (const l of Object.keys(FILES)) {
  const lost = Object.keys(T.ru).filter((k) => !(k in T[l]));
  if (lost.length) throw new Error(`landing/texts/${l}.mjs has no ${lost.join(", ")}`);
}

rmSync(OUT, { recursive: true, force: true });
cpSync(SRC, OUT, { recursive: true, filter: (f) => !/(README\.md|texts|texts\.mjs|\.DS_Store)$/.test(f) });
const built = {};
for (const page of PAGES) for (const lang of LANGS) built[`${lang}/${page}`] = build(page, lang);

// The admin panel is kept out by its noindex header, which a crawler must be able to read.
// AI crawlers are named too: answer engines (ChatGPT, Claude, Perplexity, Gemini) may quote the site.
const AI_BOTS = ["GPTBot", "OAI-SearchBot", "ChatGPT-User", "ClaudeBot", "Claude-SearchBot", "Claude-User", "PerplexityBot", "Perplexity-User", "Google-Extended", "Applebot-Extended", "YandexAdditional"];
writeFileSync(join(OUT, "robots.txt"), `User-agent: *\nAllow: /\n\n${AI_BOTS.map((b) => `User-agent: ${b}`).join("\n")}\nAllow: /\n\nSitemap: ${SITE}/sitemap.xml\n`);

/** The day a page last changed in git: its HTML or its texts. Nothing when git can't say. */
function lastmod(page, lang) {
  const files = [`landing/${page}`, lang === "ru" || lang === "en" ? "landing/texts.mjs" : FILES[lang] ? `landing/texts/${lang}.mjs` : null].filter(Boolean);
  try {
    return execFileSync("git", ["log", "-1", "--format=%cs", "--", ...files], { cwd: ROOT, encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim();
  } catch {
    return "";
  }
}
const alternates = (page) => [...HREFLANGS.map((l) => [l, l]), ["x-default", "uz"]].map(([code, l]) => `    <xhtml:link rel="alternate" hreflang="${code}" href="${urlOf(l, page)}"/>`).join("\n");
const entries = PAGES.flatMap((page) => LANGS.map((lang) => {
  const day = lastmod(page, lang);
  return `  <url>\n    <loc>${urlOf(lang, page)}</loc>\n${day ? `    <lastmod>${day}</lastmod>\n` : ""}${HREFLANGS.includes(lang) ? `${alternates(page)}\n` : ""}  </url>`;
}));
writeFileSync(join(OUT, "sitemap.xml"), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9" xmlns:xhtml="http://www.w3.org/1999/xhtml">\n${entries.join("\n")}\n</urlset>\n`);

// ── llms.txt (llmstxt.org): what qalamly is, for AI assistants that answer questions about it ──

const LLM_LANGS = ["en", "uz", "ru"];
const HEAD = { en: "English", uz: "Oʻzbekcha", ru: "Русский" };
const metaOf = (lang, page) => (lang === "uz" ? [/<title>(.*?)<\/title>/.exec(built[`uz/${page}`])[1], /<meta name="description" content="([^"]*)"/.exec(built[`uz/${page}`])[1]] : (FILES[lang]?.meta ?? META[lang])[page]);
const som = (n) => new Intl.NumberFormat("ru-RU").format(n).replace(/\s/g, " ");

/** A rough Markdown of a document article: headings, lists, paragraphs. */
function markdown(html) {
  return html
    .replace(/<summary[^>]*>([\s\S]*?)<\/summary>/g, "\n#### $1\n")
    .replace(/<h3[^>]*>([\s\S]*?)<\/h3>/g, "\n### $1\n")
    .replace(/<li[^>]*>/g, "\n- ")
    .replace(/<\/(p|ol|ul|div|details|table|tr)>|<br\s*\/?>/g, "\n")
    .replace(/<code>([\s\S]*?)<\/code>/g, "`$1`")
    .replace(/<\/a>/g, "</a> ")
    .split("\n").map((line) => (/^(#+ |- )/.test(line.trim()) ? line.trim().replace(/^(#+ |- )(.*)$/, (_, a, b) => a + plain(b)) : plain(line))).join("\n")
    .replace(/\n{3,}/g, "\n\n").replace(/^(- .*)\n\n(?=- )/gm, "$1\n").replace(/ ([.,;:])(?=\s|$)/g, "$1").trim();
}

function about(lang) {
  const [title, description] = metaOf(lang, "index.html");
  return [
    `## ${HEAD[lang]}`,
    "",
    `${plain(title)}. ${plain(description)}`,
    "",
    `### ${say(lang, "d.can.t")}`,
    ...FEATURES.map((k) => `- **${say(lang, k)}**: ${say(lang, `${k}.d`)}`),
    "",
    `### ${say(lang, "d.pr.t")}`,
    say(lang, "d.pr.p"),
    "",
    ...TIERS.map(([, name, price, what]) => `- **${tierName(lang, name)}**: ${som(price)} ${say(lang, price ? "pr.month" : "pr.sum")}. ${what(lang)}`),
    "",
    say(lang, "d.pr.note"),
    "",
    `### ${say(lang, "nav.faq")}`,
    ...FAQ.flatMap(([q, a]) => [`**${say(lang, q)}**`, say(lang, a), ""]),
    `${urlOf(lang, "index.html")}`,
  ].join("\n");
}

const pagesList = (lang) => PAGES.map((page) => `- [${plain(metaOf(lang, page)[0])}](${urlOf(lang, page)}): ${plain(metaOf(lang, page)[1])}`).join("\n");
const intro = `# qalamly\n\n> ${plain(metaOf("en", "index.html")[1])} Made in Uzbekistan for Uzbek, Karakalpak, Kazakh, Kyrgyz, Tajik, Russian and English speakers. Site: ${SITE}/\n\nqalamly is an add-in (plugin) for Microsoft Word and Excel 2016, 2019, 2021, 2024 and Microsoft 365, and for PowerPoint in Microsoft 365 and Office 2024, on Windows, Mac and the web. It is not a separate app: a qalamly button appears inside Word, Excel and PowerPoint. In PowerPoint it writes academic presentations into the user's own template. The site is also in ${LANGS.filter((l) => !LLM_LANGS.includes(l)).map((l) => urlOf(l, "index.html")).join(", ")}.\n`;
writeFileSync(join(OUT, "llms.txt"), [
  intro,
  "## Pages",
  ...LLM_LANGS.map((l) => `\n### ${HEAD[l]}\n${pagesList(l)}`),
  "",
  "## Optional",
  `- [Full text: features, prices, questions and the install guide in English, Uzbek and Russian](${SITE}/llms-full.txt)`,
  `- [Telegram channel](https://t.me/qalamai_uz)`,
  "",
].join("\n"));
const supportOf = (lang) => markdown(/<article data-lang="\w+" class="on"[^>]*>([\s\S]*?)<\/article>/.exec(built[`${lang}/support.html`])[1]);
writeFileSync(join(OUT, "llms-full.txt"), [intro, ...LLM_LANGS.flatMap((l) => [about(l), "", `### ${plain(metaOf(l, "support.html")[0])}`, "", supportOf(l), ""])].join("\n"));

// ── IndexNow: Bing and Yandex learn about changed pages at once (npm run site:indexnow after a deploy) ──
const INDEXNOW_KEY = "7c1f4e9a2b8d4f63a5e0c9b1d2f7a8e4";
writeFileSync(join(OUT, `${INDEXNOW_KEY}.txt`), INDEXNOW_KEY);

for (const l of LANGS) if (!existsSync(join(OUT, `assets/og-${l}.png`))) throw new Error(`assets/og-${l}.png is missing`);
console.log(`dist-site: ${PAGES.length * LANGS.length} pages, robots.txt, sitemap.xml, llms.txt, llms-full.txt`);
