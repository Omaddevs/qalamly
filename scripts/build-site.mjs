// Builds the public site from landing/ into dist-site/: node scripts/build-site.mjs
// Every page gets one address per language (/support.html, /ru/support.html, /kk/support.html …) with the
// text already in the HTML, and what search engines need: canonical, hreflang, social preview,
// structured data, robots.txt and sitemap.xml. landing/ itself is never changed.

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
const PAGES = ["index.html", "support.html", "privacy.html", "terms.html"];

// Uzbek titles and descriptions are in the pages themselves.
const META = {
  ru: {
    "index.html": ["AI-помощник для Word и Excel: перевод, формулы | qalamly", "AI-помощник внутри Word и Excel: переводит текст, меняет кириллицу на латиницу, проверяет орфографию, пишет формулы и строит диаграммы. Начните бесплатно."],
    "support.html": ["Как установить qalamly в Word и Excel — помощь", "Установка надстройки qalamly в Word и Excel на Windows, Mac и в браузере: пошаговая и видеоинструкция, решение проблем, подписка и оплата."],
    "privacy.html": ["Политика конфиденциальности — qalamly", "Политика конфиденциальности надстройки qalamly для Word и Excel: какие данные собираются, зачем они нужны и сколько хранятся."],
    "terms.html": ["Условия использования — qalamly", "Условия использования надстройки qalamly для Word и Excel: аккаунт, подписка, оплата и возврат денег."],
  },
  en: {
    "index.html": ["AI assistant for Word and Excel: translate, write | qalamly", "An AI assistant inside Word and Excel: translates text, converts Uzbek Cyrillic to Latin, checks spelling, writes formulas and builds charts. Start free."],
    "support.html": ["How to install qalamly in Word and Excel — help", "Install the qalamly add-in in Word and Excel on Windows, Mac and the web: step-by-step and video guides, troubleshooting, subscription and payment."],
    "privacy.html": ["Privacy policy — qalamly", "Privacy policy of the qalamly add-in for Word and Excel: what data is collected, why it is needed and how long it is kept."],
    "terms.html": ["Terms of use — qalamly", "Terms of use of the qalamly add-in for Word and Excel: account, subscription, payment and refunds."],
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

/** Put the dictionary's text into every element with data-i18n. Missing keys stop the build. */
function translate(html, lang, page) {
  const open = /<([a-z][a-z0-9]*)\b[^>]*\bdata-i18n="([^"]+)"[^>]*>/g;
  let out = "";
  let at = 0;
  const missing = [];
  for (let m; (m = open.exec(html)); ) {
    const [tag, name, key] = m;
    const start = m.index + tag.length;
    const same = new RegExp(`<(/?)${name}\\b[^>]*>`, "g");
    same.lastIndex = start;
    let depth = 1;
    let end = -1;
    for (let t; depth && (t = same.exec(html)); ) {
      depth += t[1] ? -1 : 1;
      end = t.index;
    }
    if (depth) throw new Error(`${page}: <${name} data-i18n="${key}"> is not closed`);
    if (!(key in T[lang])) { missing.push(key); continue; }
    out += html.slice(at, start) + T[lang][key];
    at = open.lastIndex = end;
  }
  if (missing.length) throw new Error(`${page}: no ${lang} text for ${[...new Set(missing)].join(", ")}`);
  return out + html.slice(at);
}

function structuredData(lang, page, title, description) {
  const org = { "@type": "Organization", "@id": `${SITE}/#org`, name: "qalamly", url: `${SITE}/`, logo: `${SITE}/assets/icon-512.png`, sameAs: ["https://t.me/qalamai_uz"] };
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
        softwareRequirements: "Microsoft Word / Excel 2016+, Microsoft 365",
        inLanguage: LANGS,
        offers: { "@type": "Offer", price: "0", priceCurrency: "UZS" },
        publisher: { "@id": org["@id"] },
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
}

// A text missing in one language would otherwise show up only on its page.
for (const l of Object.keys(FILES)) {
  const lost = Object.keys(T.ru).filter((k) => !(k in T[l]));
  if (lost.length) throw new Error(`landing/texts/${l}.mjs has no ${lost.join(", ")}`);
}

rmSync(OUT, { recursive: true, force: true });
cpSync(SRC, OUT, { recursive: true, filter: (f) => !/(README\.md|texts|texts\.mjs|\.DS_Store)$/.test(f) });
for (const page of PAGES) for (const lang of LANGS) build(page, lang);

// The admin panel is kept out by its noindex header, which a crawler must be able to read.
writeFileSync(join(OUT, "robots.txt"), `User-agent: *\nAllow: /\n\nSitemap: ${SITE}/sitemap.xml\n`);
const alternates = (page) => [...HREFLANGS.map((l) => [l, l]), ["x-default", "uz"]].map(([code, l]) => `    <xhtml:link rel="alternate" hreflang="${code}" href="${urlOf(l, page)}"/>`).join("\n");
const entries = PAGES.flatMap((page) => LANGS.map((lang) => `  <url>\n    <loc>${urlOf(lang, page)}</loc>\n${HREFLANGS.includes(lang) ? `${alternates(page)}\n` : ""}  </url>`));
writeFileSync(join(OUT, "sitemap.xml"), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9" xmlns:xhtml="http://www.w3.org/1999/xhtml">\n${entries.join("\n")}\n</urlset>\n`);

for (const l of LANGS) if (!existsSync(join(OUT, `assets/og-${l}.png`))) throw new Error(`assets/og-${l}.png is missing`);
console.log(`dist-site: ${PAGES.length * LANGS.length} pages, robots.txt, sitemap.xml`);
