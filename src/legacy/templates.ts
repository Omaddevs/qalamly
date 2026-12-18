// Templates in the lite pane: the main app's catalogue and AI writer (src/modules/templates), the
// document put into Word as HTML (Word makes its own headings, lists and tables of it). The main
// app builds a .docx in the browser, which Internet Explorer cannot; so no cover page styles or
// table of contents field here, and no "open as a new document" (WordApi 1.3).

import { blueprintOf } from "../modules/templates/blueprints";
import { TEMPLATE_CATEGORIES, TEMPLATES, type TemplateInfo } from "../modules/templates/catalog";
import { convert, detectScript } from "../modules/transliteration/alifbo";
import type { Ctx } from "./kit";
import { mdToText, tplToHtml, type TplLook } from "./md";

type DocLang = "uz" | "ru" | "en";
type Stage = "form" | "planning" | "plan" | "writing" | "done";
interface Plan { title: string; sections: Array<{ heading: string; kind: string; subsections: string[]; brief: string }> }

const PROFILE_KEY = "qalam.tpl.profile";
const LANG_NAME: Record<DocLang, string> = { uz: "Oʻzbekcha", ru: "Русский", en: "English" };
const LOOKS: Record<string, TplLook> = {
  article: { font: "Times New Roman", sizePt: 14, indentCm: 1.25, align: "justify" },
  business: { font: "Times New Roman", sizePt: 14, indentCm: 1.25, align: "justify" },
  cv: { font: "Calibri", sizePt: 11, indentCm: 0, align: "left" },
};

let category = "all";
let query = "";
let current: TemplateInfo | null = null;
let stage: Stage = "form";
let form = { topic: "", details: "", lang: "uz" as DocLang, institution: "", author: "", city: "" };
let plan: Plan | null = null;
let texts: string[] = [];
let live = "";
let paused = false;
/** Each writing run has its own number: an answer from a stopped run is dropped. */
let run = 0;
let error = "";
let note = "";

const newLatin = (s: string) => convert(s, detectScript(s), "new");

function loadProfile() {
  try {
    const raw = JSON.parse(localStorage.getItem(PROFILE_KEY) || "{}") as Record<string, unknown>;
    if (typeof raw.institution === "string") form.institution = raw.institution;
    if (typeof raw.author === "string") form.author = raw.author;
    if (typeof raw.city === "string") form.city = raw.city;
  } catch (e) {
    // storage off: nothing remembered
  }
}
function saveProfile() {
  try {
    localStorage.setItem(PROFILE_KEY, JSON.stringify({ institution: form.institution, author: form.author, city: form.city }));
  } catch (e) {
    // storage off
  }
}

function matches(tpl: TemplateInfo, lang: DocLang): boolean {
  if (category !== "all" && tpl.category !== category) return false;
  const q = query.replace(/^\s+|\s+$/g, "").toLowerCase();
  if (!q) return true;
  const qs = [q, newLatin(q)];
  const fields = [tpl.title.uz, tpl.title.ru, tpl.title.en, tpl.description.uz, tpl.description.ru, tpl.description.en];
  for (let i = 0; i < fields.length; i++) {
    const f = String(fields[i]).toLowerCase();
    const vs = [f, newLatin(f)];
    for (let a = 0; a < qs.length; a++) for (let b = 0; b < vs.length; b++) if ((vs[b] as string).indexOf(qs[a] as string) >= 0) return true;
  }
  void lang;
  return false;
}

export function templatesView(c: Ctx): string {
  if (current) return composer(c, current);
  const lang = c.lang();
  let h = c.hero("FilePlus", "tpl.eyebrow", "tpl.title", "tpl.titleEm", "tpl.sub", "tpl.titleEnd").replace("{count}", String(TEMPLATES.length));
  h += '<div class="ql-card"><input type="text" id="ql-tq" placeholder="' + c.esc(c.t("tpl.search")) + '" value="' + c.esc(query) + '">' +
    '<div class="ql-cats"><a data-tcat="all"' + (category === "all" ? ' class="on"' : "") + ">" + c.esc(c.t("tpl.all")) + "</a>";
  for (let i = 0; i < TEMPLATE_CATEGORIES.length; i++) {
    const cat = TEMPLATE_CATEGORIES[i] as string;
    h += '<a data-tcat="' + cat + '"' + (category === cat ? ' class="on"' : "") + ">" + c.esc(c.t("tpl.cat." + cat)) + "</a>";
  }
  h += "</div></div>";
  let n = 0;
  let list = "";
  for (let i = 0; i < TEMPLATES.length; i++) {
    const tpl = TEMPLATES[i] as TemplateInfo;
    if (!matches(tpl, lang)) continue;
    n++;
    list += '<button type="button" class="ql-tpl" data-tpl="' + tpl.id + '"><span class="ql-tpl-ic">' + c.icon("FileText", 20, true) + "</span>" +
      "<span><b>" + c.esc(tpl.title[lang] || tpl.title.uz) + "</b><br>" + '<span class="ql-small">' + c.esc(tpl.description[lang] || tpl.description.uz) + "</span></span></button>";
  }
  h += '<p class="ql-small" style="margin:0 4px 8px">' + c.esc(c.t("tpl.count", { count: n })) + "</p>";
  if (!n) h += '<div class="ql-card"><b>' + c.esc(c.t("tpl.empty")) + '</b><p class="ql-small">' + c.esc(c.t("tpl.emptyHint")) + "</p></div>";
  return h + '<div class="ql-tpls">' + list + "</div>";
}

function composer(c: Ctx, tpl: TemplateInfo): string {
  const lang = c.lang();
  const bp = blueprintOf(tpl.id);
  let h = '<div class="ql-card"><div class="ql-pay-head"><button class="ql-btn sec" id="ql-tback" type="button" title="' + c.esc(c.t("tpl.back")) + '">' + c.icon("ArrowLeft", 14) + "</button>" +
    c.icon("FileText", 20, true) + "<b>" + c.esc(tpl.title[lang] || tpl.title.uz) + "</b></div>" +
    '<p class="ql-small" style="margin:0 2px 6px">' + c.esc(tpl.description[lang] || tpl.description.uz) + "</p>";
  if (!c.signedIn()) return h + "</div>" + c.needLogin();
  if (stage === "form") {
    h += "<label>" + c.esc(c.t("tpl.form.topic")) + '</label><input type="text" id="ql-ttopic" maxlength="300" value="' + c.esc(form.topic) + '" placeholder="' + c.esc(c.t("tpl.form.topicPh." + tpl.category)) + '">' +
      "<label>" + c.esc(c.t("tpl.form.details")) + ' <span class="ql-small">(' + c.esc(c.t("tpl.form.optional")) + ')</span></label><textarea id="ql-tdet" maxlength="4000" placeholder="' + c.esc(c.t("tpl.form.detailsPh")) + '">' + c.esc(form.details) + "</textarea>" +
      "<label>" + c.esc(c.t("tpl.form.lang")) + '</label><span class="ql-seg">';
    const langs: DocLang[] = ["uz", "ru", "en"];
    for (let i = 0; i < langs.length; i++) h += '<a data-tlang="' + langs[i] + '"' + (form.lang === langs[i] ? ' class="on"' : "") + ">" + c.esc(LANG_NAME[langs[i] as DocLang]) + "</a>";
    h += "</span>";
    if (bp.titlePage) {
      h += '<span class="ql-cap" style="margin-top:12px">' + c.esc(c.t("tpl.form.titlePage")) + "</span>" +
        "<label>" + c.esc(c.t("tpl.form.institution")) + '</label><input type="text" id="ql-tinst" maxlength="200" value="' + c.esc(form.institution) + '">' +
        "<label>" + c.esc(c.t("tpl.form.author")) + '</label><input type="text" id="ql-tauth" maxlength="200" value="' + c.esc(form.author) + '">' +
        "<label>" + c.esc(c.t("tpl.form.city")) + '</label><input type="text" id="ql-tcity" maxlength="100" value="' + c.esc(form.city) + '">' +
        '<p class="ql-small">' + c.esc(c.t("tpl.form.titleHint")) + "</p>";
    }
    h += '<button class="ql-btn wide" id="ql-tstart" type="button">' + c.icon("Sparkle", 18) + c.esc(c.t(bp.long ? "tpl.start.long" : "tpl.start.single")) + "</button>";
  } else if (stage === "planning") {
    h += '<p class="ql-status">' + c.esc(c.t("tpl.planning")) + "</p>";
  } else if (stage === "plan" && plan) {
    h += '<span class="ql-cap">' + c.esc(c.t("tpl.plan.title")) + "</span><b>" + c.esc(plan.title) + '</b><ol class="ql-plan-list">';
    for (let i = 0; i < plan.sections.length; i++) {
      const s = plan.sections[i] as Plan["sections"][number];
      h += "<li><b>" + c.esc(s.heading) + "</b>" + (s.subsections.length ? '<br><span class="ql-small">' + c.esc(s.subsections.join(" · ")) + "</span>" : "") + "</li>";
    }
    h += '</ol><p class="ql-small">' + c.esc(c.t("tpl.plan.hint", { count: plan.sections.length })) + "</p>" +
      '<button class="ql-btn wide" id="ql-twrite" type="button">' + c.icon("Sparkle", 18) + c.esc(c.t("tpl.plan.write")) + "</button>" +
      '<button class="ql-btn sec" id="ql-tplan" type="button">' + c.icon("ArrowsClockwise", 13) + c.esc(c.t("tpl.plan.again")) + "</button>" +
      '<button class="ql-btn sec" id="ql-tedit" type="button">' + c.esc(c.t("tpl.edit")) + "</button>";
  } else if (stage === "writing") {
    const total = plan ? plan.sections.length : 1;
    const name = plan ? (plan.sections[texts.length] || { heading: "" }).heading : "";
    h += '<p class="ql-status">' + c.esc(paused ? c.t("tpl.paused") : plan ? c.t("tpl.writing", { name }) : c.t("tpl.writingDoc")) + "</p>" +
      (plan ? '<p class="ql-small">' + c.esc(c.t("tpl.progress", { done: texts.length, total })) + '</p><div class="ql-bar"><i style="width:' + Math.round((texts.length / total) * 100) + '%"></i></div>' : "") +
      '<div class="ql-out ql-live" id="ql-tlive">' + c.esc(live.replace(/^\s*(\^\^|>>)\s?/gm, "")) + "</div>" +
      (paused ? '<button class="ql-btn" id="ql-tresume" type="button">' + c.icon("Sparkle", 15) + c.esc(c.t("tpl.resume")) + "</button>"
        : '<button class="ql-btn sec" id="ql-tstop" type="button">' + c.icon("Stop", 13) + c.esc(c.t("tpl.stop")) + "</button>");
  } else if (stage === "done") {
    const words = (texts.join(" ").match(/[A-Za-zÀ-ɏЀ-ӿ]+/g) || []).length;
    h += '<p class="ql-status ok">' + c.icon("CheckCircle", 15) + " " + c.esc(c.t("tpl.done", { words })) + "</p>" +
      '<button class="ql-btn wide" id="ql-tins" type="button">' + c.icon("ArrowRight", 18) + c.esc(c.t("tpl.insert")) + "</button>" +
      '<button class="ql-btn sec" id="ql-tcopy" type="button">' + c.icon("Copy", 13) + c.esc(c.t("common.copy")) + "</button>" +
      '<button class="ql-btn sec" id="ql-tnew" type="button">' + c.icon("ArrowsClockwise", 13) + c.esc(c.t("tpl.restart")) + "</button>" +
      '<p class="ql-small">' + c.esc(c.t("tpl.verify")) + "</p>" +
      '<div class="ql-out ql-md ql-doc">' + documentHtml(tpl) + "</div>";
  }
  h += '<div class="ql-status' + (error ? " err" : note ? " ok" : "") + '" id="ql-st">' + c.esc(error || note) + "</div>";
  return h + "</div>";
}

/** The whole document: cover page (long works), then the sections or the one text. */
function documentHtml(tpl: TemplateInfo): string {
  const bp = blueprintOf(tpl.id);
  const look = LOOKS[bp.profile] || (LOOKS.business as TplLook);
  const p = "font-family:'" + look.font + "';font-size:" + look.sizePt + "pt;margin:0;text-indent:0;";
  const blank = "________________";
  let html = "";
  if (plan) {
    if (bp.titlePage) {
      const year = new Date().getFullYear();
      html += '<p style="' + p + 'text-align:center"><b>' + esc(form.institution || blank).toUpperCase() + "</b></p>" +
        new Array(9).join('<p style="' + p + '">&nbsp;</p>') +
        '<p style="' + p + 'text-align:center;font-size:20pt"><b>' + esc(bp.workType ? bp.workType[form.lang] : "") + "</b></p>" +
        '<p style="' + p + 'text-align:center;font-size:16pt"><b>' + esc(plan.title).toUpperCase() + "</b></p>" +
        new Array(7).join('<p style="' + p + '">&nbsp;</p>') +
        '<p style="' + p + 'text-align:right">' + esc((bp.authorLabel ? bp.authorLabel[form.lang] + " " : "") + (form.author || blank)) + "</p>" +
        new Array(6).join('<p style="' + p + '">&nbsp;</p>') +
        '<p style="' + p + 'text-align:center">' + esc((form.city || blank) + " – " + year) + "</p>" +
        '<p style="' + p + 'page-break-before:always">&nbsp;</p>';
    } else {
      html += '<p style="' + p + 'text-align:center;margin-bottom:12pt;font-size:' + (look.sizePt + 2) + 'pt"><b>' + esc(plan.title).toUpperCase() + "</b></p>";
    }
    for (let i = 0; i < plan.sections.length && i < texts.length; i++) {
      const s = plan.sections[i] as Plan["sections"][number];
      html += (i ? '<p style="' + p + 'page-break-before:always;margin:0"></p>' : "") +
        "<h1 style=\"font-family:'" + look.font + "'\">" + esc(s.heading) + "</h1>" + tplToHtml(texts[i] as string, 1, look, s.heading);
    }
    return html;
  }
  return tplToHtml(texts[0] || "", 0, look);
}

function esc(s: string): string {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function readForm() {
  const v = (id: string) => {
    const el = document.getElementById(id) as HTMLInputElement | null;
    return el ? el.value : null;
  };
  const pairs: Array<[keyof typeof form, string]> = [["topic", "ql-ttopic"], ["details", "ql-tdet"], ["institution", "ql-tinst"], ["author", "ql-tauth"], ["city", "ql-tcity"]];
  for (let i = 0; i < pairs.length; i++) {
    const pair = pairs[i] as [keyof typeof form, string];
    const x = v(pair[1]);
    if (x !== null) (form as Record<string, string>)[pair[0]] = x;
  }
}

function body(tpl: TemplateInfo): Record<string, unknown> {
  const b: Record<string, unknown> = { template: tpl.id, topic: form.topic.replace(/^\s+|\s+$/g, ""), lang: form.lang };
  const d = form.details.replace(/^\s+|\s+$/g, "");
  if (d) b.details = d;
  return b;
}

function makePlan(c: Ctx, tpl: TemplateInfo) {
  stage = "planning";
  error = "";
  c.rerender();
  c.api<{ plan?: Plan }>("POST", "ai/template/plan", body(tpl), (err, res) => {
    if (err || !res || !res.plan || !res.plan.sections) {
      stage = plan ? "plan" : "form";
      error = err ? c.errorText(err) : c.t("errGeneric");
      return c.rerender();
    }
    plan = res.plan;
    texts = [];
    stage = "plan";
    c.loadUnits();
    c.rerender();
  });
}

/** Write what is not written yet, one request per section; stops at the first failure. */
function write(c: Ctx, tpl: TemplateInfo) {
  stage = "writing";
  paused = false;
  error = "";
  live = "";
  const mine = ++run;
  c.rerender();
  const total = plan ? plan.sections.length : 1;
  const next = () => {
    if (mine !== run) return;
    if (texts.length >= total) {
      stage = "done";
      live = "";
      return c.rerender();
    }
    const b = body(tpl);
    if (plan) {
      b.plan = plan;
      b.section = texts.length;
    }
    live = "";
    c.rerender();
    c.stream("ai/template/write/stream", b, (text) => {
      live = text;
      const el = document.getElementById("ql-tlive");
      if (el) {
        el.innerHTML = esc(text.replace(/^\s*(\^\^|>>)\s?/gm, ""));
        el.scrollTop = el.scrollHeight;
      }
    }, (err, data, text) => {
      if (mine !== run) return;
      if (err) {
        paused = true;
        error = c.errorText(err);
        return c.rerender();
      }
      texts.push(data && typeof data.text === "string" ? data.text : text || "");
      c.loadUnits();
      next();
    });
  };
  next();
}

function insert(c: Ctx, tpl: TemplateInfo) {
  const html = documentHtml(tpl);
  error = "";
  note = "";
  const done = (ok: boolean) => {
    if (ok) note = c.t("tpl.inserted");
    else error = c.t("tpl.err.insert");
    c.rerender();
  };
  if (!c.hasWordApi()) return c.writeHtml(html, (e) => done(!e));
  // An empty document takes it whole; otherwise it goes at the end, after a page break.
  Word.run((ctx) => {
    const b = ctx.document.body;
    b.load("text");
    return ctx.sync().then(() => {
      const empty = !/\S/.test(b.text || "");
      if (!empty) b.insertBreak("Page", "End");
      b.insertHtml(html, empty ? "Replace" : "End");
      return ctx.sync();
    });
  }).then(() => done(true), () => done(false));
}

export function bindTemplates(c: Ctx) {
  const tq = document.getElementById("ql-tq") as HTMLInputElement | null;
  if (tq) {
    tq.addEventListener("keyup", () => {
      if (tq.value === query) return;
      query = tq.value;
      c.rerender();
      const again = document.getElementById("ql-tq") as HTMLInputElement | null;
      if (again) {
        again.focus();
        const n = again.value.length;
        again.setSelectionRange(n, n);
      }
    });
  }
  c.onEach("data-tcat", (v) => {
    category = v;
    c.rerender();
  });
  c.onEach("data-tpl", (id) => {
    for (let i = 0; i < TEMPLATES.length; i++) if ((TEMPLATES[i] as TemplateInfo).id === id) current = TEMPLATES[i] as TemplateInfo;
    stage = "form";
    plan = null;
    texts = [];
    error = "";
    note = "";
    form.topic = "";
    form.details = "";
    form.lang = c.lang();
    loadProfile();
    c.rerender();
  });
  const tpl = current;
  c.on("ql-tback", "click", () => {
    run++;
    current = null;
    c.rerender();
  });
  if (!tpl) return;
  c.onEach("data-tlang", (v) => {
    readForm();
    form.lang = v as DocLang;
    c.rerender();
  });
  c.on("ql-tstart", "click", () => {
    readForm();
    if (form.topic.replace(/^\s+|\s+$/g, "").length < 2) {
      error = c.t("tpl.form.topic") + ": ?";
      return c.rerender();
    }
    saveProfile();
    if (blueprintOf(tpl.id).long) makePlan(c, tpl);
    else {
      plan = null;
      texts = [];
      write(c, tpl);
    }
  });
  c.on("ql-tplan", "click", () => makePlan(c, tpl));
  c.on("ql-tedit", "click", () => {
    stage = "form";
    c.rerender();
  });
  c.on("ql-twrite", "click", () => write(c, tpl));
  c.on("ql-tstop", "click", () => {
    run++;
    paused = true;
    c.rerender();
  });
  c.on("ql-tresume", "click", () => write(c, tpl));
  c.on("ql-tins", "click", () => insert(c, tpl));
  c.on("ql-tcopy", "click", () => c.status("ql-st", c.copyText(mdToText(texts.join("\n\n"))) ? c.t("copied") : c.t("errGeneric"), "ok"));
  c.on("ql-tnew", "click", () => {
    stage = "form";
    plan = null;
    texts = [];
    note = "";
    c.rerender();
  });
}

export function resetTemplates() {
  run++;
  current = null;
  stage = "form";
  plan = null;
  texts = [];
}
