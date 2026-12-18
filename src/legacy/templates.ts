// Templates in the Office 2016/2019 pane, as the main app has them (src/modules/templates): the
// catalogue and the AI writer in the same markup, and the same .docx builder, opened as a new Word
// document, put into this one, or saved to the computer.

import { blueprintOf } from "../modules/templates/blueprints";
import { searchTemplates, TEMPLATE_CATEGORIES, TEMPLATES, type TemplateCategory, type TemplateInfo } from "../modules/templates/catalog";
import { thumbnailSvg } from "../modules/templates/thumbnailShapes";
import { bindScan, downloadDocx, resetScan, scanView, spin } from "./scan";
import { bindMerge, mergeView, resetMerge } from "./merge";
import type { Ctx } from "./kit";
import { dropRepeatedHeading, parseTemplateMarkdown, spansText, type DocBlock } from "../modules/templates/docx/blocks";
import { buildDocx, type BuildInput, type BuiltSection } from "../modules/templates/docx/build";
import { toBase64 } from "../modules/templates/docx/zip";
import { propRegex } from "../modules/transliteration/alifbo";
import { insertDocxIntoDocument, openDocxAsNewDocument } from "../services/office/docxFile";
import { mdView, previewText } from "./mdview";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

type DocLang = "uz" | "ru" | "en";
type Stage = "form" | "planning" | "plan" | "writing" | "done";
interface Plan { title: string; sections: Array<{ heading: string; kind: string; subsections: string[]; brief: string }> }

const PROFILE_KEY = "qalam.tpl.profile";
const LANG_NAME: Record<DocLang, string> = { uz: "Oʻzbekcha", ru: "Русский", en: "English" };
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
let problem: Problem = null;
let note: "opened" | "inserted" | "" = "";
let acting = false;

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

/** Category colour: accent for the page sketch, soft for the card's backdrop (TemplatesView.tsx TONE). */
const TONE: Record<string, { accent: string; soft: string }> = {
  official: { accent: "#8db310", soft: "#f4fcdb" },
  business: { accent: "#3b6fe0", soft: "#e8efff" },
  personal: { accent: "#8a5cf0", soft: "#f0eafe" },
};

function filterIcon(c: Ctx, cat: string, on: boolean, size: number): string {
  if (cat === "official") return on ? c.icon("Stamp", size, "fill") : c.icon("Stamp", size, "bold");
  if (cat === "business") return on ? c.icon("Briefcase", size, "fill") : c.icon("Briefcase", size, "bold");
  if (cat === "personal") return on ? c.icon("UserCircle", size, "fill") : c.icon("UserCircle", size, "bold");
  return on ? c.icon("SquaresFour", size, "fill") : c.icon("SquaresFour", size, "bold");
}

/** "Picture or PDF to Word" or mail merge, opened from the catalogue's two entry cards. */
let sub: "scan" | "merge" | null = null;

/** The catalogue (TemplatesView.tsx): same markup, the main app's stylesheet. */
export function templatesView(c: Ctx): string {
  if (sub === "scan") return scanView(c);
  if (sub === "merge") return mergeView(c);
  if (current) return composer(c, current);
  const lang = c.lang();
  const results = searchTemplates(TEMPLATES, query, category as TemplateCategory | "all");
  let h = '<div class="tr"><section class="tr-head tp-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div><div class="tp-stack" aria-hidden="true">';
  const stack = ["business", "official", "personal"];
  for (let i = 0, k = 0; i < stack.length; i++) {
    let first: TemplateInfo | undefined;
    for (let j = 0; j < TEMPLATES.length && !first; j++) if ((TEMPLATES[j] as TemplateInfo).category === stack[i]) first = TEMPLATES[j];
    if (!first) continue;
    const tone = TONE[first.category] as { accent: string; soft: string };
    h += '<span class="tp-stack-page p' + k++ + '">' + thumbnailSvg(first.layout, tone.accent, tone.soft, 56) + "</span>";
  }
  h += '</div><span class="tr-greet">' + c.icon("Layout", 15, true) + c.esc(c.t("tpl.eyebrow", { count: TEMPLATES.length })) + "</span>" +
    '<h2 class="tr-title tp-title">' + c.esc(c.t("tpl.title")) + " <em>" + c.esc(c.t("tpl.titleEm")) + "</em> " + c.esc(c.t("tpl.titleEnd")) + "</h2>" +
    '<p class="tr-sub">' + c.esc(c.t("tpl.sub")) + "</p></section>";
  h += '<button type="button" class="sc-entry" id="ql-tscan"><span class="sc-entry-ic">' + c.icon("Scan", 22, true) + '</span><span class="sc-entry-text"><b>' + c.esc(c.t("scan.entry")) +
    "</b><span>" + c.esc(c.t("scan.entryHint")) + "</span></span>" + c.icon("ArrowRight", 16, "bold") + "</button>" +
    '<button type="button" class="sc-entry" id="ql-tmerge"><span class="sc-entry-ic">' + c.icon("Files", 22, true) + '</span><span class="sc-entry-text"><b>' + c.esc(c.t("mm.entry")) +
    "</b><span>" + c.esc(c.t("mm.entryHint")) + "</span></span>" + c.icon("ArrowRight", 16, "bold") + "</button>";

  h += '<div class="tp-tools"><label class="tp-search">' + c.icon("MagnifyingGlass", 17, "bold") +
    '<input type="text" id="ql-tq" value="' + c.esc(query) + '" placeholder="' + c.esc(c.t("tpl.search")) + '" aria-label="' + c.esc(c.t("tpl.search")) + '">' +
    (query ? '<button type="button" class="tp-search-clear" id="ql-tqx" aria-label="' + c.esc(c.t("tpl.clear")) + '">' + c.icon("X", 13, "bold") + "</button>" : "") +
    '</label><div class="tp-filters" role="tablist">';
  const filters = ["all"].concat(TEMPLATE_CATEGORIES as readonly string[] as string[]);
  for (let i = 0; i < filters.length; i++) {
    const f = filters[i] as string;
    const on = category === f;
    h += '<button type="button" role="tab" aria-selected="' + on + '" class="tp-filter' + (on ? " on" : "") + '" data-tcat="' + f + '">' + filterIcon(c, f, on, 15) +
      c.esc(f === "all" ? c.t("tpl.all") : c.t("tpl.cat." + f)) + '<span class="tp-filter-n">' + searchTemplates(TEMPLATES, query, f as TemplateCategory | "all").length + "</span></button>";
  }
  h += "</div></div>" +
    '<div class="tp-soon">' + c.icon("Info", 16, "fill") + "<span>" + c.esc(c.t("tpl.soon")) + "</span></div>" +
    '<div class="tp-count">' + c.esc(c.t("tpl.count", { count: results.length })) + "</div>";
  if (!results.length) {
    return h + '<div class="tp-empty"><span class="tp-empty-ic">' + c.icon("MagnifyingGlass", 26, true) + "</span><b>" + c.esc(c.t("tpl.empty")) + "</b><span>" +
      c.esc(c.t("tpl.emptyHint")) + '</span><button type="button" class="btn primary sm" id="ql-treset">' + c.esc(c.t("tpl.clear")) + "</button></div></div>";
  }
  h += '<ul class="tp-grid">';
  for (let i = 0; i < results.length; i++) {
    const tpl = results[i] as TemplateInfo;
    const tone = TONE[tpl.category] as { accent: string; soft: string };
    const title = tpl.title[lang] || tpl.title.uz;
    // The main app sets --tp-soft/--tp-accent on the card; IE11 has no custom properties: the colours go on the parts.
    h += '<li class="tp-card" style="animation-delay:' + Math.min(i, 10) * 35 + 'ms"><button type="button" class="tp-card-btn" data-tpl="' + tpl.id + '" aria-label="' + c.esc(c.t("tpl.use") + ": " + title) + '">' +
      '<div class="tp-preview" style="background-color:' + tone.soft + '"><span class="tp-page">' + thumbnailSvg(tpl.layout, tone.accent, tone.soft, 66) + "</span>" +
      '<span class="tp-format">' + c.icon("FileDoc", 12, "fill") + c.esc(tpl.format) + "</span></div>" +
      '<div class="tp-body"><span class="tp-cat" style="color:' + tone.accent + '">' + filterIcon(c, tpl.category, true, 12) + c.esc(c.t("tpl.cat." + tpl.category)) + "</span>" +
      '<h3 class="tp-name">' + c.esc(title) + '</h3><p class="tp-desc">' + c.esc(tpl.description[lang] || tpl.description.uz) + "</p>" +
      '<div class="tp-langs" title="' + c.esc(c.t("tpl.language")) + '">';
    for (let k = 0; k < tpl.languages.length; k++) h += "<span>" + c.esc(String(tpl.languages[k]).toUpperCase()) + "</span>";
    h += "</div></div></button></li>";
  }
  return h + "</ul></div>";
}

const trim = (s: string) => s.replace(/^\s+|\s+$/g, "");
const WORD = propRegex("\\p{L}", "[A-Za-z\u00C0-\u024F\u02BB\u02BC\u0400-\u04FF]", "");

function countWords(list: string[]): number {
  const words = list.join(" ").split(/\s+/);
  let n = 0;
  for (let i = 0; i < words.length; i++) if (WORD.test(words[i] as string)) n++;
  return n;
}

function problemBox(c: Ctx): string {
  if (problem && problem.kind === "signIn") {
    return '<div class="tl-notice info" role="status">' + c.icon("SignIn", 16, "bold") + "<span>" + c.esc(c.t("tpl.signIn")) + "</span>" +
      '<button type="button" class="tr-chip" data-openacc="1">' + c.esc(c.t("tpl.signInBtn")) + "</button></div>";
  }
  return problemHtml(c, problem);
}

/** The document's form, plan, writing and result (TemplateComposer.tsx): same markup. */
function composer(c: Ctx, tpl: TemplateInfo): string {
  const lang = c.lang();
  const bp = blueprintOf(tpl.id);
  let h = '<div class="tr tc"><div class="tc-head"><button type="button" class="tc-back" id="ql-tback">' + c.icon("ArrowLeft", 15, "bold") + c.esc(c.t("tpl.back")) + "</button>" +
    '<span class="tp-cat">' + c.esc(c.t("tpl.cat." + tpl.category)) + '</span><h2 class="tc-title">' + c.esc(tpl.title[lang] || tpl.title.uz) + "</h2>" +
    '<p class="tc-desc">' + c.esc(tpl.description[lang] || tpl.description.uz) + "</p></div>";

  if (stage === "form" || stage === "planning") {
    const busy = stage === "planning";
    const off = busy ? " disabled" : "";
    h += '<section class="tr-card tc-form"><label class="tc-label" for="ql-ttopic">' + c.esc(c.t("tpl.form.topic")) + "</label>" +
      '<textarea id="ql-ttopic" class="tc-input tc-topic" rows="2" maxlength="500" placeholder="' + c.esc(c.t("tpl.form.topicPh." + tpl.category)) + '"' + off + ">" + c.esc(form.topic) + "</textarea>" +
      '<label class="tc-label" for="ql-tdet">' + c.esc(c.t("tpl.form.details")) + " <i>\u00b7 " + c.esc(c.t("tpl.form.optional")) + "</i></label>" +
      '<textarea id="ql-tdet" class="tc-input" rows="3" maxlength="3000" placeholder="' + c.esc(c.t("tpl.form.detailsPh")) + '"' + off + ">" + c.esc(form.details) + "</textarea>" +
      '<span class="tc-label">' + c.esc(c.t("tpl.form.lang")) + '</span><div class="tc-langs" role="radiogroup" aria-label="' + c.esc(c.t("tpl.form.lang")) + '">';
    const langs: DocLang[] = ["uz", "ru", "en"];
    for (let i = 0; i < langs.length; i++) {
      const l = langs[i] as DocLang;
      if (tpl.languages.indexOf(l) < 0) continue;
      h += '<button type="button" role="radio" aria-checked="' + (form.lang === l) + '" class="tc-lang' + (form.lang === l ? " on" : "") + '" data-tlang="' + l + '"' + off + ">" + c.esc(LANG_NAME[l]) + "</button>";
    }
    h += "</div>";
    if (bp.titlePage) {
      const field = (id: string, ic: string, key: "institution" | "author" | "city") =>
        '<div class="au-field tc-field"><span class="au-field-ic" aria-hidden="true">' + ic + '</span><span class="au-field-sep" aria-hidden="true"></span>' +
        '<input type="text" id="' + id + '" maxlength="200" value="' + c.esc(form[key]) + '" placeholder="' + c.esc(c.t("tpl.form." + key)) + '" aria-label="' + c.esc(c.t("tpl.form." + key)) + '"' + off + "></div>";
      h += '<div class="tc-title-page"><span class="tc-label">' + c.esc(c.t("tpl.form.titlePage")) + "</span>" +
        field("ql-tinst", c.icon("Buildings", 17), "institution") + field("ql-tauth", c.icon("User", 17), "author") + field("ql-tcity", c.icon("MapPin", 17), "city") +
        '<p class="tc-hint">' + c.esc(c.t("tpl.form.titleHint")) + "</p></div>";
    }
    return h + problemBox(c) +
      '<button type="button" class="tr-go" id="ql-tstart"' + (busy || trim(form.topic).length < 2 ? " disabled" : "") + ">" +
      (busy ? spin(c, 18) : bp.long ? c.icon("ListNumbers", 18, "fill") : c.icon("Sparkle", 18, "fill")) +
      c.esc(busy ? c.t("tpl.planning") : c.t(bp.long ? "tpl.start.long" : "tpl.start.single")) + "</button>" +
      (busy ? '<button type="button" class="tr-chip tc-cancel" id="ql-tcancel">' + c.esc(c.t("tpl.stop")) + "</button>" : "") + "</section></div>";
  }

  h += '<section class="tr-card">';
  if (stage === "plan" && plan) {
    h += '<span class="tc-label">' + c.esc(c.t("tpl.plan.title")) + '</span><h3 class="tc-plan-title">' + c.esc(plan.title) + '</h3><ol class="tc-plan">';
    for (let i = 0; i < plan.sections.length; i++) {
      const s = plan.sections[i] as Plan["sections"][number];
      const subs = s.subsections || [];
      h += "<li><b>" + c.esc(s.heading) + "</b>";
      if (subs.length) {
        h += "<ul>";
        for (let k = 0; k < subs.length; k++) h += "<li>" + c.esc(subs[k] as string) + "</li>";
        h += "</ul>";
      }
      h += "</li>";
    }
    return h + '</ol><p class="tc-hint">' + c.esc(c.t("tpl.plan.hint", { count: plan.sections.length })) + "</p>" + problemBox(c) +
      '<button type="button" class="tr-go" id="ql-twrite">' + c.icon("Play", 18, "fill") + c.esc(c.t("tpl.plan.write")) + "</button>" +
      '<div class="tc-row"><button type="button" class="tr-chip" id="ql-tplan">' + c.icon("ArrowsClockwise", 13, "bold") + c.esc(c.t("tpl.plan.again")) + "</button>" +
      '<button type="button" class="tr-chip" id="ql-tedit">' + c.icon("PencilSimple", 13, "bold") + c.esc(c.t("tpl.edit")) + "</button></div></section></div>";
  }

  const writing = stage === "writing" && !paused;
  const done = texts.length;
  if (plan) {
    const total = plan.sections.length;
    h += '<div class="tc-progress-head"><span class="tc-label">' + c.esc(c.t("tpl.progress", { done, total })) + "</span>" +
      '<span class="tc-bar" aria-hidden="true"><i style="width:' + (done / total) * 100 + '%"></i></span></div><ol class="tc-steps">';
    for (let i = 0; i < total; i++) {
      const state = i < done ? "done" : i === done && writing ? "now" : "todo";
      h += '<li class="' + state + '">' + (state === "done" ? c.icon("CheckCircle", 16, "fill") : state === "now" ? spin(c, 16) : c.icon("Circle", 16)) +
        "<span>" + c.esc((plan.sections[i] as Plan["sections"][number]).heading) + "</span></li>";
    }
    h += "</ol>";
  }
  if (stage === "writing") {
    const name = plan ? (plan.sections[done] || { heading: "" }).heading : "";
    h += '<span class="tc-label">' + c.esc(writing ? (plan ? c.t("tpl.writing", { name }) : c.t("tpl.writingDoc")) : c.t("tpl.paused")) + "</span>";
    if (live || writing) h += '<div class="tc-live" id="ql-tlive">' + (live ? mdView(previewText(live)) : '<div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div>') + "</div>";
    h += problemBox(c) + (writing
      ? '<button type="button" class="tr-go" id="ql-tstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>"
      : '<button type="button" class="tr-go" id="ql-tresume">' + c.icon("Play", 18, "fill") + c.esc(c.t("tpl.resume")) + "</button>" + again(c));
  } else {
    const off = acting ? " disabled" : "";
    h += '<div class="tl-notice ok" role="status">' + c.icon("CheckCircle", 16, "fill") + "<span>" + c.esc(c.t("tpl.done", { words: countWords(texts).toLocaleString(lang) })) + "</span></div>" +
      '<button type="button" class="tr-go" id="ql-topen"' + off + ">" + (acting ? spin(c, 18) : c.icon("FilePlus", 18, "fill")) + c.esc(c.t("tpl.open")) + "</button>" +
      '<button type="button" class="btn tc-wide" id="ql-tins"' + off + ">" + c.icon("FileArrowUp", 16, "bold") + c.esc(c.t("tpl.insert")) + "</button>" +
      '<button type="button" class="tr-chip tc-wide" id="ql-tdl">' + c.icon("DownloadSimple", 14, "bold") + c.esc(c.t("tpl.download")) + "</button>" +
      (note ? '<div class="tl-notice ok" role="status">' + c.icon("CheckCircle", 16, "fill") + "<span>" + c.esc(c.t(note === "opened" ? "tpl.opened" : "tpl.inserted")) + "</span></div>" : "") +
      problemBox(c) + (plan && bp.tocHeading ? '<p class="tc-hint">' + c.esc(c.t("tpl.tocNote")) + "</p>" : "") +
      '<div class="wr-integrity">' + c.icon("ShieldCheck", 16, "fill") + "<span>" + c.esc(c.t("tpl.verify")) + "</span></div>" + again(c);
  }
  return h + "</section></div>";
}

function again(c: Ctx): string {
  return '<div class="tc-row"><button type="button" class="tr-chip" id="ql-tnew">' + c.icon("FilePlus", 13, "bold") + c.esc(c.t("tpl.restart")) + "</button></div>";
}

/** What the main app's document builder needs, from the plan and the written sections. */
function buildInput(tpl: TemplateInfo): BuildInput {
  const info = { institution: form.institution, author: form.author, city: form.city, year: new Date().getFullYear() };
  if (plan) {
    const sections: BuiltSection[] = [];
    for (let i = 0; i < plan.sections.length; i++) {
      const heading = (plan.sections[i] as Plan["sections"][number]).heading;
      sections.push({ heading, blocks: dropRepeatedHeading(parseTemplateMarkdown(texts[i] || "", 1), heading) });
    }
    return { templateId: tpl.id, lang: form.lang, title: plan.title, info, sections };
  }
  const blocks = parseTemplateMarkdown(texts[0] || "", 0);
  let title = trim(form.topic);
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i] as DocBlock;
    if (b.type === "heading" && b.level === 0) {
      title = spansText(b.spans);
      break;
    }
  }
  return { templateId: tpl.id, lang: form.lang, title, info, blocks };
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
  const b: Record<string, unknown> = { template: tpl.id, topic: trim(form.topic), lang: form.lang };
  const d = trim(form.details);
  if (d) b.details = d;
  return b;
}

/** Signed out, the AI can't be asked: say so in place. */
function ready(c: Ctx): boolean {
  problem = c.signedIn() ? null : { kind: "signIn" };
  if (problem) c.rerender();
  return !problem;
}

function makePlan(c: Ctx, tpl: TemplateInfo) {
  if (!ready(c)) return;
  stage = "planning";
  const mine = ++run;
  c.rerender();
  c.api<{ plan?: Plan }>("POST", "ai/template/plan", body(tpl), (err, res) => {
    if (mine !== run) return;
    if (err || !res || !res.plan || !res.plan.sections) {
      stage = plan ? "plan" : "form";
      problem = describe(c, err);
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
  if (!ready(c)) return;
  stage = "writing";
  paused = false;
  live = "";
  const mine = ++run;
  const total = plan ? plan.sections.length : 1;
  const next = () => {
    if (mine !== run) return;
    live = "";
    if (texts.length >= total) {
      stage = "done";
      return c.rerender();
    }
    const b = body(tpl);
    if (plan) {
      b.plan = plan;
      b.section = texts.length;
    }
    c.rerender();
    c.stream("ai/template/write/stream", b, (text) => {
      if (mine !== run) return;
      live = text;
      const el = document.getElementById("ql-tlive");
      if (el) {
        el.innerHTML = mdView(previewText(text));
        el.scrollTop = el.scrollHeight;
      }
    }, (err, data, text) => {
      if (mine !== run) return;
      if (err) {
        paused = true;
        problem = describe(c, err);
        return c.rerender();
      }
      texts.push(data && typeof data.text === "string" ? data.text : text || "");
      c.loadUnits();
      next();
    });
  };
  next();
}

/** Open the built document in Word, or put it into this one. */
function act(c: Ctx, tpl: TemplateInfo, kind: "open" | "insert") {
  problem = null;
  note = "";
  acting = true;
  c.rerender();
  const end = (ok: boolean) => {
    acting = false;
    if (ok) note = kind === "open" ? "opened" : "inserted";
    else problem = { kind: "error", text: c.t(kind === "open" ? "tpl.err.open" : "tpl.err.insert") };
    c.rerender();
  };
  let b64: string;
  try {
    b64 = toBase64(buildDocx(buildInput(tpl)));
  } catch (e) {
    return end(false);
  }
  (kind === "open" ? openDocxAsNewDocument(b64) : insertDocxIntoDocument(b64)).then(() => end(true), () => end(false));
}

export function bindTemplates(c: Ctx) {
  const back = () => {
    sub = null;
    c.rerender();
  };
  if (sub === "scan") return bindScan(c, back);
  if (sub === "merge") return bindMerge(c, back);
  c.on("ql-tscan", "click", () => {
    sub = "scan";
    c.rerender();
  });
  c.on("ql-tmerge", "click", () => {
    sub = "merge";
    resetMerge();
    c.rerender();
  });
  const tq = document.getElementById("ql-tq") as HTMLInputElement | null;
  if (tq) {
    tq.addEventListener("keyup", () => {
      if (tq.value === query) return;
      query = tq.value;
      // render() gives the box its focus and caret back.
      c.rerender();
    });
  }
  c.onEach("data-tcat", (v) => {
    category = v;
    c.rerender();
  });
  c.on("ql-tqx", "click", () => {
    query = "";
    c.rerender();
  });
  c.on("ql-treset", "click", () => {
    query = "";
    category = "all";
    c.rerender();
  });
  c.onEach("data-tpl", (id) => {
    for (let i = 0; i < TEMPLATES.length; i++) if ((TEMPLATES[i] as TemplateInfo).id === id) current = TEMPLATES[i] as TemplateInfo;
    stage = "form";
    plan = null;
    texts = [];
    problem = null;
    note = "";
    paused = false;
    acting = false;
    form.topic = "";
    form.details = "";
    form.lang = current && current.languages.indexOf(c.lang()) < 0 ? "uz" : c.lang();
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
  bindProblem(c);
  const go = document.getElementById("ql-tstart") as HTMLButtonElement | null;
  const boxes = ["ql-ttopic", "ql-tdet", "ql-tinst", "ql-tauth", "ql-tcity"];
  for (let i = 0; i < boxes.length; i++) c.on(boxes[i] as string, "input", () => {
    readForm();
    if (go) go.disabled = trim(form.topic).length < 2;
  });
  c.onEach("data-tlang", (v) => {
    readForm();
    form.lang = v as DocLang;
    c.rerender();
  });
  c.on("ql-tstart", "click", () => {
    readForm();
    if (trim(form.topic).length < 2) return;
    saveProfile();
    if (blueprintOf(tpl.id).long) return makePlan(c, tpl);
    plan = null;
    texts = [];
    write(c, tpl);
  });
  const toForm = () => {
    run++;
    stage = "form";
    c.rerender();
  };
  c.on("ql-tcancel", "click", toForm);
  c.on("ql-tedit", "click", toForm);
  c.on("ql-tplan", "click", () => makePlan(c, tpl));
  c.on("ql-twrite", "click", () => {
    texts = [];
    write(c, tpl);
  });
  c.on("ql-tstop", "click", () => {
    run++;
    paused = true;
    c.rerender();
  });
  c.on("ql-tresume", "click", () => write(c, tpl));
  c.on("ql-topen", "click", () => act(c, tpl, "open"));
  c.on("ql-tins", "click", () => act(c, tpl, "insert"));
  c.on("ql-tdl", "click", () => downloadDocx(buildInput(tpl)));
  c.on("ql-tnew", "click", () => {
    run++;
    stage = "form";
    plan = null;
    texts = [];
    live = "";
    paused = false;
    problem = null;
    note = "";
    c.rerender();
  });
}

export function resetTemplates() {
  sub = null;
  resetScan();
  resetMerge();
  run++;
  current = null;
  stage = "form";
  plan = null;
  texts = [];
}
