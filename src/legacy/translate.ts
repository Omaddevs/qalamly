// Translation in Word for the Office 2016/2019 pane: src/modules/translation/TranslationView.tsx,
// the same markup and class names (the main stylesheet draws it, scripts/legacy-css.mjs), the same
// languages and server calls. The text box or the whole document; the result is shown first, then
// copied, put in place of the selection or added after it.

import { batchItems, TRANSLATE_CHARS } from "../services/ai/batch";
import { MAX_SOURCE_CHARS, swapLanguages, TRANSLATION_LANGUAGES, type SourceLanguage, type TranslationLanguage } from "../modules/translation/languages";
import type { ApiErr, Ctx } from "./kit";
import { bindGlossary, glossaryCard } from "./glossary";
import { logActivity } from "./history";
import { mdToWordHtml } from "./md";
import { bindPickers, bindProblem, describe, picker, problemHtml, type PickItem, type Problem } from "./ui";

const GREETINGS: Array<[string, string]> = [["uz", "Salom"], ["en", "Hello"], ["ru", "Привет"], ["tr", "Merhaba"], ["de", "Hallo"], ["fr", "Bonjour"]];

let source: SourceLanguage = "auto";
let target: TranslationLanguage = "en";
let scope: "selection" | "document" = "selection";
let text = "";
let output = "";
let busy = false;
let stopped = false;
let progress: { done: number; total: number } | null = null;
let docDone: number | null = null;
let note: "copied" | "inserted" | "replaced" | null = null;
let problem: Problem = null;
let spin = 0;

function badge(c: Ctx, code: string): string {
  if (code === "auto") return '<span class="tr-code auto">' + c.icon("Sparkle", 13, "fill") + "</span>";
  return '<span class="tr-code c-' + code + '">' + code.toUpperCase() + "</span>";
}
const name = (c: Ctx, code: string) => (code === "auto" ? c.t("tr.autoShort") : c.t("lang." + code));

export function translateView(c: Ctx): string {
  const inWord = c.hasWordApi();
  const item = (code: string): PickItem => ({ value: code, label: name(c, code), badge: badge(c, code) });
  const sources: PickItem[] = [item("auto")];
  const targets: PickItem[] = [];
  for (let i = 0; i < TRANSLATION_LANGUAGES.length; i++) {
    sources.push(item(TRANSLATION_LANGUAGES[i] as string));
    targets.push(item(TRANSLATION_LANGUAGES[i] as string));
  }
  const sameLang = (source as string) === target;

  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="tr-greet">' + c.icon("Translate", 15, true) + c.esc(c.t("tr.eyebrow")) + "</span>" +
    '<h2 class="tr-title">' + c.esc(c.t("tr.title")) + " <em>" + c.esc(c.t("tr.titleEm")) + "</em></h2>" +
    '<p class="tr-sub">' + c.esc(c.t("tr.sub")) + '</p><ul class="tr-words" aria-hidden="true">';
  for (let i = 0; i < GREETINGS.length; i++) {
    const g = GREETINGS[i] as [string, string];
    h += '<li style="animation-delay:' + i * 0.9 + 's"><span class="tr-dot c-' + g[0] + '"></span>' + c.esc(g[1]) + "</li>";
  }
  h += "</ul></section>";

  h += '<section class="tr-card"><div class="tr-langbar">' +
    picker(c, "trsrc", source, sources, c.t("tr.fromCap"), c.t("tr.pickSource")) +
    '<button type="button" class="tr-swap" id="ql-trswap" title="' + c.esc(c.t("tr.swap")) + '"' + (source === "auto" ? " disabled" : "") + ">" +
    '<span style="display:inline-block;transform:rotate(' + spin * 180 + 'deg)">' + c.icon("ArrowsLeftRight", 16, "bold") + "</span></button>" +
    picker(c, "trdst", target, targets, c.t("tr.toCap"), c.t("tr.pickTarget")) + "</div>";

  // the source
  h += '<div class="tr-pane in"><div class="tr-pane-top"><div class="tr-seg" role="radiogroup" aria-label="' + c.esc(c.t("common.scope")) + '">' +
    '<button type="button" role="radio" aria-checked="' + (scope === "selection") + '"' + (scope === "selection" ? ' class="on"' : "") + ' data-trscope="selection">' + c.icon("TextT", 14, "bold") + c.esc(c.t("common.selection")) + "</button>" +
    '<button type="button" role="radio" aria-checked="' + (scope === "document") + '"' + (scope === "document" ? ' class="on"' : "") + ' data-trscope="document">' + c.icon("FileText", 14, "bold") + c.esc(c.t("common.document")) + "</button>" +
    "</div></div>";
  if (scope === "selection") {
    h += '<textarea class="tr-input" id="ql-trin" maxlength="' + MAX_SOURCE_CHARS + '" placeholder="' + c.esc(c.t("tr.sourcePlaceholder")) + '">' + c.esc(text) + "</textarea>";
  } else {
    h += '<div class="tr-doc"><span class="tr-doc-ic">' + c.icon("FileText", 22, true) + "</span><span>" + c.esc(c.t("tr.docHint")) + "</span></div>";
  }
  h += '<div class="tr-pane-foot"><span class="tr-count" id="ql-trcount">' + (scope === "selection" ? count(c) : "") + "</span>";
  if (scope === "selection") {
    h += '<button type="button" class="tr-chip" id="ql-trfrom" title="' + c.esc(c.t(inWord ? "tr.fromWordSoon" : "tl.notInWord")) + '"' + (busy ? " disabled" : "") + ">" +
      c.icon("ArrowSquareIn", 13, "bold") + c.esc(c.t("tr.fromWord")) + "</button>";
  }
  h += "</div></div>";

  h += '<div class="tr-flow" aria-hidden="true"><span>' + c.icon("ArrowRight", 13, "bold") + "</span></div>";

  // the result
  h += '<div class="tr-pane out"><div class="tr-pane-top"><span class="tr-out-lang">' + badge(c, target) + c.esc(c.t("lang." + target)) + "</span></div>";
  const skel = '<div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div>';
  if (busy) {
    h += '<div class="tr-out-empty">' + skel + "<span>" + c.esc(progress ? c.t("tr.docProgress", progress) : c.t("tr.running")) + "</span></div>";
  } else if (scope === "document") {
    h += '<div class="tr-out-empty">' + (docDone !== null
      ? '<span class="tr-note">' + c.icon("CheckCircle", 15, "fill") + c.esc(c.t("tr.docDone", { n: docDone })) + "</span>"
      : "<span>" + c.esc(c.t("tr.docWarn")) + "</span>") + "</div>";
  } else if (output) {
    h += '<div class="tr-out-text">' + c.esc(output) + "</div>";
  } else {
    h += '<div class="tr-out-empty">' + skel + "<span>" + c.esc(c.t("tr.outputPlaceholder")) + "</span></div>";
  }
  if (scope === "selection") {
    const off = !output || busy ? " disabled" : "";
    h += '<div class="tr-pane-foot">' +
      (note ? '<span class="tr-note">' + c.icon("Check", 13, "bold") + c.esc(c.t(note === "copied" ? "ai.copied" : note === "inserted" ? "ai.inserted" : "ai.replaced")) + "</span>" : "") +
      '<button type="button" class="tr-chip" id="ql-trcp"' + off + ">" + c.icon("Copy", 13, "bold") + c.esc(c.t("common.copy")) + "</button>" +
      (inWord ? '<button type="button" class="tr-chip" id="ql-trrep"' + off + ">" + c.icon("ArrowsLeftRight", 13, "bold") + c.esc(c.t("common.replace")) + "</button>" : "") +
      '<button type="button" class="tr-chip" id="ql-trins"' + (!output || busy || !inWord ? " disabled" : "") + ' title="' + c.esc(c.t(inWord ? "common.insert" : "tl.notInWord")) + '">' +
      c.icon("FilePlus", 13, "bold") + c.esc(c.t("common.insert")) + "</button></div>";
  }
  h += "</div>";

  h += problemHtml(c, problem);
  if (busy) h += '<button type="button" class="tr-go" id="ql-trstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>";
  else h += '<button type="button" class="tr-go" id="ql-trgo"' + (canRun(c) ? "" : " disabled") + ">" + c.icon("Translate", 18, "bold") + c.esc(c.t(scope === "document" ? "tr.docRun" : "tr.run")) + "</button>";
  if (scope === "document" && !inWord) h += '<p class="tr-hint">' + c.esc(c.t("tl.notInWord")) + "</p>";
  if (sameLang) h += '<p class="tr-hint">' + c.esc(c.t("tr.sameLang")) + "</p>";
  return h + "</section>" + glossaryCard(c) + "</div>";
}

function count(c: Ctx): string {
  return c.esc(c.t("tr.chars", { n: text.length })) + "<i> / " + MAX_SOURCE_CHARS + "</i>";
}

function canRun(c: Ctx): boolean {
  return !busy && (source as string) !== target && (scope === "document" ? c.hasWordApi() : /\S/.test(text));
}

function flash(c: Ctx, n: "copied" | "inserted" | "replaced") {
  note = n;
  c.rerenderKeep();
  window.setTimeout(() => {
    if (note === n) {
      note = null;
      c.rerenderKeep();
    }
  }, 2200);
}

function fail(c: Ctx, err: ApiErr | null) {
  busy = false;
  progress = null;
  c.setBusy(false);
  if (!stopped) problem = describe(c, err);
  c.rerenderKeep();
}

/** Translate lines in batches that fit one request each; done gets every line's translation. */
function translateAll(c: Ctx, texts: string[], each: (batch: number[], out: string[]) => void, done: () => void, onErr: (e: ApiErr | null) => void) {
  const idx: number[] = [];
  for (let i = 0; i < texts.length; i++) idx.push(i);
  const batches = batchItems(idx, (i) => (texts[i] as string).length);
  const next = (b: number) => {
    if (stopped) return onErr(null);
    if (b >= batches.length) return done();
    const batch = batches[b] as number[];
    const part: string[] = [];
    for (let k = 0; k < batch.length; k++) part.push(texts[batch[k] as number] as string);
    c.api<{ translations?: string[] }>("POST", "translate", { texts: part, source, target }, (e, res) => {
      if (e || !res || !res.translations || res.translations.length !== part.length) return onErr(e);
      each(batch, res.translations);
      if (progress) progress = { done: b + 1, total: batches.length };
      if (progress) c.rerenderKeep();
      next(b + 1);
    });
  };
  next(0);
}

function run(c: Ctx) {
  if (busy) return;
  if (!c.signedIn()) {
    problem = { kind: "signIn" };
    return c.rerenderKeep();
  }
  problem = null;
  note = null;
  docDone = null;
  stopped = false;
  busy = true;
  c.setBusy(true);
  const label = name(c, source) + " → " + name(c, target);
  if (scope === "selection") {
    output = "";
    c.rerenderKeep();
    const lines = text.replace(/\r\n?/g, "\n").split("\n");
    const out: string[] = [];
    translateAll(c, lines, (batch, tr) => {
      for (let k = 0; k < batch.length; k++) out[batch[k] as number] = tr[k] as string;
    }, () => {
      busy = false;
      c.setBusy(false);
      output = out.join("\n");
      logActivity(c, "translate", label, text, output);
      c.loadUnits();
      c.rerenderKeep();
    }, (e) => fail(c, e));
    return;
  }
  // The whole document: each paragraph with letters, put back in its place.
  progress = { done: 0, total: 1 };
  c.rerenderKeep();
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const texts: string[] = [];
      for (let i = 0; i < ps.items.length; i++) texts.push((ps.items[i] as Word.Paragraph).text || "");
      return texts;
    });
  }).then((texts: string[]) => {
    const keep: number[] = [];
    for (let i = 0; i < texts.length; i++) {
      const tx = texts[i] as string;
      if (/[A-Za-z\u00C0-\u024F\u0400-\u04FF]/.test(tx) && tx.length <= TRANSLATE_CHARS) keep.push(i);
    }
    const subset: string[] = [];
    for (let i = 0; i < keep.length; i++) subset.push(texts[keep[i] as number] as string);
    const out: Record<number, string> = {};
    translateAll(c, subset, (batch, tr) => {
      for (let k = 0; k < batch.length; k++) out[keep[batch[k] as number] as number] = tr[k] as string;
    }, () => {
      // Only paragraphs that still read as they did are replaced.
      Word.run((ctx) => {
        const ps = ctx.document.body.paragraphs;
        ps.load("items/text");
        return ctx.sync().then(() => {
          let changed = 0;
          for (const key in out) {
            const i = Number(key);
            const p = ps.items[i];
            const next = out[i] as string;
            if (p && p.text === texts[i] && next !== texts[i]) {
              p.insertText(next.replace(/\s*\n\s*/g, " "), "Replace");
              changed++;
            }
          }
          return ctx.sync().then(() => changed);
        });
      }).then((changed: number) => {
        busy = false;
        progress = null;
        c.setBusy(false);
        docDone = changed;
        if (changed) logActivity(c, "translate", label + " · " + c.t("hist.label.doc"), "", c.t("tr.docDone", { n: changed }));
        c.loadUnits();
        c.rerenderKeep();
      }, () => fail(c, { status: 500, message: c.t("ai.err.word") }));
    }, (e) => fail(c, e));
  }, () => fail(c, { status: 500, message: c.t("ai.err.word") }));
}

export function bindTranslate(c: Ctx) {
  bindGlossary(c);
  bindPickers(c, (id, v) => {
    if (id === "trsrc") source = v as SourceLanguage;
    else target = v as TranslationLanguage;
    c.rerenderKeep();
  });
  bindProblem(c);
  c.on("ql-trswap", "click", () => {
    const next = swapLanguages(source, target);
    source = next.source;
    target = next.target;
    spin++;
    c.rerenderKeep();
  });
  c.onEach("data-trscope", (v) => {
    scope = v === "document" ? "document" : "selection";
    c.rerenderKeep();
  });
  const box = document.getElementById("ql-trin") as HTMLTextAreaElement | null;
  if (box) {
    const changed = () => {
      text = box.value;
      const n = document.getElementById("ql-trcount");
      if (n) n.innerHTML = count(c);
      const go = document.getElementById("ql-trgo") as HTMLButtonElement | null;
      if (go) go.disabled = !canRun(c);
    };
    box.oninput = changed;
    box.onkeyup = changed; // IE11 misses input after a paste from the context menu
  }
  c.on("ql-trfrom", "click", () => {
    problem = null;
    c.readText((err, sel) => {
      if (err) problem = { kind: "error", text: c.t("ai.err.word") };
      else if (!sel || !/\S/.test(sel)) problem = { kind: "error", text: c.t("ai.noSelection") };
      else text = sel.slice(0, MAX_SOURCE_CHARS);
      c.rerender();
    });
  });
  c.on("ql-trgo", "click", () => run(c));
  c.on("ql-trstop", "click", () => {
    stopped = true;
  });
  c.on("ql-trcp", "click", () => {
    if (c.copyRich(output)) flash(c, "copied");
  });
  c.on("ql-trrep", "click", () => c.writeText(output, (err) => {
    if (err) {
      problem = { kind: "error", text: c.t("ai.noSelection") };
      c.rerenderKeep();
    } else flash(c, "replaced");
  }));
  c.on("ql-trins", "click", () => {
    const html = mdToWordHtml(output);
    const done = (ok: boolean) => {
      if (ok) flash(c, "inserted");
      else {
        problem = { kind: "error", text: c.t("chat.err.insert") };
        c.rerenderKeep();
      }
    };
    if (!c.hasWordApi()) return c.writeHtml(html, (err) => done(!err));
    Word.run((ctx) => {
      ctx.document.getSelection().insertHtml(html, "After");
      return ctx.sync();
    }).then(() => done(true), () => done(false));
  });
}

/** Signed out: forget the last result. */
export function resetTranslate() {
  output = "";
  text = "";
  docDone = null;
  problem = null;
}
