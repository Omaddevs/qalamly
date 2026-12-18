// AI Writer in the Office 2016/2019 pane: the main app's twelve operations (src/modules/writer) on the
// selection or the whole document, in the same markup, the result shown first, then put into Word on
// request. Word only.

import { WRITER_GROUPS, type WriterOperation } from "../modules/writer/operations";
import type { Ctx } from "./kit";
import { logActivity } from "./history";
import { mdToWordHtml } from "./md";
import { mdView } from "./mdview";
import { spin } from "./scan";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

// Drawn through OP_ICON, in the three weights the cards use:
// icons duo: Sparkle ArrowLineRight ArrowsOutSimple ListDashes ArrowsClockwise Briefcase Feather TextAUnderline SealCheck FlagBanner FlagCheckered TextH
// icons fill: Sparkle ArrowLineRight ArrowsOutSimple ListDashes ArrowsClockwise Briefcase Feather TextAUnderline SealCheck FlagBanner FlagCheckered TextH
const OP_ICON: Record<WriterOperation, string> = {
  generate: "Sparkle", continue: "ArrowLineRight", expand: "ArrowsOutSimple", summarize: "ListDashes",
  rewrite: "ArrowsClockwise", formal: "Briefcase", simplify: "Feather", spelling: "TextAUnderline", grammar: "SealCheck",
  intro: "FlagBanner", conclusion: "FlagCheckered", titles: "TextH",
};
const GROUP_TONE: Record<string, string> = { create: "g-create", edit: "g-edit", fix: "g-fix" };
/** Operations whose result stands in for the selected text. */
const REPLACES = ["rewrite", "formal", "simplify", "spelling", "grammar", "expand", "summarize"];
const QUICK = ["formal", "simple", "short", "list"];
const MAX_INPUT = 30000;
const MAX_INSTRUCTIONS = 1000;

let op: WriterOperation = "rewrite";
let scope: "selection" | "document" = "selection";
let instructions = "";
let output = "";
let usedScope: "selection" | "document" | null = null;
let truncated = false;
let busy = false;
let problem: Problem = null;
let note: "copied" | "inserted" | "replaced" | null = null;
/** Each run has its own number: an answer to a stopped one is dropped. */
let runNo = 0;

const trim = (t: string) => t.replace(/^\s+|\s+$/g, "");

export function writerView(c: Ctx): string {
  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="wr-orb" aria-hidden="true">' + c.icon("MagicWand", 26, true) + '</span><span class="tr-greet">' + c.icon("MagicWand", 15, true) + c.esc(c.t("wr.eyebrow")) + "</span>" +
    '<h2 class="tr-title wr-title">' + c.esc(c.t("wr.title")) + " <em>" + c.esc(c.t("wr.titleEm")) + "</em> " + c.esc(c.t("wr.titleEnd")) + '</h2><p class="tr-sub">' + c.esc(c.t("wr.sub")) + "</p></section>";
  for (let g = 0; g < WRITER_GROUPS.length; g++) {
    const group = WRITER_GROUPS[g] as (typeof WRITER_GROUPS)[number];
    h += '<section class="wr-group ' + GROUP_TONE[group.id] + '"><h3 class="wr-group-title">' + c.esc(c.t("wr.group." + group.id)) + "<span>" + group.ops.length + "</span></h3>" +
      '<div class="wr-ops" role="radiogroup" aria-label="' + c.esc(c.t("wr.group." + group.id)) + '">';
    for (let i = 0; i < group.ops.length; i++) {
      const o = group.ops[i] as WriterOperation;
      const on = o === op;
      h += '<button type="button" role="radio" aria-checked="' + on + '" class="wr-op' + (on ? " on" : "") + '" data-wop="' + o + '">' +
        '<span class="wr-op-ic">' + c.icon(OP_ICON[o], 17, on ? "fill" : "duo") + '</span><span class="wr-op-text"><span class="wr-op-name">' + c.esc(c.t("wr.op." + o)) + "</span>" +
        '<span class="wr-op-desc">' + c.esc(c.t("wr.desc." + o)) + "</span></span>" + (on ? '<span class="wr-op-check">' + c.icon("Check", 11, "bold") + "</span>" : "") + "</button>";
    }
    h += "</div></section>";
  }

  const needsInput = op !== "generate";
  h += '<section class="tr-card"><div class="wr-selected"><span class="wr-selected-ic">' + c.icon(OP_ICON[op], 18, "fill") + '</span><span class="wr-selected-text"><span class="tr-lang-cap">' +
    c.esc(c.t("wr.selected")) + '</span><span class="tr-lang-name">' + c.esc(c.t("wr.op." + op)) + "</span></span>";
  if (needsInput) {
    h += '<div class="tr-seg" role="radiogroup" aria-label="' + c.esc(c.t("common.scope")) + '">' + scopeBtn(c, "selection", c.icon("TextT", 14, "bold")) + scopeBtn(c, "document", c.icon("FileText", 14, "bold")) + "</div>";
  }
  h += '</div><div class="tr-pane in"><textarea class="tr-input wr-input" id="ql-wi" maxlength="' + MAX_INSTRUCTIONS + '" aria-label="' + c.esc(c.t("wr.instructions")) + '" placeholder="' +
    c.esc(c.t(needsInput ? "wr.instructionsPlaceholder" : "wr.topicPlaceholder")) + '">' + c.esc(instructions) + "</textarea>" +
    '<div class="wr-quick"><span class="wr-quick-label">' + c.icon("Sparkle", 11, "fill") + c.esc(c.t("wr.quick")) + "</span>";
  for (let i = 0; i < QUICK.length; i++) {
    const phrase = c.t("wr.q." + QUICK[i]);
    h += '<button type="button" class="wr-quick-chip' + (instructions.indexOf(phrase) >= 0 ? " on" : "") + '" data-wq="' + QUICK[i] + '">' + c.esc(phrase) + "</button>";
  }
  h += '</div><div class="tr-pane-foot"><span class="tr-count"><span id="ql-wcount">' + instructions.length + "</span><i> / " + MAX_INSTRUCTIONS + "</i></span></div></div>" +
    (needsInput ? '<p class="tr-hint">' + c.esc(c.t("wr.inputHint")) + "</p>" : "") +
    '<div class="wr-integrity">' + c.icon("ShieldCheck", 16, "fill") + "<span>" + c.esc(c.t("wr.integrity")) + "</span></div>" + problemHtml(c, problem) +
    (busy ? '<button type="button" class="tr-go" id="ql-wstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>"
      : '<button type="button" class="tr-go" id="ql-wrun"' + (!needsInput && !trim(instructions) ? " disabled" : "") + ">" + c.icon("Sparkle", 18, "fill") + c.esc(c.t("wr.op." + op)) + "</button>");

  const skel = '<div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div>';
  const off = !output || busy ? " disabled" : "";
  h += '<div class="tr-pane out">' +
    (busy ? '<div class="tr-out-empty">' + skel + "<span>" + spin(c, 13) + " " + c.esc(c.t("wr.running")) + "</span></div>"
      : output ? '<div class="tr-out-text">' + mdView(output) + "</div>" : '<div class="tr-out-empty">' + skel + "<span>" + c.esc(c.t("wr.outputEmpty")) + "</span></div>") +
    (truncated && output ? '<p class="tr-hint">' + c.esc(c.t("ai.truncated")) + "</p>" : "") + '<div class="tr-pane-foot">' +
    (note ? '<span class="tr-note">' + c.icon("Check", 13, "bold") + c.esc(c.t("ai." + note)) + "</span>" : "") +
    '<button type="button" class="tr-chip" id="ql-wcp"' + off + ">" + c.icon("Copy", 13, "bold") + c.esc(c.t("common.copy")) + "</button>" +
    (usedScope === "selection" && REPLACES.indexOf(op) >= 0 ? '<button type="button" class="tr-chip" id="ql-wrep"' + off + ">" + c.icon("ArrowsLeftRight", 13, "bold") + c.esc(c.t("common.replace")) + "</button>" : "") +
    '<button type="button" class="tr-chip" id="ql-wins"' + off + ">" + c.icon("FilePlus", 13, "bold") + c.esc(c.t("common.insert")) + "</button></div></div></section></div>";
  return h;
}

function scopeBtn(c: Ctx, s: "selection" | "document", ic: string): string {
  const label = c.esc(c.t("common." + s));
  return '<button type="button" role="radio" aria-checked="' + (scope === s) + '" title="' + label + '" aria-label="' + label + '"' + (scope === s ? ' class="on"' : "") + ' data-wscope="' + s + '">' + ic + "</button>";
}

function readInput(c: Ctx, done: (err: string | null, text?: string) => void) {
  if (scope === "selection" || !c.hasWordApi()) return c.readText(done);
  Word.run((ctx) => {
    const body = ctx.document.body;
    body.load("text");
    return ctx.sync().then(() => body.text);
  }).then((text) => done(null, String(text || "")), (e: { message?: string }) => done((e && e.message) || "?"));
}

function run(c: Ctx) {
  if (busy) return;
  const instr = trim(instructions);
  const fail = (p: Problem) => {
    busy = false;
    problem = p;
    c.rerenderKeep();
  };
  note = null;
  if (!c.signedIn()) return fail({ kind: "signIn" });
  if (op === "generate" && !instr) return;
  const usedOp = op;
  const from = scope;
  const go = (text?: string) => {
    const mine = ++runNo;
    busy = true;
    problem = null;
    output = "";
    c.rerenderKeep();
    const body: { operation: string; text?: string; instructions?: string } = { operation: usedOp };
    if (text !== undefined) body.text = text.slice(0, MAX_INPUT);
    if (instr) body.instructions = instr;
    c.api<{ text?: string; truncated?: boolean }>("POST", "ai/write", body, (err, res) => {
      if (mine !== runNo) return;
      if (err || !res || typeof res.text !== "string") return fail(describe(c, err));
      busy = false;
      output = res.text;
      truncated = !!res.truncated;
      usedScope = usedOp === "generate" ? null : from;
      logActivity(c, "writer", c.t("wr.op." + usedOp) + (usedScope ? " \u00b7 " + c.t("common." + usedScope) : ""),
        usedOp === "generate" ? instr : trim([instr, body.text || ""].join("\n\n")), output);
      c.rerenderKeep();
      c.loadUnits();
    });
  };
  if (op === "generate") return go();
  readInput(c, (err, text) => {
    if (err) return fail({ kind: "error", text: c.t("ai.err.word") });
    if (!text || !/\S/.test(text)) return fail({ kind: "error", text: c.t(from === "selection" ? "ai.noSelection" : "ai.emptyDoc") });
    go(text);
  });
}

function flash(c: Ctx, n: "copied" | "inserted" | "replaced") {
  note = n;
  problem = null;
  c.rerenderKeep();
  setTimeout(() => {
    if (note !== n) return;
    note = null;
    c.rerenderKeep();
  }, 2200);
}
function failed(c: Ctx, text: string) {
  problem = { kind: "error", text: c.t(text) };
  c.rerenderKeep();
}

/** After the selection, keeping Word's formatting of the answer; without Word's API, in its place. */
function insertAfter(c: Ctx, html: string) {
  const done = (err: string | null) => (err ? failed(c, "chat.err.insert") : flash(c, "inserted"));
  if (!c.hasWordApi()) return c.writeHtml(html, done);
  Word.run((ctx) => {
    ctx.document.getSelection().insertHtml(html, "After");
    return ctx.sync();
  }).then(() => done(null), () => done("?"));
}

export function bindWriter(c: Ctx) {
  bindProblem(c);
  const box = document.getElementById("ql-wi") as HTMLTextAreaElement | null;
  c.on("ql-wi", "input", () => {
    if (!box) return;
    instructions = box.value;
    const n = document.getElementById("ql-wcount");
    if (n) n.innerHTML = String(instructions.length);
    const go = document.getElementById("ql-wrun") as HTMLButtonElement | null;
    if (go) go.disabled = op === "generate" && !trim(instructions);
  });
  c.onEach("data-wop", (v) => {
    op = v as WriterOperation;
    c.rerender();
  });
  c.onEach("data-wscope", (v) => {
    scope = v === "document" ? "document" : "selection";
    c.rerender();
  });
  c.onEach("data-wq", (v) => {
    const phrase = c.t("wr.q." + v);
    const cur = trim(instructions);
    if (cur.indexOf(phrase) >= 0) instructions = cur.replace(phrase, "").replace(/,\s*,/g, ",").replace(/^[,\s]+|[,\s]+$/g, "");
    else instructions = (cur ? cur.replace(/[,\s]+$/, "") + ", " + phrase : phrase).slice(0, MAX_INSTRUCTIONS);
    c.rerender();
  });
  c.on("ql-wrun", "click", () => run(c));
  c.on("ql-wstop", "click", () => {
    runNo++;
    busy = false;
    c.rerender();
  });
  c.on("ql-wrep", "click", () => c.readText((err, text) => {
    // Nothing selected any more: the answer must not land at the cursor instead.
    if (err || !text || !/\S/.test(text)) return failed(c, err ? "ai.err.word" : "ai.noSelection");
    c.writeHtml(mdToWordHtml(output), (e) => (e ? failed(c, "ai.err.word") : flash(c, "replaced")));
  }));
  c.on("ql-wins", "click", () => insertAfter(c, mdToWordHtml(output)));
  c.on("ql-wcp", "click", () => (c.copyRich(output) ? flash(c, "copied") : failed(c, "chat.err.generic")));
}

/** Signed out: forget the last answer. */
export function resetWriter() {
  runNo++;
  busy = false;
  problem = null;
  note = null;
  output = "";
  usedScope = null;
  truncated = false;
}
