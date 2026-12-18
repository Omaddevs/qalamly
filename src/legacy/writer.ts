// AI Writer in the lite pane: the main app's twelve operations (src/modules/writer) on the selection
// or the whole document, the result shown first, then put into Word on request. Word only.

import { WRITER_GROUPS, type WriterOperation } from "../modules/writer/operations";
import type { Ctx } from "./kit";
import { logActivity } from "./history";
import { mdToHtml, mdToText } from "./md";

const OP_ICON: Record<string, string> = {
  generate: "Sparkle", continue: "ArrowRight", expand: "ArrowRight", summarize: "Checks", rewrite: "ArrowsClockwise",
  formal: "PenNib", simplify: "PenNib", spelling: "TextAUnderline", grammar: "SealCheck", intro: "ArrowRight",
  conclusion: "Check", titles: "TextAa",
};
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

export function writerView(c: Ctx): string {
  let h = c.hero("PenNib", "wr.eyebrow", "wr.title", "wr.titleEm", "wr.sub", "wr.titleEnd");
  if (!c.signedIn()) return h + c.needLogin();
  h += '<div class="ql-card">';
  for (let g = 0; g < WRITER_GROUPS.length; g++) {
    const group = WRITER_GROUPS[g] as (typeof WRITER_GROUPS)[number];
    h += '<span class="ql-cap">' + c.esc(c.t("wr.group." + group.id)) + '</span><div class="ql-ops">';
    for (let i = 0; i < group.ops.length; i++) {
      const o = group.ops[i] as WriterOperation;
      h += '<button type="button" class="ql-op' + (o === op ? " on" : "") + '" data-wop="' + o + '" title="' + c.esc(c.t("wr.desc." + o)) + '">' +
        c.icon(OP_ICON[o] || "Sparkle", 15) + "<span>" + c.esc(c.t("wr.op." + o)) + "</span></button>";
    }
    h += "</div>";
  }
  h += "</div>";

  h += '<div class="ql-card"><span class="ql-cap">' + c.esc(c.t("wr.selected")) + ": " + c.esc(c.t("wr.op." + op)) + "</span>" +
    '<p class="ql-small" style="margin:0 2px 8px">' + c.esc(c.t("wr.desc." + op)) + "</p>";
  if (op !== "generate") {
    h += '<span class="ql-cap">' + c.esc(c.t("common.scope")) + '</span><span class="ql-seg ql-seg-wide">' +
      '<a data-wscope="selection"' + (scope === "selection" ? ' class="on"' : "") + ">" + c.esc(c.t("common.selection")) + "</a>" +
      '<a data-wscope="document"' + (scope === "document" ? ' class="on"' : "") + ">" + c.esc(c.t("common.document")) + "</a></span>";
  }
  h += "<label>" + c.esc(c.t(op === "generate" ? "wr.op.generate" : "wr.instructions")) + "</label>" +
    '<textarea id="ql-wi" maxlength="' + MAX_INSTRUCTIONS + '" placeholder="' + c.esc(c.t(op === "generate" ? "wr.topicPlaceholder" : "wr.instructionsPlaceholder")) + '">' +
    c.esc(instructions) + "</textarea>" +
    '<div class="ql-quick"><span class="ql-small">' + c.esc(c.t("wr.quick")) + ":</span> ";
  for (let i = 0; i < QUICK.length; i++) {
    const phrase = c.t("wr.q." + QUICK[i]);
    h += '<button type="button" class="ql-chip sm' + (instructions.indexOf(phrase) >= 0 ? " on" : "") + '" data-wq="' + QUICK[i] + '">' + c.esc(phrase) + "</button>";
  }
  h += "</div>" +
    '<button class="ql-btn wide" id="ql-wrun" type="button">' + c.icon("Sparkle", 18) + c.esc(c.t("wr.run")) + "</button>" +
    '<div class="ql-status" id="ql-st"></div>';
  if (output) {
    const canReplace = usedScope === "selection" && REPLACES.indexOf(op) >= 0;
    h += '<div class="ql-out ql-md">' + mdToHtml(output) + "</div>" +
      (truncated ? '<p class="ql-small">' + c.esc(c.t("ai.truncated")) + "</p>" : "") +
      (canReplace ? '<button class="ql-btn sec" id="ql-wrep" type="button">' + c.icon("ArrowsClockwise", 13) + c.esc(c.t("common.replace")) + "</button>" : "") +
      '<button class="ql-btn sec" id="ql-wins" type="button">' + c.icon("ArrowRight", 13) + c.esc(c.t("common.insert")) + "</button>" +
      '<button class="ql-btn sec" id="ql-wcp" type="button">' + c.icon("Copy", 13) + c.esc(c.t("common.copy")) + "</button>";
  }
  h += "</div>" + '<p class="ql-sub" style="padding:0 4px">' + c.esc(c.t("wr.integrity")) + "</p>";
  return h;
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
  if (c.isBusy()) return;
  instructions = (document.getElementById("ql-wi") as HTMLTextAreaElement).value;
  const instr = instructions.replace(/^\s+|\s+$/g, "");
  if (op === "generate" && !instr) return c.status("ql-st", c.t("wr.topicPlaceholder"), "err");
  const go = (text?: string) => {
    c.setBusy(true);
    c.status("ql-st", c.t("wr.running"));
    const body: { operation: string; text?: string; instructions?: string } = { operation: op };
    if (text !== undefined) body.text = text.slice(0, MAX_INPUT);
    if (instr) body.instructions = instr;
    c.api<{ text?: string; truncated?: boolean }>("POST", "ai/write", body, (err, res) => {
      c.setBusy(false);
      if (err || !res) return c.status("ql-st", err ? c.errorText(err) : c.t("errGeneric"), "err");
      output = String(res.text || "");
      truncated = !!res.truncated;
      usedScope = op === "generate" ? null : scope;
      logActivity(c, "writer", c.t("wr.op." + op) + (usedScope ? " \u00b7 " + c.t(usedScope === "selection" ? "common.selection" : "common.document") : ""),
        op === "generate" ? instr : [instr, text || ""].join("\n\n").replace(/^\s+/, ""), output);
      c.rerender();
      c.loadUnits();
    });
  };
  if (op === "generate") return go();
  readInput(c, (err, text) => {
    if (err) return c.status("ql-st", c.t("ai.err.word"), "err");
    if (!text || !/\S/.test(text)) return c.status("ql-st", c.t(scope === "selection" ? "ai.noSelection" : "ai.emptyDoc"), "err");
    go(text);
  });
}

/** After the selection, keeping Word's formatting of the answer; without Word's API, in its place. */
function insertAfter(c: Ctx, html: string) {
  const done = (err: string | null) => c.status("ql-st", err ? c.t("ai.err.word") : c.t("inserted"), err ? "err" : "ok");
  if (!c.hasWordApi()) return c.writeHtml(html, done);
  Word.run((ctx) => {
    ctx.document.getSelection().insertHtml(html, "After");
    return ctx.sync();
  }).then(() => done(null), () => done("?"));
}

export function bindWriter(c: Ctx) {
  const keep = () => {
    const el = document.getElementById("ql-wi") as HTMLTextAreaElement | null;
    if (el) instructions = el.value;
  };
  c.onEach("data-wop", (v) => {
    keep();
    op = v as WriterOperation;
    c.rerender();
  });
  c.onEach("data-wscope", (v) => {
    keep();
    scope = v === "document" ? "document" : "selection";
    c.rerender();
  });
  c.onEach("data-wq", (v) => {
    keep();
    const phrase = c.t("wr.q." + v);
    const cur = instructions.replace(/^\s+|\s+$/g, "");
    if (cur.indexOf(phrase) >= 0) instructions = cur.replace(phrase, "").replace(/,\s*,/g, ",").replace(/^[,\s]+|[,\s]+$/g, "");
    else instructions = (cur ? cur.replace(/[,\s]+$/, "") + ", " + phrase : phrase).slice(0, MAX_INSTRUCTIONS);
    c.rerender();
  });
  c.on("ql-wrun", "click", () => run(c));
  c.on("ql-wrep", "click", () => c.writeHtml(mdToHtml(output), (err) => c.status("ql-st", err ? c.t("ai.noSelection") : c.t("inserted"), err ? "err" : "ok")));
  c.on("ql-wins", "click", () => insertAfter(c, mdToHtml(output)));
  c.on("ql-wcp", "click", () => c.status("ql-st", c.copyText(mdToText(output)) ? c.t("copied") : c.t("errGeneric"), "ok"));
}

/** Signed out: forget the last answer. */
export function resetWriter() {
  output = "";
  usedScope = null;
  truncated = false;
}
