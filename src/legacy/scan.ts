// "Picture or PDF to Word" in the Office 2016/2019 pane, as the main app has it
// (src/modules/scan/ScanView.tsx): photos, scans and PDFs of a document read by AI into template
// Markdown, built into a .docx by the main app's own builder (src/modules/templates/docx), and
// opened in Word or put into this document by its own Office service (src/services/office/document.ts).

import { guessLang } from "../services/ai/guessLang";
import { insertDocxIntoDocument, openDocxAsNewDocument } from "../services/office/docxFile";
import { parseTemplateMarkdown, spansText } from "../modules/templates/docx/blocks";
import { buildDocx, docxFileName, type BuildInput } from "../modules/templates/docx/build";
import { toBase64 } from "../modules/templates/docx/zip";
import type { Ctx } from "./kit";
import { logActivity } from "./history";
import { mdView, previewText } from "./mdview";
import { dataSize, MAX_ATTACHMENTS, MAX_DATA_CHARS, readFile, type Attachment } from "./files";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

type ScanFile = Exclude<Attachment, { kind: "text" }>;
const ACCEPT = "image/png,image/jpeg,image/gif,image/webp,application/pdf";

let files: ScanFile[] = [];
let reading = 0;
let text = "";
let stage: "pick" | "reading" | "done" = "pick";
let truncated = false;
let problem: Problem = null;
let acting = false;
let note: "opened" | "inserted" | null = null;
/** Each reading has its own number: an answer from a stopped one is dropped. */
let run = 0;

export const spin = (c: Ctx, size: number) => c.icon("CircleNotch", size).replace('class="ql-ic"', 'class="ql-ic au-spin"');

function buildInput(): BuildInput | null {
  if (stage !== "done" || !text.replace(/^\s+|\s+$/g, "")) return null;
  const blocks = parseTemplateMarkdown(text, 0);
  let title = files[0] ? files[0].name.replace(/\.[^.]+$/, "") : "qalamly";
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i] as (typeof blocks)[number];
    if (b.type === "heading") {
      title = spansText(b.spans);
      break;
    }
  }
  return { templateId: "scan", lang: guessLang(text), title, info: { year: new Date().getFullYear() }, blocks };
}

export function scanView(c: Ctx): string {
  let h = '<div class="tr tc"><div class="tc-head"><button type="button" class="tc-back" id="ql-scback">' + c.icon("ArrowLeft", 15, "bold") + c.esc(c.t("tpl.back")) + "</button>" +
    '<span class="tp-cat">' + c.icon("Scan", 12, "fill") + c.esc(c.t("scan.badge")) + '</span><h2 class="tc-title">' + c.esc(c.t("scan.title")) + '</h2><p class="tc-desc">' + c.esc(c.t("scan.sub")) + "</p></div>" +
    '<section class="tr-card">';
  if (stage === "pick") {
    h += '<button type="button" class="sc-drop" id="ql-scdrop"><span class="sc-drop-ic">' + c.icon("Paperclip", 22, true) + "</span><b>" + c.esc(c.t("scan.pick")) + "</b><span>" +
      c.esc(c.t("scan.pickHint", { max: MAX_ATTACHMENTS })) + '</span></button><input type="file" id="ql-scfile" accept="' + ACCEPT + '" multiple style="display:none">';
    if (files.length || reading) {
      h += '<ol class="sc-files">';
      for (let i = 0; i < files.length; i++) {
        const f = files[i] as ScanFile;
        h += "<li>" + (f.kind === "pdf" ? c.icon("FilePdf", 16, true) : c.icon("ImageSquare", 16, true)) + '<span title="' + c.esc(f.name) + '">' + c.esc(f.name) + "</span>" +
          '<button type="button" data-scrm="' + i + '" aria-label="' + c.esc(c.t("scan.remove")) + '">' + c.icon("X", 12, "bold") + "</button></li>";
      }
      if (reading) h += '<li class="sc-reading">' + spin(c, 14) + c.esc(c.t("scan.loading")) + "</li>";
      h += "</ol>";
    }
    if (files.length > 1) h += '<p class="tc-hint">' + c.esc(c.t("scan.orderHint")) + "</p>";
    h += problemHtml(c, problem) + '<button type="button" class="tr-go" id="ql-scrun"' + (!files.length || reading ? " disabled" : "") + ">" + c.icon("Sparkle", 18, "fill") + c.esc(c.t("scan.run")) + "</button>";
  } else {
    h += '<span class="tc-label">' + c.esc(c.t(stage === "reading" ? "scan.reading" : "scan.result")) + '</span><div class="tc-live" id="ql-sclive">' +
      (text ? mdView(previewText(text)) : '<div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div>') + "</div>";
    if (stage === "reading") h += '<button type="button" class="tr-go" id="ql-scstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>";
    else {
      const ready = !!buildInput();
      if (truncated) h += '<p class="tr-hint">' + c.esc(c.t("ai.truncated")) + "</p>";
      h += '<button type="button" class="tr-go" id="ql-scopen"' + (acting || !ready ? " disabled" : "") + ">" + (acting ? spin(c, 18) : c.icon("FilePlus", 18, "fill")) + c.esc(c.t("tpl.open")) + "</button>" +
        '<button type="button" class="btn tc-wide" id="ql-scins"' + (acting || !ready ? " disabled" : "") + ">" + c.icon("FileArrowUp", 16, "bold") + c.esc(c.t("tpl.insert")) + "</button>" +
        '<button type="button" class="tr-chip tc-wide" id="ql-scdl"' + (!ready ? " disabled" : "") + ">" + c.icon("DownloadSimple", 14, "bold") + c.esc(c.t("tpl.download")) + "</button>";
      if (note) h += '<div class="tl-notice ok" role="status">' + c.icon("CheckCircle", 16, "fill") + "<span>" + c.esc(c.t(note === "opened" ? "tpl.opened" : "tpl.inserted")) + "</span></div>";
      h += problemHtml(c, problem) + '<div class="wr-integrity">' + c.icon("ShieldCheck", 16, "fill") + "<span>" + c.esc(c.t("scan.verify")) + "</span></div>" +
        '<div class="tc-row"><button type="button" class="tr-chip" id="ql-scagain">' + c.icon("FilePlus", 13, "bold") + c.esc(c.t("scan.again")) + "</button></div>";
    }
  }
  return h + "</section></div>";
}

function add(c: Ctx, picked: File[]) {
  problem = null;
  const room = MAX_ATTACHMENTS - files.length;
  if (picked.length > room) problem = { kind: "error", text: c.t("chat.file.limit", { max: MAX_ATTACHMENTS }) };
  const take = picked.slice(0, Math.max(0, room));
  reading += take.length;
  c.rerender();
  for (let i = 0; i < take.length; i++) {
    const file = take[i] as File;
    readFile(file, (err, a) => {
      reading--;
      if (!err && a && a.kind === "text") err = "unsupported";
      if (err || !a) problem = { kind: "error", text: c.t("chat.file." + (err || "unreadable"), { name: file.name }) };
      else if (dataSize((files as Attachment[]).concat([a])) > MAX_DATA_CHARS) problem = { kind: "error", text: c.t("chat.file.total") };
      else files.push(a as ScanFile);
      c.rerender();
    });
  }
}

/** Save a built document to the computer (Internet Explorer has its own call for it). */
export function downloadDocx(input: BuildInput) {
  const bytes = buildDocx(input);
  const name = docxFileName(input.title);
  const blob = new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  const nav = navigator as unknown as { msSaveOrOpenBlob?: (b: Blob, n: string) => boolean };
  if (nav.msSaveOrOpenBlob) {
    nav.msSaveOrOpenBlob(blob, name);
    return;
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

export function bindScan(c: Ctx, back: () => void) {
  bindProblem(c);
  c.on("ql-scback", "click", () => {
    run++;
    stage = stage === "reading" ? "pick" : stage;
    back();
  });
  const input = document.getElementById("ql-scfile") as HTMLInputElement | null;
  c.on("ql-scdrop", "click", () => {
    if (input) input.click();
  });
  if (input) input.onchange = () => {
    const list: File[] = [];
    if (input.files) for (let i = 0; i < input.files.length; i++) list.push(input.files[i] as File);
    input.value = "";
    add(c, list);
  };
  c.onEach("data-scrm", (v) => {
    files.splice(Number(v), 1);
    c.rerender();
  });
  c.on("ql-scrun", "click", () => {
    if (!c.signedIn()) {
      problem = { kind: "signIn" };
      return c.rerender();
    }
    problem = null;
    note = null;
    text = "";
    stage = "reading";
    const mine = ++run;
    c.rerender();
    c.stream("ai/scan/stream", { files }, (t) => {
      if (mine !== run) return;
      text = t;
      c.rerenderKeep();
      const live = document.getElementById("ql-sclive");
      if (live) live.scrollTop = live.scrollHeight;
    }, (err, data, t) => {
      if (mine !== run) return;
      if (err) {
        problem = describe(c, err);
        stage = "pick";
        return c.rerender();
      }
      text = data && typeof data.text === "string" ? data.text : t || text;
      truncated = !!data && data.truncated === true;
      stage = "done";
      logActivity(c, "scan", files.map((f) => f.name).join(", "), "", text);
      c.loadUnits();
      c.rerender();
    });
  });
  c.on("ql-scstop", "click", () => {
    run++;
    stage = "pick";
    c.rerender();
  });
  const act = (kind: "open" | "insert") => {
    const input2 = buildInput();
    if (!input2) return;
    problem = null;
    note = null;
    acting = true;
    c.rerender();
    const b64 = toBase64(buildDocx(input2));
    (kind === "open" ? openDocxAsNewDocument(b64) : insertDocxIntoDocument(b64)).then(() => {
      acting = false;
      note = kind === "open" ? "opened" : "inserted";
      c.rerender();
    }, () => {
      acting = false;
      problem = { kind: "error", text: c.t(kind === "open" ? "tpl.err.open" : "tpl.err.insert") };
      c.rerender();
    });
  };
  c.on("ql-scopen", "click", () => act("open"));
  c.on("ql-scins", "click", () => act("insert"));
  c.on("ql-scdl", "click", () => {
    const i = buildInput();
    if (i) downloadDocx(i);
  });
  c.on("ql-scagain", "click", () => {
    resetScan();
    c.rerender();
  });
}

export function resetScan() {
  run++;
  files = [];
  text = "";
  note = null;
  problem = null;
  stage = "pick";
}
