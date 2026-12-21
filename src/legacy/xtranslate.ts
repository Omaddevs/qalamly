// Excel's Translate section in the Office 2016/2019 pane, as the main app has it
// (src/modules/excelKit/ExcelTranslateView.tsx): the text cells of the selection, the sheet or the
// workbook translated in place, with Undo. Same markup; the cells are read and written by the main
// app's own service (src/services/office/excelReview.ts).

import { batchItems } from "../services/ai/batch";
import { useXk } from "../modules/excelKit/texts";
import { useXr } from "../modules/excelReview/texts";
import { TRANSLATION_LANGUAGES, type SourceLanguage, type TranslationLanguage } from "../modules/translation/languages";
import { readTextCells, writeTextCells, type CellScope, type TextCell } from "../services/office/excelReview";
import type { Ctx } from "./kit";
import { bindGlossary, glossaryCard } from "./glossary";
import { logActivity } from "./history";
import { setShimLocale } from "./i18n-shim";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

type Change = TextCell & { next: string };
const LETTER = /[A-Za-zÀ-ɏЀ-ӿ]/;

let scope: CellScope = "selection";
let source: SourceLanguage = "auto";
let target: TranslationLanguage | null = null;
let progress: { done: number; total: number } | null = null;
let stopped = false;
let problem: Problem = null;
let note: { ok: boolean; text: string } | null = null;
let undo: Change[] | null = null;
/** While translating: stop and write what is translated so far (as the main app does on Stop). */
let halt: (() => void) | null = null;

const xk = (c: Ctx) => {
  setShimLocale(c.lang());
  return useXk() as (k: string, p?: Record<string, string | number>) => string;
};
const to = (c: Ctx): TranslationLanguage => target || (c.lang() === "uz" ? "ru" : "uz");
const langName = (c: Ctx, code: SourceLanguage) => (code === "auto" ? c.t("tr.autoShort") : c.t("lang." + code));

export function xTranslateView(c: Ctx): string {
  const x = xk(c);
  const busy = progress !== null;
  const dis = busy ? " disabled" : "";
  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="wr-orb" aria-hidden="true">' + c.icon("Translate", 26, true) + "</span>" +
    '<span class="tr-greet">' + c.icon("Translate", 15, true) + "Excel</span>" +
    '<h2 class="tr-title wr-title">' + c.esc(x("tr.title")) + " <em>" + c.esc(x("tr.titleEm")) + "</em></h2>" +
    '<p class="tr-sub">' + c.esc(x("tr.sub")) + "</p></section>";

  h += '<section class="tr-card"><span class="tc-label">' + c.esc(x("tr.where")) + '</span><div role="radiogroup" class="ql-wrap6">';
  const scopes: CellScope[] = ["selection", "sheet", "workbook"];
  for (let i = 0; i < scopes.length; i++) {
    const s = scopes[i] as CellScope;
    h += '<button type="button" role="radio" aria-checked="' + (scope === s) + '"' + dis + ' class="' + (scope === s ? "btn primary sm" : "tr-chip") + '" data-xtscope="' + s + '">' + c.esc((useXr() as (k: string) => string)("scope." + s)) + "</button>";
  }
  h += '</div><span class="tc-label">' + c.esc(x("tr.from")) + '</span><div class="xk-chips">';
  const sources: SourceLanguage[] = ["auto"];
  for (let i = 0; i < TRANSLATION_LANGUAGES.length; i++) sources.push(TRANSLATION_LANGUAGES[i] as TranslationLanguage);
  for (let i = 0; i < sources.length; i++) {
    const l = sources[i] as SourceLanguage;
    h += '<button type="button"' + dis + ' class="' + (source === l ? "btn primary sm" : "tr-chip") + '" data-xtsrc="' + l + '">' + c.esc(l === "auto" ? x("tr.auto") : c.t("lang." + l)) + "</button>";
  }
  h += '</div><span class="tc-label">' + c.esc(x("tr.to")) + " " + c.icon("ArrowRight", 11, "bold") + '</span><div class="xk-chips">';
  for (let i = 0; i < TRANSLATION_LANGUAGES.length; i++) {
    const l = TRANSLATION_LANGUAGES[i] as TranslationLanguage;
    h += '<button type="button"' + dis + ' class="' + (to(c) === l ? "btn primary sm" : "tr-chip") + '" data-xtdst="' + l + '">' + c.esc(c.t("lang." + l)) + "</button>";
  }
  h += "</div>" + problemHtml(c, problem);
  if (progress) h += '<button type="button" class="tr-go" id="ql-xtstop">' + c.icon("Stop", 18, "fill") + c.esc(x("tr.running", { done: progress.done, total: progress.total })) + "</button>";
  else h += '<button type="button" class="tr-go" id="ql-xtrun"' + (source === to(c) ? " disabled" : "") + ">" + c.icon("Translate", 18, "bold") + c.esc(x("tr.run")) + "</button>";
  if (note) {
    h += '<div class="tl-notice ' + (note.ok ? "ok" : "error") + '" role="status">' + (note.ok ? c.icon("CheckCircle", 16, "fill") : c.icon("WarningCircle", 16, "fill")) +
      "<span>" + c.esc(note.text) + "</span></div>";
  }
  if (undo && undo.length) h += '<button type="button" class="tr-chip" id="ql-xtundo">' + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(x("undo")) + "</button>";
  return h + '<p class="sp-hint">' + c.esc(x("tr.note")) + "</p></section>" + glossaryCard(c) + "</div>";
}

function excelError(c: Ctx, err: unknown) {
  note = { ok: false, text: xk(c)(err instanceof Error && err.message === "too many cells" ? "err.tooMany" : "err.excel") };
}

function write(c: Ctx, changes: Change[]) {
  const x = xk(c);
  const src = source;
  const dst = to(c);
  writeTextCells(changes).then((ok) => {
    const written: Change[] = [];
    for (let i = 0; i < changes.length; i++) if (ok[i]) written.push(changes[i] as Change);
    undo = written.map((ch) => ({ sheet: ch.sheet, address: ch.address, text: ch.next, next: ch.text }));
    note = { ok: true, text: x("tr.done", { count: written.length }) };
    progress = null;
    if (written.length) {
      logActivity(c, "cellsTranslate", langName(c, src) + " → " + langName(c, dst) + " · " + c.t("hist.label.cells", { count: written.length }), "",
        written.map((ch) => ch.text + " → " + ch.next).join("\n"));
    }
    c.loadUnits();
    c.rerender();
  }, (err: unknown) => {
    progress = null;
    excelError(c, err);
    c.rerender();
  });
}

function run(c: Ctx) {
  if (progress) return;
  if (!c.signedIn()) {
    problem = { kind: "signIn" };
    return c.rerender();
  }
  const x = xk(c);
  problem = null;
  note = null;
  readTextCells(scope).then((all) => {
    const cells = all.filter((cell) => LETTER.test(cell.text));
    if (!cells.length) {
      note = { ok: false, text: x("tr.noText") };
      return c.rerender();
    }
    const batches = batchItems(cells, (cell) => cell.text.length);
    const changes: Change[] = [];
    let done = 0;
    stopped = false;
    progress = { done: 0, total: cells.length };
    halt = () => {
      stopped = true;
      halt = null;
      if (changes.length) write(c, changes);
      else {
        progress = null;
        c.rerender();
      }
    };
    c.rerender();
    const next = (b: number) => {
      if (stopped) return;
      if (b >= batches.length) {
        halt = null;
        return write(c, changes);
      }
      const batch = batches[b] as TextCell[];
      c.api<{ translations?: string[] }>("POST", "translate", { texts: batch.map((cell) => cell.text), source, target: to(c) }, (e, res) => {
        if (stopped) return;
        if (e || !res || !res.translations) {
          halt = null;
          problem = describe(c, e);
          if (!changes.length) {
            progress = null;
            return c.rerender();
          }
          return write(c, changes);
        }
        const out = res.translations;
        for (let i = 0; i < batch.length; i++) {
          const cell = batch[i] as TextCell;
          const nxt = out[i] === undefined ? cell.text : (out[i] as string);
          if (nxt.replace(/^\s+|\s+$/g, "") && nxt !== cell.text) changes.push({ sheet: cell.sheet, address: cell.address, text: cell.text, next: nxt });
        }
        done += batch.length;
        progress = { done, total: cells.length };
        c.rerender();
        next(b + 1);
      });
    };
    next(0);
  }, (err: unknown) => {
    excelError(c, err);
    c.rerender();
  });
}

export function bindXTranslate(c: Ctx) {
  bindGlossary(c);
  bindProblem(c);
  c.onEach("data-xtscope", (v) => {
    scope = v as CellScope;
    c.rerender();
  });
  c.onEach("data-xtsrc", (v) => {
    source = v as SourceLanguage;
    c.rerender();
  });
  c.onEach("data-xtdst", (v) => {
    target = v as TranslationLanguage;
    c.rerender();
  });
  c.on("ql-xtrun", "click", () => run(c));
  c.on("ql-xtstop", "click", () => {
    if (halt) halt();
  });
  c.on("ql-xtundo", "click", () => {
    if (!undo) return;
    const list = undo;
    writeTextCells(list).then(() => {
      undo = null;
      note = { ok: true, text: xk(c)("undone") };
      c.rerender();
    }, () => {
      note = { ok: false, text: xk(c)("err.excel") };
      c.rerender();
    });
  });
}

export function resetXTranslate() {
  stopped = true;
  halt = null;
  progress = null;
  problem = null;
  note = null;
  undo = null;
}
