// The Review section ("Tekşiruv") of the Office 2016/2019 pane, as the main app has it:
// - Word (src/modules/compare/ReviewView.tsx): spelling of the whole document, and comparing two
//   versions of a document (the open one or a file, against a file);
// - Excel (src/modules/excelReview/ExcelReviewView.tsx): spelling of text cells, comparing sheets
//   (or a sheet and a file), and Cyrillic ↔ Latin for cells.
// Same markup and class names as the React views; the Excel cells are read and written by the
// main app's own service (src/services/office/excelReview.ts), the comparing by its own modules.

import { compareTexts, paragraphsOf, type Change } from "../modules/compare/diff";
import { diffGrids, gridText, type CellDiff } from "../modules/excelReview/compareGrid";
import { useXr } from "../modules/excelReview/texts";
import { convert, detectScript, WORD, type Script } from "../modules/transliteration/alifbo";
import { delimitedRows, xlsxPartWanted, xlsxRowsOf } from "../modules/merge/table";
import { listSheets, markCells, readSheetGrid, readTextCells, selectCell, writeTextCells, type CellScope, type TextCell } from "../services/office/excelReview";
import type { ApiErr, Ctx } from "./kit";
import { logActivity } from "./history";
import { mdView } from "./mdview";
import { ACCEPT, readFile, unzip, utf8, type Attachment } from "./files";
import { setShimLocale } from "./i18n-shim";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

type Kind = "spelling" | "grammar" | "punctuation";
type St = "open" | "fixed" | "skipped" | "failed";
interface Item { id: number; paragraph: number; find: string; replace: string; kind: Kind; note: string; count: number; status: St }

/** The server's limits for one spelling request (backend/src/ai/routes.ts LIMITS). */
const BATCH_ITEMS = 200;
const BATCH_CHARS = 8000;
const LETTER = /[A-Za-zÀ-ɏЀ-ӿ]/;
const MAX_TEXT = 120000;
const LIST_MAX = 300;
const CELL_STYLE = "font-family:ui-monospace,Menlo,Consolas,monospace;font-size:11.5px";

type Mode = "spell" | "compare" | "translit";
let mode: Mode = "spell";

const isExcel = (c: Ctx) => c.app() === "excel";
const xr = (c: Ctx) => {
  setShimLocale(c.lang());
  return useXr() as (k: string, p?: Record<string, string | number>) => string;
};

/** The page's header card; the icons are given as c.icon(...) calls (the build keeps only icons it sees named). */
function head(c: Ctx, orb: string, greetIcon: string, greet: string, title: string, em: string, sub: string): string {
  return '<section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="wr-orb" aria-hidden="true">' + orb + "</span>" +
    '<span class="tr-greet">' + greetIcon + c.esc(greet) + "</span>" +
    '<h2 class="tr-title wr-title">' + c.esc(title) + " <em>" + c.esc(em) + "</em></h2>" +
    '<p class="tr-sub">' + c.esc(sub) + "</p></section>";
}
/** The turning circle, as the main app's au-spin. */
const spin = (c: Ctx, size: number) => c.icon("CircleNotch", size).replace('class="ql-ic"', 'class="ql-ic au-spin"');
const notice = (c: Ctx, ok: boolean, text: string) =>
  '<div class="tl-notice ' + (ok ? "ok" : "error") + '" role="' + (ok ? "status" : "alert") + '">' + (ok ? c.icon("CheckCircle", 16, "fill") : c.icon("WarningCircle", 16, "fill")) + "<span>" + c.esc(text) + "</span></div>";

export function reviewView(c: Ctx): string {
  const x = isExcel(c);
  const modes: Mode[] = x ? ["spell", "compare", "translit"] : ["spell", "compare"];
  const icon = (m: Mode, fill: boolean) => m === "spell" ? (fill ? c.icon("SealCheck", 15, "fill") : c.icon("SealCheck", 15, "bold"))
    : m === "compare" ? (fill ? c.icon("ArrowsLeftRight", 15, "fill") : c.icon("ArrowsLeftRight", 15, "bold"))
    : fill ? c.icon("TextAa", 15, "fill") : c.icon("TextAa", 15, "bold");
  let h = '<div class="rv-modes" role="tablist">';
  for (let i = 0; i < modes.length; i++) {
    const m = modes[i] as Mode;
    const on = mode === m;
    h += '<button type="button" role="tab" aria-selected="' + on + '"' + (on ? ' class="on"' : "") + ' data-rvmode="' + m + '">' +
      icon(m, on && (x || m === "spell")) + c.esc(x ? xr(c)("mode." + m) : c.t(m === "spell" ? "rv.spell" : "rv.compare")) + "</button>";
  }
  h += "</div>";
  if (mode === "compare") return h + (x ? xCompareView(c) : compareView(c));
  if (mode === "translit" && x) return h + xTranslitView(c);
  return h + spellView(c);
}

// ── spelling ─────────────────────────────────────────────────────────────────
let items: Item[] | null = null;
let progress: { done: number; total: number } | null = null;
let stopped = false;
let fixing = false;
let spProblem: Problem = null;
/** Word: the paragraphs as read. Excel: each checked cell, and what it holds now. */
let texts: string[] = [];
let cells: TextCell[] = [];
let now: string[] = [];
/** Excel: what each fixed cell held before its first fix, for Undo. */
let undo: Record<number, string> = {};
let undoCount = 0;
let scope: CellScope = "sheet";

function scopePicker(c: Ctx, value: CellScope, attr: string, disabled: boolean): string {
  const list: CellScope[] = ["selection", "sheet", "workbook"];
  let h = '<div role="radiogroup" class="ql-wrap6">';
  for (let i = 0; i < list.length; i++) {
    const s = list[i] as CellScope;
    h += '<button type="button" role="radio" aria-checked="' + (value === s) + '"' + (disabled ? " disabled" : "") +
      ' class="' + (value === s ? "btn primary sm" : "tr-chip") + '" ' + attr + '="' + s + '">' + c.esc(xr(c)("scope." + s)) + "</button>";
  }
  return h + "</div>";
}

function spellView(c: Ctx): string {
  const x = isExcel(c);
  const X = xr(c);
  const tx = (k: string, p?: Record<string, string | number>) => (x ? X(k, p) : c.t(k, p));
  let h = '<div class="tr">' + (x
    ? head(c, c.icon("TextAUnderline", 26, true), c.icon("SealCheck", 15, true), "Excel", X("sp.title"), X("sp.titleEm"), X("sp.sub"))
    : head(c, c.icon("TextAUnderline", 26, true), c.icon("SealCheck", 15, true), c.t("sp.eyebrow"), c.t("sp.title"), c.t("sp.titleEm"), c.t("sp.sub")));
  h += '<section class="tr-card">';
  if (x) h += scopePicker(c, scope, "data-spscope", !!progress || fixing);
  h += problemHtml(c, spProblem);
  if (!x && !c.hasWordApi()) h += '<p class="tr-hint">' + c.esc(c.t("tl.notInWord")) + "</p>";
  if (progress) {
    h += '<button type="button" class="tr-go" id="ql-spstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>" +
      '<div class="sp-progress" role="status">' + spin(c, 14) + "<span>" + c.esc(tx("sp.running", { done: progress.done, total: progress.total })) + "</span>" +
      '<i style="width:' + Math.round((progress.done / Math.max(1, progress.total)) * 100) + '%"></i></div>';
  } else {
    h += '<button type="button" class="tr-go" id="ql-sprun"' + (fixing || (!x && !c.hasWordApi()) ? " disabled" : "") + ">" + c.icon("Sparkle", 18, "fill") + c.esc(tx(items ? "sp.again" : "sp.run")) + "</button>";
  }
  if (items && !progress && !items.length && !spProblem) h += '<div class="sp-clean">' + c.icon("CheckCircle", 18, "fill") + c.esc(tx("sp.none")) + "</div>";
  if (items && items.length) {
    let open = 0;
    let fixed = 0;
    for (let i = 0; i < items.length; i++) {
      if ((items[i] as Item).status === "open") open++;
      if ((items[i] as Item).status === "fixed") fixed++;
    }
    h += '<div class="sp-summary"><span>' + c.esc(tx("sp.found", { count: items.length })) +
      (!x && fixed ? "<i> · " + c.esc(c.t("sp.fixedCount", { count: fixed })) + "</i>" : "") + "</span>";
    if (open > 1) h += '<button type="button" class="btn primary sm" id="ql-spall"' + (fixing ? " disabled" : "") + ">" + (fixing ? spin(c, 14) : c.icon("Checks", 14, "bold")) + c.esc(tx("sp.fixAll", { count: open })) + "</button>";
    h += "</div>";
    if (x && undoCount) h += '<button type="button" class="tr-chip" id="ql-spundo"' + (fixing ? " disabled" : "") + ">" + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(X("undo")) + "</button>";
    h += '<ul class="sp-list">';
    for (let i = 0; i < items.length; i++) {
      const it = items[i] as Item;
      const cell = x ? cells[it.paragraph] : undefined;
      h += '<li class="sp-item ' + it.status + '"><button type="button" class="sp-words" data-spshow="' + it.id + '" title="' + c.esc(x ? X("sp.show") : c.t("sp.showHint")) + '">' +
        "<s>" + c.esc(it.find) + "</s>" + c.icon("ArrowRight", 12, "bold") + "<b>" + c.esc(it.replace) + "</b></button>" +
        '<div class="sp-meta"><span class="sp-kind ' + it.kind + '">' + c.esc(tx("sp.kind." + it.kind)) + "</span>" +
        (cell ? '<span style="' + CELL_STYLE + '">' + c.esc(cell.sheet + "!" + cell.address) + "</span>" : "") +
        (it.note ? "<span>" + c.esc(it.note) + "</span>" : "") +
        (!x && it.count > 1 ? "<span>· " + c.esc(c.t("sp.times", { count: it.count })) + "</span>" : "") + "</div>";
      if (it.status === "open") {
        h += '<div class="sp-acts"><button type="button" class="tr-chip" data-spfix="' + it.id + '"' + (fixing ? " disabled" : "") + ">" + c.icon("Check", 13, "bold") + c.esc(tx("sp.fix")) + "</button>" +
          '<button type="button" class="tr-chip" data-spskip="' + it.id + '"' + (fixing ? " disabled" : "") + ">" + c.icon("SkipForward", 13, "bold") + c.esc(tx("sp.skip")) + "</button></div>";
      } else {
        h += '<div class="sp-state">' + (it.status === "failed" ? c.icon("WarningCircle", 13, "fill") : c.icon("CheckCircle", 13, "fill")) + c.esc(tx("sp." + it.status)) + "</div>";
      }
      h += "</li>";
    }
    h += '</ul><p class="sp-hint">' + c.esc(x ? X("undoNote") : c.t("sp.hint")) + "</p>";
  }
  return h + "</section></div>";
}

function readWord(done: (err: boolean, list?: string[]) => void) {
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const out: string[] = [];
      for (let i = 0; i < ps.items.length; i++) out.push(String((ps.items[i] as Word.Paragraph).text || ""));
      return out;
    });
  }).then((list) => done(false, list), () => done(true));
}

function runSpell(c: Ctx) {
  if (progress) return;
  if (!c.signedIn()) {
    spProblem = { kind: "signIn" };
    return c.rerender();
  }
  spProblem = null;
  const x = isExcel(c);
  const X = xr(c);
  const go = (list: string[]) => {
    let any = false;
    for (let i = 0; i < list.length; i++) if (LETTER.test(list[i] as string)) any = true;
    if (!any) {
      spProblem = { kind: "error", text: x ? X("noText") : c.t("ai.emptyDoc") };
      return c.rerender();
    }
    texts = list;
    const batches: number[][] = [];
    let cur: number[] = [];
    let chars = 0;
    for (let i = 0; i < list.length; i++) {
      const s = list[i] as string;
      if (!LETTER.test(s)) continue;
      const n = Math.min(s.length, BATCH_CHARS);
      if (cur.length && (cur.length >= BATCH_ITEMS || chars + n > BATCH_CHARS)) {
        batches.push(cur);
        cur = [];
        chars = 0;
      }
      cur.push(i);
      chars += n;
    }
    if (cur.length) batches.push(cur);
    items = [];
    stopped = false;
    progress = { done: 0, total: batches.length };
    c.rerender();
    let next = 0;
    const step = (b: number) => {
      if (stopped || b >= batches.length) {
        progress = null;
        c.loadUnits();
        return c.rerender();
      }
      const batch = batches[b] as number[];
      const paragraphs: string[] = [];
      for (let i = 0; i < batch.length; i++) paragraphs.push((list[batch[i] as number] as string).slice(0, BATCH_CHARS));
      c.api<{ issues?: Array<{ paragraph: number; find: string; replace: string; kind: Kind; note: string; count: number }> }>("POST", "ai/spellcheck", { paragraphs }, (e, res) => {
        if (stopped) return;
        if (e || !res) {
          progress = null;
          spProblem = describe(c, e);
          return c.rerender();
        }
        const found = res.issues || [];
        for (let i = 0; i < found.length; i++) {
          const f = found[i] as (typeof found)[number];
          const at = batch[f.paragraph];
          if (at === undefined || !f.find) continue;
          (items as Item[]).push({ id: next++, paragraph: at, find: f.find, replace: f.replace, kind: f.kind, note: f.note || "", count: f.count || 1, status: "open" });
        }
        progress = { done: b + 1, total: batches.length };
        c.rerender();
        step(b + 1);
      });
    };
    step(0);
  };
  if (x) {
    readTextCells(scope).then((list) => {
      cells = list;
      now = list.map((cell) => cell.text);
      undo = {};
      undoCount = 0;
      go(now.slice());
    }, (err: Error) => {
      spProblem = { kind: "error", text: X(err && err.message === "too many cells" ? "err.tooMany" : "err.excel") };
      c.rerender();
    });
  } else {
    readWord((err, list) => {
      if (err || !list) {
        spProblem = { kind: "error", text: c.t("ai.err.word") };
        return c.rerender();
      }
      go(list);
    });
  }
}

/** Word's search treats ^ as a special character. */
const wordFind = (s: string) => s.replace(/\^/g, "^^");

/** The paragraph's index now: where it was, else the nearest paragraph with the same text. */
function locate(nowTexts: string[], index: number, was: string[]): number {
  const want = was[index];
  if (nowTexts[index] === want) return index;
  for (let d = 1; d < nowTexts.length; d++) {
    if (nowTexts[index - d] === want) return index - d;
    if (nowTexts[index + d] === want) return index + d;
  }
  return -1;
}

/** Fix the mistakes in Word (or only select the first one, to show it). */
function fixWord(c: Ctx, list: Item[], selectOnly?: boolean) {
  fixing = !selectOnly;
  if (fixing) c.rerender();
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const cur: string[] = [];
      for (let i = 0; i < ps.items.length; i++) cur.push(String((ps.items[i] as Word.Paragraph).text || ""));
      const found: Array<Word.RangeCollection | null> = [];
      for (let i = 0; i < list.length; i++) {
        const it = list[i] as Item;
        const at = locate(cur, it.paragraph, texts);
        const p = at >= 0 ? ps.items[at] : undefined;
        const what = selectOnly && it.status === "fixed" ? it.replace : it.find;
        const rs = p && what.length < 250 ? p.search(wordFind(what), { matchCase: true }) : null;
        if (rs) rs.load("items");
        found.push(rs);
      }
      return ctx.sync().then(() => {
        const ok: boolean[] = [];
        for (let i = 0; i < list.length; i++) {
          const rs = found[i];
          const n = rs ? rs.items.length : 0;
          ok.push(n > 0);
          if (!n || !rs) continue;
          if (selectOnly) (rs.items[0] as Word.Range).select();
          else for (let k = 0; k < n; k++) (rs.items[k] as Word.Range).insertText((list[i] as Item).replace, "Replace");
        }
        return ctx.sync().then(() => ok);
      });
    });
  }).then((ok) => {
    fixing = false;
    for (let i = 0; i < list.length; i++) {
      const it = list[i] as Item;
      if (!selectOnly) {
        it.status = ok[i] ? "fixed" : "failed";
        if (ok[i]) texts[it.paragraph] = (texts[it.paragraph] as string).split(it.find).join(it.replace);
      } else if (!ok[i] && it.status === "open") it.status = "failed";
    }
    c.rerender();
  }, () => {
    fixing = false;
    spProblem = { kind: "error", text: c.t("ai.err.word") };
    c.rerender();
  });
}

/** Fix the mistakes in Excel: all of one cell's fixes in one write (ExcelSpellView fix). */
function fixExcel(c: Ctx, list: Item[]) {
  fixing = true;
  c.rerender();
  const byCell: Record<number, Item[]> = {};
  const order: number[] = [];
  for (let i = 0; i < list.length; i++) {
    const it = list[i] as Item;
    if (!byCell[it.paragraph]) {
      byCell[it.paragraph] = [];
      order.push(it.paragraph);
    }
    (byCell[it.paragraph] as Item[]).push(it);
  }
  const writes = order.map((cell) => {
    const before = now[cell] as string;
    let after = before;
    const fixes = byCell[cell] as Item[];
    for (let i = 0; i < fixes.length; i++) after = after.split((fixes[i] as Item).find).join((fixes[i] as Item).replace);
    return { cell, fixes, before, after };
  });
  writeTextCells(writes.map((w) => {
    const base = cells[w.cell] as TextCell;
    return { sheet: base.sheet, address: base.address, text: w.before, next: w.after };
  })).then((ok) => {
    fixing = false;
    for (let k = 0; k < writes.length; k++) {
      const w = writes[k] as (typeof writes)[number];
      if (ok[k]) {
        if (!(w.cell in undo)) {
          undo[w.cell] = w.before;
          undoCount++;
        }
        now[w.cell] = w.after;
      }
      for (let i = 0; i < w.fixes.length; i++) (w.fixes[i] as Item).status = ok[k] ? "fixed" : "failed";
    }
    c.rerender();
  }, () => {
    fixing = false;
    spProblem = { kind: "error", text: xr(c)("err.excel") };
    c.rerender();
  });
}

function restoreExcel(c: Ctx) {
  fixing = true;
  c.rerender();
  const list: Array<TextCell & { next: string }> = [];
  const keys: number[] = [];
  for (const k in undo) {
    const cell = Number(k);
    const base = cells[cell] as TextCell;
    keys.push(cell);
    list.push({ sheet: base.sheet, address: base.address, text: now[cell] as string, next: undo[cell] as string });
  }
  writeTextCells(list).then(() => {
    for (let i = 0; i < keys.length; i++) now[keys[i] as number] = undo[keys[i] as number] as string;
    undo = {};
    undoCount = 0;
    fixing = false;
    for (let i = 0; i < (items || []).length; i++) if (((items as Item[])[i] as Item).status === "fixed") ((items as Item[])[i] as Item).status = "open";
    c.rerender();
  }, () => {
    fixing = false;
    spProblem = { kind: "error", text: xr(c)("err.excel") };
    c.rerender();
  });
}

function byId(id: string): Item | undefined {
  if (!items) return undefined;
  for (let i = 0; i < items.length; i++) if (String((items[i] as Item).id) === id) return items[i];
  return undefined;
}

function bindSpellPart(c: Ctx) {
  const x = isExcel(c);
  c.onEach("data-spscope", (v) => {
    scope = v as CellScope;
    c.rerender();
  });
  c.on("ql-sprun", "click", () => runSpell(c));
  c.on("ql-spstop", "click", () => {
    stopped = true;
    progress = null;
    c.rerender();
  });
  const fix = (list: Item[]) => {
    if (!list.length || fixing) return;
    spProblem = null;
    if (x) fixExcel(c, list);
    else fixWord(c, list);
  };
  c.onEach("data-spfix", (id) => {
    const it = byId(id);
    if (it) fix([it]);
  });
  c.onEach("data-spskip", (id) => {
    const it = byId(id);
    if (it) {
      it.status = "skipped";
      c.rerender();
    }
  });
  c.onEach("data-spshow", (id) => {
    const it = byId(id);
    if (!it) return;
    if (x) {
      const cell = cells[it.paragraph];
      if (cell) selectCell(cell.sheet, cell.address).then(undefined, () => undefined);
    } else fixWord(c, [it], true);
  });
  c.on("ql-spall", "click", () => {
    const open: Item[] = [];
    for (let i = 0; i < (items || []).length; i++) if (((items as Item[])[i] as Item).status === "open") open.push((items as Item[])[i] as Item);
    fix(open);
  });
  c.on("ql-spundo", "click", () => restoreExcel(c));
}

// ── comparing two versions (Word) ────────────────────────────────────────────
type Side = { kind: "current" } | { kind: "file"; file: Attachment } | { kind: "none" };
let sideA: Side = { kind: "current" };
let sideB: Side = { kind: "none" };
let loading: "a" | "b" | null = null;
let changes: Change[] | null = null;
let summary = "";
let cmBusy = false;
let cmStopped = false;
let cmProblem: Problem = null;
let aiProblem: Problem = null;
/** The open document as compared: paragraph i of the comparison is Word paragraph at[i]. */
let current: { texts: string[]; at: number[] } | null = null;

function sideBox(c: Ctx, side: "a" | "b", value: Side): string {
  let h = '<div class="cm-side"><span class="tc-label">' + c.esc(c.t(side === "a" ? "cmp.a" : "cmp.b")) + "</span>";
  if (value.kind === "current") {
    h += '<div class="cm-chosen">' + c.icon("FileText", 16, true) + "<span>" + c.esc(c.t("cmp.current")) + "</span>" +
      '<button type="button" class="tr-chip" data-cmpick="' + side + '">' + c.esc(c.t("cmp.useFile")) + "</button></div>";
  } else if (value.kind === "file") {
    h += '<div class="cm-chosen">' + c.icon("Paperclip", 16, true) + '<span title="' + c.esc(value.file.name) + '">' + c.esc(value.file.name) + "</span>" +
      '<button type="button" aria-label="' + c.esc(c.t("scan.remove")) + '" class="cm-x" data-cmclear="' + side + '">' + c.icon("X", 12, "bold") + "</button></div>";
  } else {
    h += '<button type="button" class="cm-pick" data-cmpick="' + side + '">' + (loading === side ? spin(c, 16) : c.icon("Paperclip", 16, "bold")) + c.esc(c.t("cmp.pick")) + "</button>";
  }
  return h + '<input type="file" id="ql-cmfile-' + side + '" accept="' + ACCEPT + '" style="display:none"></div>';
}

function compareView(c: Ctx): string {
  if (!c.hasWordApi() && sideA.kind === "current") sideA = { kind: "none" };
  let h = '<div class="tr">' + head(c, c.icon("GitDiff", 26, true), c.icon("ArrowsLeftRight", 15, true), c.t("cmp.eyebrow"), c.t("cmp.title"), c.t("cmp.titleEm"), c.t("cmp.sub"));
  const canRun = sideA.kind !== "none" && sideB.kind !== "none" && !cmBusy && !loading;
  h += '<section class="tr-card">' + sideBox(c, "a", sideA) + sideBox(c, "b", sideB) + problemHtml(c, cmProblem);
  if (cmBusy) h += '<button type="button" class="tr-go" id="ql-cmstop">' + c.icon("Stop", 18, "fill") + c.esc(c.t("tpl.stop")) + "</button>";
  else h += '<button type="button" class="tr-go" id="ql-cmrun"' + (canRun ? "" : " disabled") + ">" + c.icon("Sparkle", 18, "fill") + c.esc(c.t("cmp.run")) + "</button>";
  h += "</section>";

  if (summary || cmBusy || aiProblem) {
    h += '<section class="tr-card"><span class="tc-label">' + c.icon("Sparkle", 12, "fill") + " " + c.esc(c.t("cmp.ai")) + "</span>" + problemHtml(c, aiProblem) +
      (summary ? '<div class="cm-summary">' + mdView(summary) + "</div>" : cmBusy ? '<div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div>' : "") + "</section>";
  }
  if (changes) {
    let added = 0;
    let removed = 0;
    let changed = 0;
    for (let i = 0; i < changes.length; i++) {
      const t = (changes[i] as Change).type;
      if (t === "added") added++;
      else if (t === "removed") removed++;
      else changed++;
    }
    h += '<section class="tr-card"><div class="cm-counts"><span class="tc-label">' + c.esc(c.t("cmp.exact")) + "</span>" +
      (changes.length ? '<span><i class="add">+' + added + '</i><i class="del">−' + removed + '</i><i class="chg">~' + changed + "</i></span>" : "") + "</div>";
    if (changes.length) {
      h += '<ol class="cm-list">';
      for (let i = 0; i < changes.length; i++) {
        const ch = changes[i] as Change;
        h += '<li class="cm-item ' + ch.type + (current && ch.type !== "added" ? " link" : "") + '" data-cmshow="' + i + '"><span class="cm-tag">' + c.esc(c.t("cmp." + ch.type)) + "</span><p>";
        if (ch.type === "changed") {
          for (let k = 0; k < ch.pieces.length; k++) {
            const p = ch.pieces[k] as (typeof ch.pieces)[number];
            h += p.type === "same" ? "<span>" + c.esc(p.text) + "</span>" : p.type === "removed" ? "<del>" + c.esc(p.text) + "</del>" : "<ins>" + c.esc(p.text) + "</ins>";
          }
        } else h += c.esc(ch.type === "added" ? ch.b : ch.a);
        h += "</p></li>";
      }
      h += "</ol>";
    } else h += '<p class="cm-same">' + c.esc(c.t("cmp.same")) + "</p>";
    if (current && changes.length) h += '<p class="sp-hint">' + c.esc(c.t("cmp.hint")) + "</p>";
    h += "</section>";
  }
  return h + "</div>";
}

function runCompare(c: Ctx) {
  if (sideA.kind === "none" || sideB.kind !== "file") return;
  const bAtt = sideB.file;
  cmProblem = null;
  aiProblem = null;
  changes = null;
  summary = "";
  current = null;
  const withA = (aAtt: Attachment, aParas: string[] | null) => {
    const bParas = bAtt.kind === "text" ? paragraphsOf(bAtt.text) : null;
    if (aParas && bParas) changes = compareTexts(aParas, bParas);
    if (!c.signedIn()) {
      aiProblem = { kind: "signIn" };
      return c.rerender();
    }
    cmBusy = true;
    cmStopped = false;
    c.rerender();
    c.stream("ai/compare/stream", { a: aAtt, b: bAtt, lang: c.lang() }, (text) => {
      if (cmStopped) return;
      summary = text;
      c.rerenderKeep();
    }, (err: ApiErr | null, data?: Record<string, unknown>, text?: string) => {
      cmBusy = false;
      if (cmStopped) return c.rerender();
      if (err) aiProblem = describe(c, err);
      else {
        summary = data && typeof data.text === "string" ? data.text : text || summary;
        logActivity(c, "compare", aAtt.name + " ↔ " + bAtt.name, "", summary);
        c.loadUnits();
      }
      c.rerender();
    });
  };
  if (sideA.kind === "file") {
    const f = sideA.file;
    return withA(f, f.kind === "text" ? paragraphsOf(f.text) : null);
  }
  readWord((err, list) => {
    if (err || !list) {
      cmProblem = { kind: "error", text: c.t("ai.err.word") };
      return c.rerender();
    }
    const at: number[] = [];
    const paras: string[] = [];
    for (let i = 0; i < list.length; i++) {
      const norm = (list[i] as string).replace(/\s+/g, " ").replace(/^\s+|\s+$/g, "");
      if (norm) {
        at.push(i);
        paras.push(norm);
      }
    }
    if (!paras.length) {
      cmProblem = { kind: "error", text: c.t("ai.emptyDoc") };
      return c.rerender();
    }
    current = { texts: list, at };
    withA({ kind: "text", name: c.t("cmp.current"), text: paras.join("\n").slice(0, MAX_TEXT) }, paras);
  });
}

/** Select a changed paragraph in Word (CompareView show). */
function showChange(c: Ctx, ch: Change) {
  const cur = current;
  if (!cur || ch.type === "added") return;
  const para = cur.at[ch.aIndex];
  if (para === undefined) return;
  const raw = (cur.texts[para] || "").replace(/^\s+|\s+$/g, "").slice(0, 60);
  if (!raw) return;
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const list: string[] = [];
      for (let i = 0; i < ps.items.length; i++) list.push((ps.items[i] as Word.Paragraph).text || "");
      const at = locate(list, para, cur.texts);
      const p = at >= 0 ? ps.items[at] : undefined;
      if (!p) return;
      const found = p.search(wordFind(raw), { matchCase: true });
      found.load("items");
      return ctx.sync().then(() => {
        if (found.items[0]) {
          (found.items[0] as Word.Range).select();
          return ctx.sync();
        }
        return undefined;
      });
    });
  }).then(undefined, () => undefined);
  void c;
}

function bindComparePart(c: Ctx) {
  c.onEach("data-cmpick", (side) => {
    const input = document.getElementById("ql-cmfile-" + side) as HTMLInputElement | null;
    if (input) input.click();
  });
  c.onEach("data-cmclear", (side) => {
    if (side === "a") sideA = c.hasWordApi() ? { kind: "current" } : { kind: "none" };
    else sideB = { kind: "none" };
    c.rerender();
  });
  const sides: Array<"a" | "b"> = ["a", "b"];
  for (let i = 0; i < sides.length; i++) {
    const side = sides[i] as "a" | "b";
    const input = document.getElementById("ql-cmfile-" + side) as HTMLInputElement | null;
    if (!input) continue;
    input.onchange = () => {
      const f = input.files && input.files[0];
      if (!f) return;
      cmProblem = null;
      loading = side;
      c.rerender();
      readFile(f, (err, att) => {
        loading = null;
        if (err || !att) cmProblem = { kind: "error", text: c.t("chat.file." + (err || "unreadable"), { name: f.name }) };
        else if (side === "a") sideA = { kind: "file", file: att };
        else sideB = { kind: "file", file: att };
        c.rerender();
      });
    };
  }
  c.on("ql-cmrun", "click", () => runCompare(c));
  c.on("ql-cmstop", "click", () => {
    cmStopped = true;
    cmBusy = false;
    c.rerender();
  });
  c.onEach("data-cmshow", (i) => {
    const ch = changes && changes[Number(i)];
    if (ch) showChange(c, ch);
  });
}

// ── comparing sheets (Excel) ─────────────────────────────────────────────────
type Other = { kind: "sheet"; name: string } | { kind: "file"; name: string; grid: string[][] };
let sheets: string[] | null = null;
let xa = "";
let xb: Other | null = null;
let diffs: CellDiff[] | null = null;
let grids: { a: string[][]; b: string[][]; bName: string } | null = null;
let xBusy = false;
let xError = "";
let marked = false;
let xSummary = "";
let xAiBusy = false;
let xAiStopped = false;
let xAiProblem: Problem = null;

function loadSheets(c: Ctx) {
  sheets = [];
  listSheets().then((r) => {
    sheets = r.names;
    xa = r.active;
    for (let i = 0; i < r.names.length; i++) if (r.names[i] !== r.active && !xb) xb = { kind: "sheet", name: r.names[i] as string };
    c.rerenderKeep();
  }, () => {
    xError = xr(c)("err.excel");
    c.rerenderKeep();
  });
}

function xCompareView(c: Ctx): string {
  const X = xr(c);
  if (sheets === null) loadSheets(c);
  const list = sheets || [];
  const select = "width:100%;height:38px;padding:0 10px;border:1px solid #e6e8ec;border-radius:12px;background:#fff;font:inherit";
  let h = '<div class="tr">' + head(c, c.icon("GitDiff", 26, true), c.icon("ArrowsLeftRight", 15, true), "Excel", X("cm.title"), X("cm.titleEm"), X("cm.sub"));
  h += '<section class="tr-card"><span class="tc-label">' + c.esc(X("cm.a")) + '</span><select id="ql-cma" style="' + select + '">';
  for (let i = 0; i < list.length; i++) h += '<option value="' + c.esc(list[i] as string) + '"' + (list[i] === xa ? " selected" : "") + ">" + c.esc(list[i] as string) + "</option>";
  h += '</select><span class="tc-label">' + c.esc(X("cm.b")) + '</span><select id="ql-cmb" style="' + select + '">';
  if (!xb) h += '<option value=""></option>';
  for (let i = 0; i < list.length; i++) h += '<option value="s:' + c.esc(list[i] as string) + '"' + (xb && xb.kind === "sheet" && xb.name === list[i] ? " selected" : "") + ">" + c.esc(list[i] as string) + "</option>";
  if (xb && xb.kind === "file") h += '<option value="file" selected>' + c.esc(xb.name) + "</option>";
  h += '<option value="pick">' + c.esc(X("cm.file")) + "</option></select>" +
    '<input type="file" id="ql-cmxfile" accept=".xlsx,.csv,.txt,.tsv" style="display:none">';
  if (xError) h += notice(c, false, xError);
  const off = !xa || !xb || xBusy || (xb.kind === "sheet" && xb.name === xa);
  h += '<button type="button" class="tr-go" id="ql-cmxrun"' + (off ? " disabled" : "") + ">" + (xBusy ? spin(c, 18) : c.icon("Sparkle", 18, "fill")) + c.esc(X("cm.run")) + "</button></section>";

  if (diffs) {
    h += '<section class="tr-card">';
    if (diffs.length) {
      h += '<div class="sp-summary"><span>' + c.esc(X("cm.counts", { count: diffs.length })) + '</span><button type="button" class="btn sm" id="ql-cmmark"' + (marked ? " disabled" : "") + ">" +
        c.icon("PaintBucket", 14, "bold") + c.esc(X("cm.mark")) + "</button></div>";
      if (marked) h += notice(c, true, X("cm.marked"));
      h += '<ol class="cm-list">';
      for (let i = 0; i < Math.min(diffs.length, LIST_MAX); i++) {
        const d = diffs[i] as CellDiff;
        h += '<li class="cm-item changed link" data-cmcell="' + c.esc(d.address) + '"><span class="cm-tag" style="' + CELL_STYLE + '">' + c.esc(d.address) + "</span>" +
          "<p><del>" + c.esc(d.a || X("cm.empty")) + "</del> → <ins>" + c.esc(d.b || X("cm.empty")) + "</ins></p></li>";
      }
      h += "</ol>";
      if (diffs.length > LIST_MAX) h += '<p class="sp-hint">' + c.esc(X("cm.more", { count: diffs.length - LIST_MAX })) + "</p>";
    } else h += '<div class="sp-clean">' + c.icon("CheckCircle", 18, "fill") + c.esc(X("cm.same")) + "</div>";
    h += "</section>";
  }
  if (diffs && diffs.length) {
    h += '<section class="tr-card"><span class="tc-label">' + c.icon("Sparkle", 12, "fill") + " " + c.esc(X("cm.ai")) + "</span>" + problemHtml(c, xAiProblem) +
      (xSummary ? '<div class="cm-summary">' + mdView(xSummary) + "</div>" : "");
    if (xAiBusy) h += '<button type="button" class="tr-chip" id="ql-cmxstop">' + c.icon("Stop", 13, "fill") + c.esc(c.t("tpl.stop")) + "</button>";
    else if (!xSummary) h += '<button type="button" class="btn primary sm" id="ql-cmxai">' + c.icon("Sparkle", 14, "fill") + c.esc(X("cm.aiRun")) + "</button>";
    h += "</section>";
  }
  return h + "</div>";
}

function bindXCompare(c: Ctx) {
  const X = xr(c);
  const a = document.getElementById("ql-cma") as HTMLSelectElement | null;
  if (a) a.onchange = () => {
    xa = a.value;
    c.rerender();
  };
  const b = document.getElementById("ql-cmb") as HTMLSelectElement | null;
  const file = document.getElementById("ql-cmxfile") as HTMLInputElement | null;
  if (b) b.onchange = () => {
    const v = b.value;
    if (v === "pick") {
      if (file) file.click();
      c.rerender(); // the select shows the current choice again
    } else if (v.indexOf("s:") === 0) {
      xb = { kind: "sheet", name: v.slice(2) };
      c.rerender();
    }
  };
  if (file) file.onchange = () => {
    const f = file.files && file.files[0];
    if (!f) return;
    xError = "";
    const reader = new FileReader();
    const isX = /\.xlsx$/i.test(f.name);
    reader.onload = () => {
      try {
        let grid: string[][];
        if (isX) {
          const raw = unzip(new Uint8Array(reader.result as ArrayBuffer), xlsxPartWanted);
          const parts: Record<string, string> = {};
          for (const k in raw) parts[k] = utf8(raw[k] as Uint8Array);
          grid = xlsxRowsOf(parts);
        } else grid = delimitedRows(String(reader.result || ""));
        xb = { kind: "file", name: f.name, grid };
      } catch (e) {
        xError = X("cm.err.file", { name: f.name });
      }
      c.rerender();
    };
    reader.onerror = () => {
      xError = X("cm.err.file", { name: f.name });
      c.rerender();
    };
    if (isX) reader.readAsArrayBuffer(f);
    else reader.readAsText(f);
  };
  c.on("ql-cmxrun", "click", () => {
    if (!xa || !xb) return;
    const other = xb;
    xBusy = true;
    xError = "";
    diffs = null;
    marked = false;
    xSummary = "";
    xAiProblem = null;
    c.rerender();
    const fail = (err: Error) => {
      xBusy = false;
      xError = X(err && err.message === "too many cells" ? "err.tooMany" : "err.excel");
      c.rerender();
    };
    readSheetGrid(xa).then((ga) => {
      const done = (gb: string[][]) => {
        grids = { a: ga, b: gb, bName: other.name };
        diffs = diffGrids(ga, gb);
        xBusy = false;
        c.rerender();
      };
      if (other.kind === "sheet") readSheetGrid(other.name).then(done, fail);
      else done(other.grid);
    }, fail);
  });
  c.on("ql-cmmark", "click", () => {
    if (!diffs || !diffs.length) return;
    markCells(xa, diffs.map((d) => d.address)).then(() => {
      marked = true;
      c.rerender();
    }, () => {
      xError = X("err.excel");
      c.rerender();
    });
  });
  c.onEach("data-cmcell", (addr) => {
    selectCell(xa, addr).then(undefined, () => undefined);
  });
  c.on("ql-cmxai", "click", () => {
    if (!grids) return;
    if (!c.signedIn()) {
      xAiProblem = { kind: "signIn" };
      return c.rerender();
    }
    xAiProblem = null;
    xAiBusy = true;
    xAiStopped = false;
    c.rerender();
    const g = grids;
    c.stream("ai/compare/stream", {
      a: { kind: "text", name: xa, text: gridText(g.a) || X("cm.empty") },
      b: { kind: "text", name: g.bName, text: gridText(g.b) || X("cm.empty") },
      lang: c.lang(),
    }, (text) => {
      if (xAiStopped) return;
      xSummary = text;
      c.rerenderKeep();
    }, (err, data, text) => {
      xAiBusy = false;
      if (xAiStopped) return c.rerender();
      if (err) xAiProblem = describe(c, err);
      else {
        xSummary = data && typeof data.text === "string" ? data.text : text || xSummary;
        c.loadUnits();
      }
      c.rerender();
    });
  });
  c.on("ql-cmxstop", "click", () => {
    xAiStopped = true;
    xAiBusy = false;
    c.rerender();
  });
}

// ── Cyrillic ↔ Latin for cells (Excel) ───────────────────────────────────────
let tlScope: CellScope = "selection";
let tlTo: Script = "old";
let tlBusy = false;
let tlNote: { ok: boolean; text: string } | null = null;
let tlUndo: Array<TextCell & { next: string }> | null = null;

/** A cell's text in another script, word by word (ExcelTranslitView toScript). */
const toScript = (text: string, to: Script) => text.replace(WORD, (w) => convert(w, detectScript(w), to));

function xTranslitView(c: Ctx): string {
  const X = xr(c);
  let h = '<div class="tr">' + head(c, c.icon("TextAa", 26, true), c.icon("Translate", 15, true), "Excel", X("tl.title"), X("tl.titleEm"), X("tl.sub"));
  h += '<section class="tr-card">' + scopePicker(c, tlScope, "data-tlxscope", tlBusy) +
    '<span class="tc-label">' + c.esc(X("tl.to")) + '</span><div role="radiogroup" class="ql-wrap6">';
  const list: Script[] = ["old", "new", "cyr"];
  for (let i = 0; i < list.length; i++) {
    const s = list[i] as Script;
    h += '<button type="button" role="radio" aria-checked="' + (tlTo === s) + '"' + (tlBusy ? " disabled" : "") + ' class="' + (tlTo === s ? "btn primary sm" : "tr-chip") + '" data-tlxto="' + s + '">' + c.esc(X("tl." + s)) + "</button>";
  }
  h += '</div><button type="button" class="tr-go" id="ql-tlxrun"' + (tlBusy ? " disabled" : "") + ">" + (tlBusy ? spin(c, 18) : c.icon("TextAa", 18, "bold")) + c.esc(X("tl.run")) + "</button>";
  if (tlNote) h += notice(c, tlNote.ok, tlNote.text);
  if (tlUndo && tlUndo.length) h += '<button type="button" class="tr-chip" id="ql-tlxundo"' + (tlBusy ? " disabled" : "") + ">" + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(X("undo")) + "</button>";
  return h + '<p class="sp-hint">' + c.esc(X("undoNote")) + "</p></section></div>";
}

function bindXTranslit(c: Ctx) {
  const X = xr(c);
  c.onEach("data-tlxscope", (v) => {
    tlScope = v as CellScope;
    c.rerender();
  });
  c.onEach("data-tlxto", (v) => {
    tlTo = v as Script;
    c.rerender();
  });
  const fail = (err: Error) => {
    tlBusy = false;
    tlNote = { ok: false, text: X(err && err.message === "too many cells" ? "err.tooMany" : "err.excel") };
    c.rerender();
  };
  c.on("ql-tlxrun", "click", () => {
    tlBusy = true;
    tlNote = null;
    c.rerender();
    readTextCells(tlScope).then((list) => {
      const changes: Array<TextCell & { next: string }> = [];
      for (let i = 0; i < list.length; i++) {
        const cell = list[i] as TextCell;
        const next = toScript(cell.text, tlTo);
        if (next !== cell.text) changes.push({ sheet: cell.sheet, address: cell.address, text: cell.text, next });
      }
      if (!changes.length) {
        tlBusy = false;
        tlNote = { ok: false, text: X(list.length ? "tl.nothing" : "noText") };
        return c.rerender();
      }
      writeTextCells(changes).then((ok) => {
        const done: Array<TextCell & { next: string }> = [];
        for (let i = 0; i < changes.length; i++) {
          const ch = changes[i] as TextCell & { next: string };
          if (ok[i]) done.push({ sheet: ch.sheet, address: ch.address, text: ch.next, next: ch.text });
        }
        tlUndo = done;
        tlBusy = false;
        tlNote = { ok: true, text: X("tl.done", { count: done.length }) };
        logActivity(c, "translit", X("tl." + tlTo), "", X("tl.done", { count: done.length }));
        c.rerender();
      }, fail);
    }, fail);
  });
  c.on("ql-tlxundo", "click", () => {
    if (!tlUndo) return;
    tlBusy = true;
    c.rerender();
    writeTextCells(tlUndo).then(() => {
      tlUndo = null;
      tlBusy = false;
      tlNote = { ok: true, text: X("undone") };
      c.rerender();
    }, fail);
  });
}

export function bindReview(c: Ctx) {
  c.onEach("data-rvmode", (m) => {
    mode = m as Mode;
    c.rerender();
  });
  bindProblem(c);
  if (mode === "compare") {
    if (isExcel(c)) bindXCompare(c);
    else bindComparePart(c);
  } else if (mode === "translit" && isExcel(c)) bindXTranslit(c);
  else bindSpellPart(c);
}

/** Signed out: forget what was found. */
export function resetReview() {
  items = null;
  progress = null;
  stopped = true;
  spProblem = null;
  changes = null;
  summary = "";
  cmProblem = null;
  aiProblem = null;
  diffs = null;
  grids = null;
  xSummary = "";
}
