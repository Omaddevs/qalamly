// Spelling check in the lite pane, like the main app's (src/modules/spelling, excelReview): in Word
// the whole document paragraph by paragraph, in Excel the selected text cells. Each mistake is fixed
// or skipped with one click, or all at once. Word and Excel's own API, version 1.1 (Office 2016+).

import type { Ctx } from "./kit";

type Kind = "spelling" | "grammar" | "punctuation";
type St = "open" | "fixed" | "skipped" | "failed";
interface Item { id: number; paragraph: number; find: string; replace: string; kind: Kind; note: string; count: number; status: St; old?: string; seq?: number }

/** The server's limits for one request (backend/src/ai/routes.ts LIMITS). */
const BATCH_ITEMS = 200;
const BATCH_CHARS = 8000;
const LETTER = /[A-Za-zÀ-ɏЀ-ӿ]/;

let items: Item[] | null = null;
let progress: { done: number; total: number } | null = null;
let stopped = false;
/** Word: the paragraphs as read. Excel: each checked cell's text. */
let texts: string[] = [];
/** Excel: where the cells are. */
let sheet = "";
let cellAt: Array<{ r: number; c: number; name: string }> = [];
let rangeAddr = "";
let fixing = false;
/** Order of the fixes, so undo puts each cell back to its first value. */
let seq = 0;
let error = "";

const isExcel = (c: Ctx) => c.app() === "excel";

export function spellView(c: Ctx): string {
  const x = isExcel(c);
  let h = x ? c.hero("SealCheck", "rv.spell", "xspTitle", "xspTitleEm", "xspSub") : c.hero("SealCheck", "sp.eyebrow", "sp.title", "sp.titleEm", "sp.sub");
  if (!c.signedIn()) return h + c.needLogin();
  h += '<div class="ql-card">';
  if (x ? !c.hasExcelApi() : !c.hasWordApi()) return h + '<p class="ql-status err">' + c.esc(c.t("needApi")) + "</p></div>";
  if (progress) {
    h += '<button class="ql-btn wide" id="ql-sstop" type="button">' + c.icon("Stop", 18) + c.esc(c.t("tpl.stop")) + "</button>" +
      '<p class="ql-status">' + c.esc(c.t("sp.running", { done: progress.done, total: progress.total })) + "</p>" +
      '<div class="ql-bar"><i style="width:' + Math.round((progress.done / Math.max(1, progress.total)) * 100) + '%"></i></div>';
  } else {
    h += '<button class="ql-btn wide" id="ql-srun" type="button">' + c.icon("Sparkle", 18) + c.esc(c.t(items ? "sp.again" : x ? "xspRun" : "sp.run")) + "</button>";
  }
  h += '<div class="ql-status' + (error ? " err" : "") + '" id="ql-st">' + c.esc(error) + "</div>";
  if (items && !progress && !items.length && !error) h += '<p class="ql-status ok">' + c.icon("CheckCircle", 15) + " " + c.esc(c.t(x ? "xspNone" : "sp.none")) + "</p>";
  if (items && items.length) {
    let open = 0;
    let fixed = 0;
    for (let i = 0; i < items.length; i++) {
      if ((items[i] as Item).status === "open") open++;
      if ((items[i] as Item).status === "fixed") fixed++;
    }
    h += '<div class="ql-sum"><b>' + c.esc(c.t("sp.found", { count: items.length })) + "</b>" +
      (fixed ? " · " + c.esc(c.t("sp.fixedCount", { count: fixed })) : "") + "</div>";
    if (open > 1) h += '<button class="ql-btn sec" id="ql-sall" type="button"' + (fixing || progress ? " disabled" : "") + ">" + c.icon("Checks", 13) + c.esc(c.t("sp.fixAll", { count: open })) + "</button>";
    if (x && fixed) h += '<button class="ql-btn sec" id="ql-sundo" type="button">' + c.icon("ArrowsClockwise", 13) + c.esc(c.t("xUndo")) + "</button>";
    h += '<ul class="ql-issues">';
    for (let i = 0; i < items.length; i++) {
      const it = items[i] as Item;
      h += '<li class="ql-issue ' + it.status + '"><div class="ql-issue-top" data-sshow="' + it.id + '">' +
        '<span class="ql-kind ' + it.kind + '">' + c.esc(c.t("sp.kind." + it.kind)) + "</span>" +
        (x ? '<span class="ql-small">' + c.esc((cellAt[it.paragraph] || { name: "" }).name) + "</span>" : it.count > 1 ? '<span class="ql-small">' + c.esc(c.t("sp.times", { count: it.count })) + "</span>" : "") +
        '</div><div class="ql-fix"><s>' + c.esc(it.find) + "</s> " + c.icon("ArrowRight", 12) + " <b>" + c.esc(it.replace || "—") + "</b></div>" +
        (it.note ? '<p class="ql-small" style="margin:4px 0 0">' + c.esc(it.note) + "</p>" : "");
      if (it.status === "open") {
        h += '<button class="ql-btn sec" type="button" data-sfix="' + it.id + '"' + (fixing ? " disabled" : "") + ">" + c.icon("Check", 13) + c.esc(c.t("sp.fix")) + "</button>" +
          '<button class="ql-btn sec" type="button" data-sskip="' + it.id + '">' + c.icon("SkipForward", 13) + c.esc(c.t("sp.skip")) + "</button>";
      } else {
        h += '<p class="ql-small ql-st-' + it.status + '">' + c.esc(c.t(it.status === "fixed" ? "sp.fixed" : it.status === "skipped" ? "sp.skipped" : "sp.failed")) + "</p>";
      }
      h += "</li>";
    }
    h += "</ul><p class=\"ql-small\">" + c.esc(c.t(x ? "xUndoNote" : "sp.hint")) + "</p>";
  }
  return h + "</div>";
}

// ── reading ───────────────────────────────────────────────────────────────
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

function colName(n: number): string {
  let s = "";
  n++;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
function colIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
  return n - 1;
}

/** "Sheet 1"!B2:D9 → the sheet name and B2:D9. */
function splitAddress(address: string): { sheet: string; range: string } {
  const at = address.lastIndexOf("!");
  let s = at > 0 ? address.slice(0, at) : "";
  if (s.charAt(0) === "'") s = s.slice(1, -1).replace(/''/g, "'");
  return { sheet: s, range: at > 0 ? address.slice(at + 1) : address };
}

function readExcel(done: (err: boolean, list?: string[]) => void) {
  Excel.run((ctx) => {
    const r = ctx.workbook.getSelectedRange();
    r.load("values,formulas,address,rowCount,columnCount");
    return ctx.sync().then(() => {
      const a = splitAddress(r.address);
      sheet = a.sheet;
      rangeAddr = a.range;
      const start = /^\$?([A-Z]+)\$?(\d+)/.exec(a.range) || ["", "A", "1"];
      const c0 = colIndex(start[1] as string);
      const r0 = Number(start[2]);
      cellAt = [];
      const list: string[] = [];
      for (let i = 0; i < r.values.length; i++) {
        const row = r.values[i] as unknown[];
        for (let j = 0; j < row.length; j++) {
          const v = row[j];
          const f = String(((r.formulas[i] || []) as unknown[])[j] || "");
          if (typeof v === "string" && LETTER.test(v) && f.charAt(0) !== "=") {
            cellAt.push({ r: i, c: j, name: colName(c0 + j) + (r0 + i) });
            list.push(v);
          }
        }
      }
      return list;
    });
  }).then((list) => done(false, list), () => done(true));
}

// ── checking ──────────────────────────────────────────────────────────────
function run(c: Ctx) {
  if (progress || c.isBusy()) return;
  error = "";
  const x = isExcel(c);
  (x ? readExcel : readWord)((err, list) => {
    if (err || !list) {
      error = c.t(x ? "xErr" : "ai.err.word");
      return c.rerender();
    }
    let any = false;
    for (let i = 0; i < list.length; i++) if (LETTER.test(list[i] as string)) any = true;
    if (!any) {
      error = c.t(x ? "xNoText" : "ai.emptyDoc");
      return c.rerender();
    }
    if (x && list.length > 2000) {
      error = c.t("xTooMany");
      return c.rerender();
    }
    texts = list;
    // Batches of paragraphs with letters: at most 200 and 8000 characters each.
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
          error = e ? c.errorText(e) : c.t("errGeneric");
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
  });
}

// ── fixing ────────────────────────────────────────────────────────────────
/** Word's search treats ^ as a special character. */
const wordFind = (s: string) => s.replace(/\^/g, "^^");

/** The paragraph's index now: where it was, else the nearest paragraph with the same text. */
function locate(now: string[], index: number): number {
  const want = texts[index];
  if (now[index] === want) return index;
  for (let d = 1; d < now.length; d++) {
    if (now[index - d] === want) return index - d;
    if (now[index + d] === want) return index + d;
  }
  return -1;
}

function fixWord(c: Ctx, list: Item[], selectOnly?: boolean) {
  fixing = !selectOnly;
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const now: string[] = [];
      for (let i = 0; i < ps.items.length; i++) now.push(String((ps.items[i] as Word.Paragraph).text || ""));
      const found: Array<Word.RangeCollection | null> = [];
      for (let i = 0; i < list.length; i++) {
        const it = list[i] as Item;
        const at = locate(now, it.paragraph);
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
          if (selectOnly) {
            (rs.items[0] as Word.Range).select();
          } else {
            for (let k = 0; k < n; k++) (rs.items[k] as Word.Range).insertText((list[i] as Item).replace, "Replace");
          }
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
        // Later fixes in the same paragraph look for the paragraph as it is now.
        if (ok[i]) texts[it.paragraph] = (texts[it.paragraph] as string).split(it.find).join(it.replace);
      } else if (!ok[i] && it.status === "open") it.status = "failed";
    }
    c.rerender();
  }, () => {
    fixing = false;
    error = c.t("ai.err.word");
    c.rerender();
  });
}

function cellRange(ctx: Excel.RequestContext): Excel.Range {
  const ws = sheet ? ctx.workbook.worksheets.getItem(sheet) : ctx.workbook.worksheets.getActiveWorksheet();
  return ws.getRange(rangeAddr);
}

function fixExcel(c: Ctx, list: Item[], mode: "fix" | "show" | "undo") {
  fixing = mode !== "show";
  Excel.run((ctx) => {
    const base = cellRange(ctx);
    const cells: Excel.Range[] = [];
    for (let i = 0; i < list.length; i++) {
      const at = cellAt[(list[i] as Item).paragraph] as { r: number; c: number };
      const cell = base.getCell(at.r, at.c);
      cell.load("values");
      cells.push(cell);
    }
    return ctx.sync().then(() => {
      const ok: boolean[] = [];
      // A cell with several mistakes: each fix goes on from the one before it.
      const now: Record<string, string> = {};
      for (let i = 0; i < list.length; i++) {
        const it = list[i] as Item;
        const cell = cells[i] as Excel.Range;
        const key = "c" + it.paragraph;
        const v = key in now ? now[key] as string : String((cell.values[0] as unknown[])[0]);
        if (mode === "show") {
          cell.select();
          ok.push(true);
        } else if (mode === "undo") {
          ok.push(it.old !== undefined);
          if (it.old !== undefined) cell.values = [[it.old]];
        } else {
          const has = v.indexOf(it.find) >= 0;
          ok.push(has);
          if (has) {
            it.old = v;
            it.seq = ++seq;
            now[key] = v.split(it.find).join(it.replace);
            cell.values = [[now[key] as string]];
          }
        }
      }
      return ctx.sync().then(() => ok);
    });
  }).then((ok) => {
    fixing = false;
    for (let i = 0; i < list.length; i++) {
      const it = list[i] as Item;
      if (mode === "fix") it.status = ok[i] ? "fixed" : "failed";
      if (mode === "undo" && ok[i]) {
        it.status = "open";
        it.old = undefined;
      }
    }
    c.rerender();
  }, () => {
    fixing = false;
    error = c.t("xErr");
    c.rerender();
  });
}

function byId(id: string): Item | undefined {
  if (!items) return undefined;
  for (let i = 0; i < items.length; i++) if (String((items[i] as Item).id) === id) return items[i];
  return undefined;
}

export function bindSpell(c: Ctx) {
  const x = isExcel(c);
  c.on("ql-srun", "click", () => run(c));
  c.on("ql-sstop", "click", () => {
    stopped = true;
    progress = null;
    c.rerender();
  });
  const fix = (list: Item[]) => {
    if (!list.length || fixing) return;
    error = "";
    if (x) fixExcel(c, list, "fix");
    else fixWord(c, list);
  };
  c.onEach("data-sfix", (id) => {
    const it = byId(id);
    if (it) fix([it]);
  });
  c.onEach("data-sskip", (id) => {
    const it = byId(id);
    if (it) {
      it.status = "skipped";
      c.rerender();
    }
  });
  c.onEach("data-sshow", (id) => {
    const it = byId(id);
    if (!it) return;
    if (x) fixExcel(c, [it], "show");
    else fixWord(c, [it], true);
  });
  c.on("ql-sall", "click", () => {
    const open: Item[] = [];
    for (let i = 0; i < (items || []).length; i++) if (((items as Item[])[i] as Item).status === "open") open.push((items as Item[])[i] as Item);
    fix(open);
  });
  c.on("ql-sundo", "click", () => {
    const done: Item[] = [];
    for (let i = 0; i < (items || []).length; i++) if (((items as Item[])[i] as Item).status === "fixed") done.push((items as Item[])[i] as Item);
    // Latest fix first: the last value written to a cell is its value before the first fix.
    done.sort((a, b) => (b.seq || 0) - (a.seq || 0));
    if (done.length) fixExcel(c, done, "undo");
  });
}

export function resetSpell() {
  items = null;
  progress = null;
  stopped = true;
  error = "";
}
