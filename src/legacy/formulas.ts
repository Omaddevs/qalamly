// Excel's Formulas section in the Office 2016/2019 pane, as the main app has it
// (src/modules/excelKit/FormulasView.tsx): AI writes a formula or explains the active cell's, quick
// totals (AutoSum), and the library of common functions with their fields. Same markup; the cells
// are read and written by the main app's own services (src/services/office/excelCells.ts), the
// functions come from its catalog (src/modules/excelKit/formulaCatalog.ts).

import type { UndoStep } from "../services/office/excelActions";
import {
  onSelectionChanged, quickTotal, readActiveFormula, readSelection, refFor, sheetContext, undoSteps, writeFormula,
  type Aggregate, type SelectionInfo,
} from "../services/office/excelCells";
import {
  ARG, buildFormula, CATEGORIES, CATEGORY_LABEL, FUNCTIONS, inCategory, missingArgs, pick, searchFunctions, syntax,
  type ArgKind, type Category, type FnDef,
} from "../modules/excelKit/formulaCatalog";
import { useXk } from "../modules/excelKit/texts";
import type { Ctx } from "./kit";
import { logActivity } from "./history";
import { mdView } from "./mdview";
import { setShimLocale } from "./i18n-shim";
import { bindProblem, describe, problemHtml, type Problem } from "./ui";

type X = (k: string, p?: Record<string, string | number>) => string;
const xk = (c: Ctx): X => {
  setShimLocale(c.lang());
  return useXk() as X;
};

const ERRORS: Record<string, string> = {
  "#N/A": "err.na", "#REF!": "err.ref", "#VALUE!": "err.value", "#DIV/0!": "err.div0", "#NAME?": "err.name",
  "#NUM!": "err.num", "#SPILL!": "err.spill", "#CALC!": "err.calc", "#NULL!": "err.null",
};
const errorText = (x: X, error: string) => (ERRORS[error] ? error + ": " + x(ERRORS[error] as string) : error);

const AGGREGATES: Array<{ fn: Aggregate; key: string }> = [
  { fn: "SUM", key: "q.sum" }, { fn: "AVERAGE", key: "q.avg" }, { fn: "COUNT", key: "q.count" },
  { fn: "MAX", key: "q.max" }, { fn: "MIN", key: "q.min" },
];

interface Field { label: string; kind: ArgKind; optional: boolean; repeat: boolean; value: string }

let sel: SelectionInfo | null = null;
let listening = false;
let note: { ok: boolean; text: string } | null = null;
let undo: UndoStep[] | null = null;

// AI
let mode: "write" | "explain" = "write";
let request = "";
let aiBusy = false;
let aiStopped = false;
let problem: Problem = null;
let answer: { formula: string; explanation: string; sheet: string; cell: string } | null = null;
let current: { sheet: string; cell: string; formula: string } | null = null;
let copied = false;

// quick totals
let qBusy = false;

// library
let query = "";
let cat: Category = "popular";
let open: string | null = null;
let fields: Field[] = [];
/** Which field the next selection in Excel goes into; -1 is the result cell. */
let active = 0;
let target: { sheet: string; cell: string } | null = null;
let fBusy = false;

const onScreen = () => !!document.getElementById("ql-fx");

function refreshSelection(c: Ctx, fromExcel: boolean) {
  readSelection().then((s) => {
    sel = s;
    if (fromExcel && open) {
      if (active === -1) target = { sheet: s.sheet, cell: s.cell };
      else if (fields[active]) (fields[active] as Field).value = refFor(s.sheet, s.address, target ? target.sheet : s.sheet);
    }
    if (mode === "explain") readCurrent(c);
    if (onScreen()) c.rerenderKeep();
  }, () => undefined);
}

function readCurrent(c: Ctx) {
  readActiveFormula().then((f) => {
    current = f;
    if (onScreen()) c.rerenderKeep();
  }, () => undefined);
}

function done(c: Ctx, steps: UndoStep[], text: string, ok?: boolean) {
  undo = steps;
  note = { ok: ok !== false, text };
  c.rerender();
}

export function formulasView(c: Ctx): string {
  const x = xk(c);
  if (!listening) {
    listening = true;
    onSelectionChanged(() => refreshSelection(c, true));
    refreshSelection(c, false);
  }
  let h = '<div class="tr" id="ql-fx"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="wr-orb" aria-hidden="true">' + c.icon("Function", 26, true) + "</span>" +
    '<span class="tr-greet">' + c.icon("Sigma", 15, true) + "Excel</span>" +
    '<h2 class="tr-title wr-title">' + c.esc(x("fx.title")) + " <em>" + c.esc(x("fx.titleEm")) + "</em></h2>" +
    '<p class="tr-sub">' + c.esc(x("fx.sub", { count: FUNCTIONS.length })) + "</p></section>";
  if (sel) h += '<div class="xk-sel">' + c.icon("CrosshairSimple", 14, "bold") + "<span>" + c.esc(x("sel.now")) + "</span><code>" + c.esc(sel.sheet + "!" + sel.address) + "</code></div>";
  if (note) {
    h += '<div class="xk-float"><div class="tl-notice ' + (note.ok ? "ok" : "error") + '" role="status">' +
      (note.ok ? c.icon("CheckCircle", 16, "fill") : c.icon("WarningCircle", 16, "fill")) + "<span>" + c.esc(note.text) + "</span>" +
      (undo && undo.length ? '<button type="button" class="tr-chip" id="ql-fxundo">' + c.icon("ArrowCounterClockwise", 13, "bold") + c.esc(x("undo")) + "</button>" : "") +
      '<button type="button" class="xk-x" id="ql-fxnote" aria-label="' + c.esc(x("close")) + '">' + c.icon("X", 12, "bold") + "</button></div></div>";
  }
  return h + aiCard(c, x) + quickCard(c, x) + libraryCard(c, x) + '<p class="sp-hint">' + c.esc(x("undoNote")) + "</p></div>";
}

const canRun = () => !aiBusy && (mode === "write" ? request.replace(/^\s+|\s+$/g, "").length > 2 : !!(current && current.formula));

function aiCard(c: Ctx, x: X): string {
  let h = '<section class="tr-card"><div class="xk-card-head"><span class="wr-selected-ic">' + c.icon("Sparkle", 18, "fill") + "</span>" +
    '<span class="wr-selected-text"><span class="tr-lang-cap">' + c.esc(x("ai.cap")) + '</span><span class="tr-lang-name">' + c.esc(x(mode === "write" ? "ai.write" : "ai.explain")) + "</span></span>" +
    '<div class="tr-seg" role="radiogroup">';
  const modes: Array<"write" | "explain"> = ["write", "explain"];
  for (let i = 0; i < modes.length; i++) {
    const m = modes[i] as "write" | "explain";
    h += '<button type="button" role="radio" aria-checked="' + (mode === m) + '"' + (mode === m ? ' class="on"' : "") + ' data-fxmode="' + m + '">' + c.esc(x(m === "write" ? "ai.modeWrite" : "ai.modeExplain")) + "</button>";
  }
  h += "</div></div>";
  if (mode === "write") {
    h += '<div class="tr-pane in"><textarea class="tr-input xk-input" id="ql-fxq" maxlength="2000" placeholder="' + c.esc(x("ai.placeholder")) + '" aria-label="' + c.esc(x("ai.write")) + '">' + c.esc(request) + "</textarea>" +
      '<div class="xk-examples">';
    const ex = ["ai.ex1", "ai.ex2", "ai.ex3"];
    for (let i = 0; i < ex.length; i++) h += '<button type="button" class="wr-quick-chip" data-fxex="' + ex[i] + '">' + c.esc(x(ex[i] as string)) + "</button>";
    h += "</div></div>";
  } else {
    h += '<div class="xk-current">' + (current && current.formula
      ? '<span class="tr-lang-cap">' + c.esc(current.sheet + "!" + current.cell) + '</span><code class="xk-code">' + c.esc(current.formula) + "</code>"
      : '<span class="xk-muted">' + c.esc(x("ai.noFormula")) + "</span>") + "</div>";
  }
  h += problemHtml(c, problem);
  if (aiBusy) h += '<button type="button" class="tr-go" id="ql-fxstop">' + c.icon("Stop", 18, "fill") + c.esc(x("stop")) + "</button>";
  else {
    h += '<button type="button" class="tr-go" id="ql-fxrun"' + (canRun() ? "" : " disabled") + ">" + (mode === "write" ? c.icon("Sparkle", 18, "fill") : c.icon("Lightbulb", 18, "fill")) +
      c.esc(x(mode === "write" ? "ai.runWrite" : "ai.runExplain")) + "</button>";
  }
  if (aiBusy) {
    h += '<div class="tr-pane out"><div class="tr-out-empty"><div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div><span>' +
      c.icon("CircleNotch", 13).replace('class="ql-ic"', 'class="ql-ic au-spin"') + " " + c.esc(x("ai.thinking")) + "</span></div></div>";
  } else if (answer) {
    h += '<div class="tr-pane out">';
    if (answer.formula) h += '<div class="xk-answer">' + (mode === "explain" ? '<span class="tr-lang-cap">' + c.esc(x("ai.fixed")) + "</span>" : "") + '<code class="xk-code big">' + c.esc(answer.formula) + "</code></div>";
    if (answer.explanation) h += '<div class="tr-out-text">' + mdView(answer.explanation) + "</div>";
    h += '<div class="tr-pane-foot">' + (copied ? '<span class="tr-note">' + c.icon("CheckCircle", 13, "bold") + c.esc(x("copied")) + "</span>" : "");
    if (answer.formula) {
      h += '<button type="button" class="tr-chip" id="ql-fxcopy">' + c.icon("Copy", 13, "bold") + c.esc(x("copy")) + "</button>" +
        '<button type="button" class="tr-chip ok" id="ql-fxins">' + c.icon("Plus", 13, "bold") +
        c.esc(mode === "write" ? x("ai.insert", { cell: sel ? sel.cell : "" }) : x("ai.insertFix", { cell: answer.cell })) + "</button>";
    }
    h += "</div></div>";
  }
  return h + "</section>";
}

function quickCard(c: Ctx, x: X): string {
  let h = '<section class="tr-card"><span class="tc-label">' + c.esc(x("q.title")) + '</span><div class="xk-quick">';
  for (let i = 0; i < AGGREGATES.length; i++) {
    const a = AGGREGATES[i] as (typeof AGGREGATES)[number];
    h += '<button type="button" class="xk-q" data-fxq="' + a.fn + '"' + (qBusy ? " disabled" : "") + "><b>" + (a.fn === "SUM" ? "Σ" : a.fn.slice(0, 3)) + "</b><span>" + c.esc(x(a.key)) + "</span></button>";
  }
  return h + '</div><p class="sp-hint">' + c.esc(x("q.hint")) + "</p></section>";
}

function placeholderFor(kind: ArgKind, x: X): string {
  return kind === "range" ? x("ph.range") : kind === "criteria" ? x("ph.criteria") : kind === "text" ? x("ph.text")
    : kind === "number" ? x("ph.number") : kind === "bool" ? "TRUE / FALSE" : x("ph.value");
}

function fieldsOf(f: FnDef, lang: string): Field[] {
  return f.args.map((a) => ({ label: pick(ARG[a.id], lang) + (a.repeat ? "1" : ""), kind: a.kind, optional: !!a.optional, repeat: !!a.repeat, value: "" }));
}

function libraryCard(c: Ctx, x: X): string {
  const lang = c.lang();
  const q = query.replace(/^\s+|\s+$/g, "");
  const list = q ? searchFunctions(query) : inCategory(cat);
  let h = '<section class="tr-card"><span class="tc-label">' + c.esc(x("lib.title")) + " <i>· " + c.esc(x("lib.count", { count: FUNCTIONS.length })) + "</i></span>" +
    '<label class="xk-search">' + c.icon("MagnifyingGlass", 15, "bold") + '<input id="ql-fxsearch" value="' + c.esc(query) + '" placeholder="' + c.esc(x("lib.search")) + '">' +
    (query ? '<button type="button" class="xk-x" id="ql-fxclear" aria-label="' + c.esc(x("close")) + '">' + c.icon("X", 12, "bold") + "</button>" : "") + "</label>";
  if (!q) {
    h += '<div class="xk-cats" role="tablist">';
    for (let i = 0; i < CATEGORIES.length; i++) {
      const k = CATEGORIES[i] as Category;
      h += '<button type="button" role="tab" aria-selected="' + (cat === k) + '"' + (cat === k ? ' class="on"' : "") + ' data-fxcat="' + k + '">' + c.esc(pick(CATEGORY_LABEL[k], lang)) + "</button>";
    }
    h += "</div>";
  }
  h += '<div class="xk-fns">';
  if (!list.length) h += '<p class="xk-muted">' + c.esc(x("lib.none")) + "</p>";
  for (let i = 0; i < list.length; i++) h += fnRow(c, x, list[i] as FnDef);
  return h + "</div></section>";
}

function fnRow(c: Ctx, x: X, f: FnDef): string {
  const lang = c.lang();
  const isOpen = open === f.name;
  let h = '<div class="xk-fn' + (isOpen ? " open" : "") + '"><button type="button" class="xk-fn-row" aria-expanded="' + isOpen + '" data-fxfn="' + c.esc(f.name) + '">' +
    '<span class="xk-fn-name">' + c.esc(f.name) + (f.since ? '<i class="xk-since s' + f.since + '">' + (f.since === "365" ? "365" : "2019+") + "</i>" : "") + "</span>" +
    '<span class="xk-fn-desc">' + c.esc(pick(f.desc, lang)) + "</span>" + (isOpen ? c.icon("CaretDown", 14, "bold") : c.icon("CaretRight", 14, "bold")) + "</button>";
  if (!isOpen) return h + "</div>";
  const formula = buildFormula(f.name, fields.map((fl) => ({ raw: fl.value, kind: fl.kind })));
  const missing = missingArgs({ ...f, args: fields.map((fl) => ({ id: "value" as const, kind: fl.kind, optional: fl.optional })) }, fields.map((fl) => fl.value));
  h += '<div class="xk-fn-body"><code class="xk-syntax">' + c.esc(syntax(f, lang)) + "</code>" +
    '<div class="xk-example"><span>' + c.esc(x("lib.example")) + "</span><code>" + c.esc(f.example) + '</code><button type="button" class="xk-link" id="ql-fxtry">' + c.esc(x("lib.tryExample")) + "</button></div>";
  if (f.since) h += '<p class="xk-muted small">' + c.esc(x(f.since === "365" ? "lib.since365" : "lib.since2019")) + "</p>";
  if (fields.length) h += '<p class="xk-muted small">' + c.icon("CrosshairSimple", 12, "bold") + " " + c.esc(x("lib.pickHint")) + "</p>";
  h += '<div class="xk-fields">';
  for (let i = 0; i < fields.length; i++) {
    const fl = fields[i] as Field;
    h += '<div class="xk-field' + (active === i ? " on" : "") + (missing.indexOf(i) >= 0 ? " need" : "") + '"><label><span>' + c.esc(fl.label) +
      (fl.optional ? "<i> · " + c.esc(x("lib.optional")) + "</i>" : "") + '</span><input id="ql-fxf-' + i + '" data-fxfield="' + i + '" value="' + c.esc(fl.value) + '" placeholder="' + c.esc(placeholderFor(fl.kind, x)) + '"></label>' +
      (fl.repeat ? '<button type="button" class="xk-add" data-fxadd="' + i + '" aria-label="' + c.esc(x("lib.addArg")) + '" title="' + c.esc(x("lib.addArg")) + '">' + c.icon("Plus", 12, "bold") + "</button>" : "") + "</div>";
  }
  h += '<div class="xk-field target' + (active === -1 ? " on" : "") + '"><label><span>' + c.esc(x("lib.target")) + '</span><input readonly id="ql-fxtarget" value="' + c.esc(target ? target.sheet + "!" + target.cell : "") + '"></label></div></div>';
  h += '<div class="xk-preview"><span class="tr-lang-cap">' + c.esc(x("lib.preview")) + '</span><code class="xk-code">' + c.esc(formula) + "</code></div>" +
    '<button type="button" class="tr-go" id="ql-fxput"' + (fBusy || !target || missing.length ? " disabled" : "") + ">" +
    (fBusy ? c.icon("CircleNotch", 18).replace('class="ql-ic"', 'class="ql-ic au-spin"') : c.icon("Function", 18, "bold")) +
    c.esc(missing.length ? x("lib.fill", { count: missing.length }) : x("lib.insert", { cell: target ? target.cell : "" })) + "</button>";
  return h + "</div></div>";
}

function byName(name: string): FnDef | undefined {
  for (let i = 0; i < FUNCTIONS.length; i++) if ((FUNCTIONS[i] as FnDef).name === name) return FUNCTIONS[i];
  return undefined;
}

function insertMessage(x: X, cell: string, res: { shown: string; error: string | null }) {
  return x("fx.inserted", { cell }) + " " + (res.error ? errorText(x, res.error) : x("fx.result", { value: res.shown }));
}

function runAi(c: Ctx) {
  if (!c.signedIn()) {
    problem = { kind: "signIn" };
    return c.rerender();
  }
  const x = xk(c);
  problem = null;
  answer = null;
  aiBusy = true;
  aiStopped = false;
  const asked = mode === "write" ? request.replace(/^\s+|\s+$/g, "") : current ? current.formula : "";
  const askMode = mode;
  c.rerender();
  const fail = () => {
    aiBusy = false;
    problem = { kind: "error", text: x("err.excel") };
    c.rerender();
  };
  const where = askMode === "explain" && current ? Promise.resolve({ sheet: current.sheet, cell: current.cell }) : readSelection();
  where.then((t) => {
    sheetContext().then((ctx) => ctx, () => null).then((ctx) => {
      if (aiStopped) return;
      const body: Record<string, string> = { mode: askMode, cell: t.sheet + "!" + t.cell, lang: c.lang() };
      if (askMode === "write") body.request = asked;
      else body.formula = asked;
      if (ctx && ctx.text) body.context = ctx.text.slice(0, 30000);
      c.api<{ formula?: string; explanation?: string }>("POST", "ai/formula", body, (err, res) => {
        if (aiStopped) return;
        aiBusy = false;
        if (err || !res || typeof res.formula !== "string" || typeof res.explanation !== "string") {
          problem = describe(c, err || { status: 502, code: "AI_BAD_OUTPUT" });
          return c.rerender();
        }
        answer = { formula: res.formula, explanation: res.explanation, sheet: t.sheet, cell: t.cell };
        logActivity(c, "formula", t.sheet + "!" + t.cell, asked, res.formula || asked, res.explanation);
        c.loadUnits();
        c.rerender();
      });
    });
  }, fail);
}

export function bindFormulas(c: Ctx) {
  const x = xk(c);
  bindProblem(c);
  c.on("ql-fxundo", "click", () => {
    if (!undo) return;
    undoSteps(undo).then(() => {
      undo = null;
      note = { ok: true, text: x("undone") };
      c.rerender();
    }, () => {
      note = { ok: false, text: x("err.excel") };
      c.rerender();
    });
  });
  c.on("ql-fxnote", "click", () => {
    note = null;
    c.rerender();
  });

  // AI
  c.onEach("data-fxmode", (m) => {
    mode = m as "write" | "explain";
    answer = null;
    problem = null;
    if (mode === "explain") readCurrent(c);
    c.rerender();
  });
  const q = document.getElementById("ql-fxq") as HTMLTextAreaElement | null;
  if (q) {
    q.oninput = () => {
      request = q.value;
      const go = document.getElementById("ql-fxrun") as HTMLButtonElement | null;
      if (go) go.disabled = !canRun();
    };
    q.onkeydown = (e: KeyboardEvent) => {
      if (e.keyCode === 13 && (e.metaKey || e.ctrlKey) && canRun()) {
        e.preventDefault();
        runAi(c);
      }
    };
  }
  c.onEach("data-fxex", (k) => {
    request = x(k);
    c.rerender();
  });
  c.on("ql-fxrun", "click", () => runAi(c));
  c.on("ql-fxstop", "click", () => {
    aiStopped = true;
    aiBusy = false;
    c.rerender();
  });
  c.on("ql-fxcopy", "click", () => {
    if (!answer || !answer.formula || !c.copyText(answer.formula)) return;
    copied = true;
    c.rerender();
    setTimeout(() => {
      copied = false;
      if (onScreen()) c.rerenderKeep();
    }, 1500);
  });
  c.on("ql-fxins", "click", () => {
    const a = answer;
    if (!a || !a.formula) return;
    const where = mode === "write" ? readSelection() : Promise.resolve({ sheet: a.sheet, cell: a.cell });
    where.then((t) => writeFormula(t.sheet, t.cell, a.formula).then((res) => done(c, res.undo, insertMessage(x, t.cell, res), !res.error)))
      .then(undefined, (err: unknown) => done(c, [], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false));
  });

  // quick totals
  c.onEach("data-fxq", (fn) => {
    qBusy = true;
    c.rerender();
    quickTotal(fn as Aggregate).then((out) => {
      qBusy = false;
      done(c, out.undo, x("q.done", { address: out.address }));
    }, (err: unknown) => {
      qBusy = false;
      undo = null;
      note = { ok: false, text: x(err instanceof Error && err.message === "no numbers" ? "q.noNumbers" : "err.excel") };
      c.rerender();
    });
  });

  // library
  const search = document.getElementById("ql-fxsearch") as HTMLInputElement | null;
  if (search) search.oninput = () => {
    query = search.value;
    c.rerenderKeep();
  };
  c.on("ql-fxclear", "click", () => {
    query = "";
    c.rerender();
  });
  c.onEach("data-fxcat", (k) => {
    cat = k as Category;
    c.rerender();
  });
  c.onEach("data-fxfn", (name) => {
    if (open === name) {
      open = null;
      return c.rerender();
    }
    const f = byName(name);
    if (!f) return;
    open = name;
    fields = fieldsOf(f, c.lang());
    active = f.args.length ? 0 : -1;
    if (sel && !target) target = { sheet: sel.sheet, cell: sel.cell };
    c.rerender();
  });
  const inputs = document.querySelectorAll("[data-fxfield]");
  for (let i = 0; i < inputs.length; i++) {
    const input = inputs[i] as HTMLInputElement;
    const k = Number(input.getAttribute("data-fxfield"));
    input.onfocus = () => {
      if (active === k) return;
      active = k;
      c.rerenderKeep();
    };
    input.oninput = () => {
      if (fields[k]) (fields[k] as Field).value = input.value;
      c.rerenderKeep();
    };
  }
  const tgt = document.getElementById("ql-fxtarget") as HTMLInputElement | null;
  if (tgt) tgt.onfocus = () => {
    if (active === -1) return;
    active = -1;
    c.rerenderKeep();
  };
  c.onEach("data-fxadd", (v) => {
    const i = Number(v);
    const base = fields[i];
    if (!base) return;
    const stem = base.label.replace(/\d+$/, "");
    let n = 1;
    for (let k = 0; k < fields.length; k++) if ((fields[k] as Field).repeat && (fields[k] as Field).label.replace(/\d+$/, "") === stem) n++;
    if (n > 30) return;
    let at = i + 1;
    while (fields[at] && (fields[at] as Field).repeat && (fields[at] as Field).label.replace(/\d+$/, "") === stem) at++;
    fields.splice(at, 0, { label: stem + n, kind: base.kind, optional: true, repeat: true, value: "" });
    active = at;
    c.rerender();
  });
  c.on("ql-fxput", "click", () => {
    const f = open ? byName(open) : undefined;
    const t = target;
    if (!f || !t) return;
    fBusy = true;
    c.rerender();
    const formula = buildFormula(f.name, fields.map((fl) => ({ raw: fl.value, kind: fl.kind })));
    writeFormula(t.sheet, t.cell, formula).then((res) => {
      fBusy = false;
      done(c, res.undo, insertMessage(x, t.cell, res), !res.error);
    }, (err: unknown) => {
      fBusy = false;
      done(c, [], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false);
    });
  });
  c.on("ql-fxtry", "click", () => {
    const f = open ? byName(open) : undefined;
    const s = sel;
    if (!f || !s) return;
    target = { sheet: s.sheet, cell: s.cell };
    writeFormula(s.sheet, s.cell, f.example).then((res) => done(c, res.undo, insertMessage(x, s.cell, res), !res.error),
      (err: unknown) => done(c, [], x("fx.rejected", { detail: err instanceof Error ? err.message : "" }), false));
  });
}

export function resetFormulas() {
  aiStopped = true;
  aiBusy = false;
  answer = null;
  problem = null;
  note = null;
  undo = null;
}
