// Kirill ↔ Lotin in Word for the Office 2016/2019 pane: src/modules/transliteration/TransliterationView.tsx
// with the same markup (drawn by the main stylesheet), the same converter (alifbo.ts) and the
// same planner (plan.ts). Changes are made piece by piece so bold, italic and fonts stay
// (WordApi 1.3); without it, the selection is replaced as plain text. Auto-convert while
// typing is autoconvert.ts, kept running while the user is on another section.

import { convert, detectScript, SCRIPTS, type Script } from "../modules/transliteration/alifbo";
import { planReplacements, type FromScript } from "../modules/transliteration/plan";
import type { Ctx } from "./kit";
import { logActivity } from "./history";
import { hasPieces, startAutoConvert, wrote, type Engine } from "./autoconvert";
import { bindPickers, picker, type PickItem } from "./ui";

const KEY = "qalam.tl.auto";
const MAX_CHARS = 20000;
const PARAGRAPH_BATCH = 40;
const GLYPH: Record<string, string> = { old: "Oʻ", new: "Ö", cyr: "Ў" };
const RULES = ["Oʻ", "Gʻ", "Sh", "Ch"];
const DEMO = "Oʻzbekiston";

type Busy = null | "load" | "selection" | "document" | "insert";
type Notice = { tone: "ok" | "info" | "error"; text: string } | null;

// The same saved choice as the main app (src/hooks/useAutoConvert.tsx).
let enabled = false;
let from: FromScript = "auto";
let to: Script = "new";
(function load() {
  try {
    const raw = JSON.parse(window.localStorage.getItem(KEY) || "null") as { enabled?: boolean; from?: string; to?: string } | null;
    if (!raw) return;
    enabled = raw.enabled === true;
    if (raw.from === "auto" || SCRIPTS.indexOf(raw.from as Script) >= 0) from = raw.from as FromScript;
    if (SCRIPTS.indexOf(raw.to as Script) >= 0) to = raw.to as Script;
  } catch (e) {
    // storage can be off in some webviews: the choice lasts for the session
  }
})();
function save() {
  try {
    window.localStorage.setItem(KEY, JSON.stringify({ enabled, from, to }));
  } catch (e) {
    // see load()
  }
}

let engine: Engine | null = null;
let count = 0;
let busy: Busy = null;
let confirmDoc = false;
let notice: Notice = null;
let progress: { done: number; total: number } | null = null;
let scope: "selection" | "document" = "selection";
let text = "";
let copied = false;
let spin = 0;
let morph = 0;
let morphTimer = 0;

function badge(c: Ctx, s: string): string {
  if (s === "auto") return '<span class="tr-code auto">' + c.icon("Sparkle", 13, "fill") + "</span>";
  return '<span class="tr-code s-' + s + '">' + c.esc(GLYPH[s] || s) + "</span>";
}
const scriptName = (c: Ctx, s: string) => c.t("tl.script." + s);
const effectiveFrom = (): Script => (from === "auto" ? detectScript(text) : from);
const output = () => convert(text, effectiveFrom(), to);

/** Start or stop the engine to match the switch (Word with WordApi 1.3 only). */
export function syncAutoConvert(c: Ctx) {
  const live = enabled && c.hasWordApi() && hasPieces();
  if (live && !engine) {
    count = 0;
    engine = startAutoConvert({
      from, to, onConverted: (n) => {
        count += n;
        const el = document.getElementById("ql-tlcount");
        if (el) el.innerHTML = c.esc(c.t("tl.auto.on", { n: count }));
      },
    });
  } else if (!live && engine) {
    engine.stop();
    engine = null;
  }
}

export function translitView(c: Ctx): string {
  const inWord = c.hasWordApi();
  const live = !!engine;
  const out = output();
  const same = /\S/.test(text) && effectiveFrom() === to;
  const fromItems: PickItem[] = [{ value: "auto", label: scriptName(c, "auto"), badge: badge(c, "auto") }];
  const toItems: PickItem[] = [];
  for (let i = 0; i < SCRIPTS.length; i++) {
    const s = SCRIPTS[i] as string;
    fromItems.push({ value: s, label: scriptName(c, s), badge: badge(c, s) });
    toItems.push({ value: s, label: scriptName(c, s), badge: badge(c, s) });
  }
  const tip = inWord ? "" : ' title="' + c.esc(c.t("tl.notInWord")) + '"';

  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="tr-greet">' + c.icon("TextAa", 15, true) + c.esc(c.t("tl.eyebrow")) + "</span>" +
    '<h2 class="tr-title">' + c.esc(c.t("tl.title")) + " <em>" + c.esc(c.t("tl.titleEm")) + "</em></h2>" +
    '<p class="tr-sub">' + c.esc(c.t("tl.sub")) + '</p><div class="tl-morph" aria-hidden="true">';
  for (let i = 0; i < SCRIPTS.length; i++) {
    const s = SCRIPTS[i] as Script;
    h += '<span class="tl-morph-word' + (i === morph ? " on" : "") + '">' + badge(c, s) + c.esc(convert(DEMO, "old", s)) + "</span>";
  }
  h += "</div></section>";

  h += '<section class="tr-card"><div class="tr-langbar">' +
    picker(c, "tlfrom", from, fromItems, c.t("tl.fromCap"), c.t("tl.pickFrom")) +
    '<button type="button" class="tr-swap" id="ql-tlswap" title="' + c.esc(c.t("tl.swap")) + '">' +
    '<span style="display:inline-block;transform:rotate(' + spin * 180 + 'deg)">' + c.icon("ArrowsLeftRight", 16, "bold") + "</span></button>" +
    picker(c, "tlto", to, toItems, c.t("tl.toCap"), c.t("tl.pickTo")) + "</div>";

  // auto-convert while typing
  h += '<div class="tl-auto' + (live ? " on" : "") + '"><span class="tl-auto-ic">' + c.icon("Keyboard", 18, true) + "</span>" +
    '<div class="tl-auto-text"><b>' + c.esc(c.t("tl.auto.title")) +
    (live ? '<span class="tl-auto-live"><i aria-hidden="true"></i><span id="ql-tlcount">' + c.esc(c.t("tl.auto.on", { n: count })) + "</span></span>" : "") +
    "</b><small>" + c.esc(from === to ? c.t("tl.same") : c.t("tl.auto.desc", { script: scriptName(c, to) })) + "</small></div>" +
    '<button type="button" role="switch" aria-checked="' + enabled + '" aria-label="' + c.esc(c.t("tl.auto.title")) + '" class="tl-switch' + (enabled ? " on" : "") + '" id="ql-tlauto"' +
    (inWord && hasPieces() ? "" : " disabled") + tip + '><i aria-hidden="true"></i></button>' +
    (live ? '<p class="tl-auto-hint">' + c.esc(c.t("tl.auto.hint")) + "</p>" : "") + "</div>";

  // the source
  h += '<div class="tr-pane in"><div class="tr-pane-top"><div class="tr-seg" role="radiogroup" aria-label="' + c.esc(c.t("common.scope")) + '">' +
    '<button type="button" role="radio" aria-checked="' + (scope === "selection") + '"' + (scope === "selection" ? ' class="on"' : "") + ' data-tlscope="selection">' + c.icon("TextT", 14, "bold") + c.esc(c.t("common.selection")) + "</button>" +
    '<button type="button" role="radio" aria-checked="' + (scope === "document") + '"' + (scope === "document" ? ' class="on"' : "") + ' data-tlscope="document">' + c.icon("FileText", 14, "bold") + c.esc(c.t("common.document")) + "</button>" +
    "</div></div>";
  if (scope === "selection") {
    h += '<textarea class="tr-input" id="ql-tlin" maxlength="' + MAX_CHARS + '" spellcheck="false" placeholder="' + c.esc(c.t("tl.placeholder")) + '">' + c.esc(text) + "</textarea>";
  } else {
    h += '<div class="tr-doc"><span class="tr-doc-ic">' + c.icon("FileText", 22, true) + "</span><span>" + c.esc(c.t("tl.docHint")) + "</span></div>";
  }
  h += '<div class="tr-pane-foot"><span class="tr-count" id="ql-tlcnt">' + countHtml(c) + "</span>";
  if (scope === "selection") {
    h += '<button type="button" class="tr-chip" id="ql-tlfrom"' + (!inWord || busy ? " disabled" : "") + tip + ">" +
      c.icon(busy === "load" ? "CircleNotch" : "ArrowSquareIn", 13, "bold") + c.esc(c.t("tr.fromWord")) + "</button>";
  }
  h += "</div></div>";

  h += '<div class="tr-flow" aria-hidden="true"><span>' + c.icon("ArrowRight", 13, "bold") + "</span></div>";

  // the result, as you type
  h += '<div class="tr-pane out' + (out ? " live" : "") + '" id="ql-tlout"><div class="tr-pane-top"><span class="tr-out-lang">' + badge(c, to) + c.esc(scriptName(c, to)) + "</span></div>" +
    outHtml(c, out, same, inWord, tip) + "</div>";

  if (confirmDoc) {
    h += '<div class="tl-confirm" role="alertdialog" aria-label="' + c.esc(c.t("tl.applyDoc")) + '"><span class="tl-confirm-ic">' + c.icon("WarningCircle", 18, "fill") + "</span>" +
      "<p>" + c.esc(c.t("tl.confirmDoc", { script: scriptName(c, to) })) + '</p><div class="tl-confirm-actions">' +
      '<button type="button" class="tr-chip" id="ql-tlcancel">' + c.esc(c.t("tl.cancel")) + '</button><button type="button" class="tl-confirm-go" id="ql-tldoc">' + c.esc(c.t("tl.confirm")) + "</button></div></div>";
  } else {
    const label = busy === "document" && progress ? c.t("tl.progress", progress) : busy ? c.t("tl.working") : scope === "document" ? c.t("tl.applyDoc") : c.t("tl.applySel");
    h += '<button type="button" class="tr-go" id="ql-tlgo"' + (!inWord || busy ? " disabled" : "") + tip + ">" +
      c.icon(busy === "selection" || busy === "document" ? "CircleNotch" : "TextAa", 18, "bold") + c.esc(label) + "</button>";
  }
  if (notice) {
    h += '<div class="tl-notice ' + notice.tone + '" role="status">' + c.icon(notice.tone === "ok" ? "CheckCircle" : notice.tone === "error" ? "WarningCircle" : "Info", 16, "fill") +
      "<span>" + c.esc(notice.text) + "</span></div>";
  }
  h += "</section>";

  h += '<section class="tl-rules"><h3 class="tl-rules-title">' + c.esc(c.t("tl.rules")) + '</h3><div class="tl-rules-grid">';
  for (let i = 0; i < RULES.length; i++) {
    const r = RULES[i] as string;
    h += '<div class="tl-rule"><span class="tl-rule-old">' + c.esc(r) + '</span><span class="tl-rule-new">' + c.esc(convert(r, "old", "new")) + '</span><span class="tl-rule-cyr">' + c.esc(convert(r, "old", "cyr")) + "</span></div>";
  }
  h += '</div><ul class="tl-trust"><li>' + c.icon("CloudSlash", 14, "bold") + c.esc(c.t("tl.offline")) + "</li><li>" + c.icon("Lightning", 14, "bold") + c.esc(c.t("tl.noAi")) +
    "</li><li>" + c.icon("LockSimple", 14, "bold") + c.esc(c.t("tl.private")) + "</li></ul></section></div>";
  return h;
}

function countHtml(c: Ctx): string {
  if (scope !== "selection") return "";
  if (from === "auto" && /\S/.test(text)) return '<span class="tl-detect">' + c.icon("Sparkle", 12, "fill") + "<span>" + c.esc(c.t("tl.detected", { script: scriptName(c, detectScript(text)) })) + "</span></span>";
  return c.esc(c.t("tr.chars", { n: text.length }));
}

function outHtml(c: Ctx, out: string, same: boolean, inWord: boolean, tip: string): string {
  let h = out && scope === "selection"
    ? '<div class="tl-output" aria-live="polite">' + c.esc(out) + "</div>"
    : '<div class="tr-out-empty"><div class="tr-skel" aria-hidden="true"><i></i><i></i><i></i></div><span>' + c.esc(c.t("tl.outputEmpty")) + "</span></div>";
  h += '<div class="tr-pane-foot">' + (same ? '<span class="tr-count tl-same">' + c.esc(c.t("tl.same")) + "</span>" : "") +
    '<button type="button" class="tr-chip' + (copied ? " ok" : "") + '" id="ql-tlcp"' + (!out || scope !== "selection" ? " disabled" : "") + ">" +
    c.icon(copied ? "Check" : "Copy", 13, "bold") + c.esc(copied ? c.t("tl.copied") : c.t("common.copy")) + "</button>" +
    '<button type="button" class="tr-chip" id="ql-tlins"' + (!inWord || !out || scope !== "selection" || busy ? " disabled" : "") + tip + ">" +
    c.icon(busy === "insert" ? "CircleNotch" : "FilePlus", 13, "bold") + c.esc(c.t("common.insert")) + "</button></div>";
  return h;
}

/** As the user types, only the result pane and the counter are redrawn (the box keeps its caret). */
function refreshLive(c: Ctx) {
  const inWord = c.hasWordApi();
  const out = output();
  const pane = document.getElementById("ql-tlout");
  if (pane) {
    pane.className = "tr-pane out" + (out ? " live" : "");
    const top = pane.firstChild ? (pane.firstChild as Element).outerHTML : "";
    pane.innerHTML = top + outHtml(c, out, /\S/.test(text) && effectiveFrom() === to, inWord, inWord ? "" : ' title="' + c.esc(c.t("tl.notInWord")) + '"');
    bindOut(c);
  }
  const cnt = document.getElementById("ql-tlcnt");
  if (cnt) cnt.innerHTML = countHtml(c);
}

function changedNotice(c: Ctx, n: number): Notice {
  return n > 0 ? { tone: "ok", text: c.t("tl.done", { n }) } : { tone: "info", text: c.t("tl.noneChanged") };
}

function finish(c: Ctx, result: Notice) {
  busy = null;
  progress = null;
  notice = result;
  c.rerenderKeep();
}

const planner = (pieces: string[]) => planReplacements(pieces, from, to);
const direction = (c: Ctx) => scriptName(c, from) + " → " + scriptName(c, to);

/** Rewrite the selection (or the document) piece by piece; without WordApi 1.3, as plain text. */
function applyIn(c: Ctx, where: "selection" | "document") {
  busy = where;
  notice = null;
  c.rerenderKeep();
  wrote();
  const logIt = (n: number) => {
    if (n) logActivity(c, "translit", direction(c) + " · " + c.t(where === "selection" ? "common.selection" : "common.document"), "", c.t("tl.done", { n }));
  };
  if (!hasPieces()) {
    // Word 2016 without WordApi 1.3: the selection as text.
    return c.readText((err, sel) => {
      if (err) return finish(c, { tone: "error", text: c.t("tl.failed") });
      if (!sel || !/\S/.test(sel)) return finish(c, { tone: "info", text: c.t("tl.noSelection") });
      const next = convert(sel, from === "auto" ? detectScript(sel) : from, to);
      if (next === sel) return finish(c, changedNotice(c, 0));
      c.writeText(next, (we) => {
        wrote();
        if (we) return finish(c, { tone: "error", text: c.t("tl.failed") });
        logIt(1);
        finish(c, changedNotice(c, 1));
      });
    });
  }
  Word.run((ctx) => {
    if (where === "selection") {
      const sel = ctx.document.getSelection();
      sel.load("text");
      return ctx.sync().then(() => {
        if (!/\S/.test(sel.text || "")) return -1;
        const pieces = sel.getTextRanges([" "], false);
        pieces.load("items/text");
        return ctx.sync().then(() => {
          const texts: string[] = [];
          for (let i = 0; i < pieces.items.length; i++) texts.push((pieces.items[i] as Word.Range).text);
          const changes = planner(texts);
          for (let i = 0; i < changes.length; i++) {
            const ch = changes[i] as { index: number; text: string };
            (pieces.items[ch.index] as Word.Range).insertText(ch.text, "Replace");
          }
          return ctx.sync().then(() => changes.length);
        });
      });
    }
    const paragraphs = ctx.document.body.paragraphs;
    paragraphs.load("items/text");
    return ctx.sync().then(() => {
      const items = paragraphs.items;
      let changed = 0;
      const batch = (start: number): OfficeExtension.IPromise<number> | number => {
        if (start >= items.length) return changed;
        const cols: Word.RangeCollection[] = [];
        for (let i = start; i < Math.min(start + PARAGRAPH_BATCH, items.length); i++) {
          const p = items[i] as Word.Paragraph;
          if (!/[A-Za-z\u00C0-\u024F\u0400-\u04FF]/.test(p.text || "")) continue;
          const pieces = p.getTextRanges([" "], false);
          pieces.load("items/text");
          cols.push(pieces);
        }
        return ctx.sync().then(() => {
          for (let k = 0; k < cols.length; k++) {
            const col = cols[k] as Word.RangeCollection;
            const texts: string[] = [];
            for (let i = 0; i < col.items.length; i++) texts.push((col.items[i] as Word.Range).text);
            const changes = planner(texts);
            for (let i = 0; i < changes.length; i++) {
              const ch = changes[i] as { index: number; text: string };
              (col.items[ch.index] as Word.Range).insertText(ch.text, "Replace");
            }
            changed += changes.length;
          }
          return ctx.sync().then(() => {
            progress = { done: Math.min(start + PARAGRAPH_BATCH, items.length), total: items.length };
            c.rerenderKeep();
            return batch(start + PARAGRAPH_BATCH);
          });
        });
      };
      return batch(0);
    });
  }).then((n: number) => {
    wrote();
    if (n < 0) return finish(c, { tone: "info", text: c.t("tl.noSelection") });
    logIt(n);
    finish(c, changedNotice(c, n));
  }, () => {
    wrote();
    finish(c, { tone: "error", text: c.t("tl.failed") });
  });
}

function bindOut(c: Ctx) {
  c.on("ql-tlcp", "click", () => {
    const out = output();
    if (!out || !c.copyText(out)) return;
    copied = true;
    refreshLive(c);
    window.setTimeout(() => {
      copied = false;
      refreshLive(c);
    }, 1600);
  });
  c.on("ql-tlins", "click", () => {
    const out = output();
    busy = "insert";
    notice = null;
    c.rerenderKeep();
    wrote();
    const done = (ok: boolean) => {
      wrote();
      if (ok) logActivity(c, "translit", scriptName(c, effectiveFrom()) + " → " + scriptName(c, to), text, out);
      finish(c, ok ? { tone: "ok", text: c.t("tl.inserted") } : { tone: "error", text: c.t("tl.failed") });
    };
    Word.run((ctx) => {
      ctx.document.getSelection().insertText(out, "After");
      return ctx.sync();
    }).then(() => done(true), () => done(false));
  });
}

export function bindTranslit(c: Ctx) {
  bindPickers(c, (id, v) => {
    if (id === "tlfrom") from = v as FromScript;
    else to = v as Script;
    save();
    if (engine) engine.setScripts(from, to);
    c.rerenderKeep();
  });
  c.on("ql-tlswap", "click", () => {
    const out = output();
    const was = effectiveFrom();
    from = to;
    to = was;
    if (out) text = out;
    spin++;
    save();
    if (engine) engine.setScripts(from, to);
    c.rerender();
  });
  c.on("ql-tlauto", "click", () => {
    enabled = !enabled;
    save();
    syncAutoConvert(c);
    c.rerenderKeep();
  });
  c.onEach("data-tlscope", (v) => {
    scope = v === "document" ? "document" : "selection";
    confirmDoc = false;
    notice = null;
    c.rerenderKeep();
  });
  const box = document.getElementById("ql-tlin") as HTMLTextAreaElement | null;
  if (box) {
    const changed = () => {
      if (box.value === text) return;
      text = box.value;
      refreshLive(c);
    };
    box.oninput = changed;
    box.onkeyup = changed;
  }
  c.on("ql-tlfrom", "click", () => {
    busy = "load";
    notice = null;
    c.rerenderKeep();
    Word.run((ctx) => {
      const sel = ctx.document.getSelection();
      sel.load("text");
      return ctx.sync().then(() => sel.text || "");
    }).then((sel: string) => {
      if (!/\S/.test(sel)) return finish(c, { tone: "info", text: c.t("tl.noSelection") });
      text = sel.slice(0, MAX_CHARS);
      busy = null;
      notice = sel.length > MAX_CHARS ? { tone: "info", text: c.t("tl.truncated", { n: MAX_CHARS }) } : { tone: "ok", text: c.t("tl.loaded") };
      c.rerender();
    }, () => finish(c, { tone: "error", text: c.t("tl.failed") }));
  });
  c.on("ql-tlgo", "click", () => {
    if (scope === "document") {
      confirmDoc = true;
      c.rerenderKeep();
    } else applyIn(c, "selection");
  });
  c.on("ql-tlcancel", "click", () => {
    confirmDoc = false;
    c.rerenderKeep();
  });
  c.on("ql-tldoc", "click", () => {
    confirmDoc = false;
    applyIn(c, "document");
  });
  bindOut(c);

  // The header word, in each script in turn (MorphWord).
  window.clearInterval(morphTimer);
  morphTimer = window.setInterval(() => {
    const words = document.querySelectorAll(".tl-morph-word");
    if (!words.length) return window.clearInterval(morphTimer);
    morph = (morph + 1) % words.length;
    for (let i = 0; i < words.length; i++) (words[i] as Element).className = "tl-morph-word" + (i === morph ? " on" : "");
  }, 2200);
}
