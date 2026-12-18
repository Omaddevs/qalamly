// Formatting in the Office 2016/2019 pane, as the main app has it (src/modules/formatting): a preset or
// one's own font, size, alignment, spacing and page margins, seen on a sample page first, then applied
// the way an editor would (headings keep their size and alignment, list items their indents, tables
// their layout). Margins need WordApiDesktop 1.3: where it is missing the result says so, as there.

import {
  FONT_OPTIONS, LIMITS, LINE_SPACING_OPTIONS, OFFICIAL_PRESET, PRESETS, normalizeSettings, settingsEqual,
  type Alignment, type FormattingSettings, type PageMarginsCm, type PresetId,
} from "../modules/formatting/presets";
import { previewMetrics } from "../modules/formatting/preview";
import type { Ctx } from "./kit";
import { spin } from "./scan";
import { bindPickers, picker, type PickItem } from "./ui";

const ALIGN_WORD: Record<Alignment, string> = { left: "Left", center: "Centered", right: "Right", justify: "Justified" };
const PT_PER_CM = 72 / 2.54;
const HEADING = /^(Title|Subtitle|Heading ?\d|Заголовок|Название|Подзаголовок|Sarlavha)/i;

let s: FormattingSettings = copy(OFFICIAL_PRESET);
let scope: "selection" | "document" = "document";
let busy = false;
let result: { ok: true; n: number; margins: boolean } | { ok: false; text: string } | null = null;

function copy(x: FormattingSettings): FormattingSettings {
  return JSON.parse(JSON.stringify(x)) as FormattingSettings;
}
const fmt = (n: number) => String(Math.round(n * 100) / 100);

function presetOf(): PresetId | null {
  const ids: PresetId[] = ["official", "business"];
  for (let i = 0; i < ids.length; i++) if (settingsEqual(s, PRESETS[ids[i] as PresetId])) return ids[i] as PresetId;
  return null;
}

/** − value + control (FormattingView.tsx Stepper). */
function stepper(c: Ctx, key: string, label: string, compact?: boolean): string {
  const v = getVal(key);
  const l = limitOf(key);
  return '<div class="fm-step' + (compact ? " compact" : "") + '"><span class="fm-step-label">' + c.esc(label) + '</span><div class="fm-step-box">' +
    '<button type="button" data-fstep="' + key + '" data-fdir="-1" aria-label="' + c.esc(c.t("fm.decrease") + ": " + label) + '"' + (v <= l.min ? " disabled" : "") + ">" + c.icon("Minus", 12, "bold") + "</button>" +
    '<input type="text" id="ql-f-' + key + '" value="' + fmt(v) + '" aria-label="' + c.esc(label) + '">' +
    '<button type="button" data-fstep="' + key + '" data-fdir="1" aria-label="' + c.esc(c.t("fm.increase") + ": " + label) + '"' + (v >= l.max ? " disabled" : "") + ">" + c.icon("Plus", 12, "bold") + "</button></div></div>";
}

function preset(c: Ctx, id: string, on: boolean, ic: string): string {
  const inner = '<span class="fm-preset-ic">' + ic + '</span><span class="fm-preset-text"><b>' + c.esc(c.t("fm.preset." + id)) + "</b><span>" + c.esc(c.t("fm.preset." + id + "Desc")) + "</span></span>";
  if (id !== "custom") return '<button type="button" role="radio" aria-checked="' + on + '" class="fm-preset' + (on ? " on" : "") + '" data-fpreset="' + id + '">' + inner + "</button>";
  const label = c.esc(c.t("fm.reset"));
  return '<div class="fm-preset' + (on ? " on" : "") + '" role="radio" aria-checked="' + on + '">' + inner +
    (on ? '<button type="button" class="fm-reset" id="ql-freset" title="' + label + '" aria-label="' + label + '">' + c.icon("ArrowCounterClockwise", 14, "bold") + "</button>" : "") + "</div>";
}

/** A4 page drawn to scale from the current settings. */
function page(c: Ctx): string {
  const m = previewMetrics(normalizeSettings(s), pageWidth);
  const px = (n: number) => Math.round(n * 100) / 100 + "px";
  const box = (sep: string) => [m.margins.top, m.margins.right, m.margins.bottom, m.margins.left].map(px).join(sep);
  const para = "font-family:'" + s.fontName + "','Times New Roman',serif;font-size:" + px(m.fontSize) + ";line-height:" + px(m.lineHeight) + ";margin-top:" + px(m.spaceBefore) + ";margin-bottom:" + px(m.spaceAfter) + ";";
  let h = '<div class="fm-desk" id="ql-fdesk"><div class="fm-page" style="width:' + px(m.pageWidth) + ";height:" + px(m.pageHeight) + '">' +
    '<div class="fm-margin-guide" style="top:' + px(m.margins.top) + ";right:" + px(m.margins.right) + ";bottom:" + px(m.margins.bottom) + ";left:" + px(m.margins.left) + '"></div>' +
    '<div class="fm-page-body" style="box-sizing:border-box;padding:' + box(" ") + '"><p style="' + para + 'text-align:center;text-indent:0;font-weight:700">' + c.esc(c.t("fm.sampleTitle")) + "</p>";
  for (let i = 0; i < 5; i++) h += '<p style="' + para + "text-align:" + s.alignment + ";text-indent:" + px(m.indent) + '">' + c.esc(c.t("fm.sample")) + "</p>";
  return h + '</div></div><div class="fm-desk-tags"><span>' + c.esc(c.t("fm.page")) + "</span><span>" + c.esc(s.fontName + " \u00b7 " + fmt(s.fontSizePt) + " pt \u00b7 " + fmt(s.lineSpacing)) + "</span></div></div>";
}
let pageWidth = 238;

function alignBtn(c: Ctx, a: Alignment, ic: string): string {
  const label = c.esc(c.t("fm.align." + a));
  return '<button type="button" role="radio" aria-checked="' + (s.alignment === a) + '" title="' + label + '" aria-label="' + label + '"' + (s.alignment === a ? ' class="on"' : "") + ' data-falign="' + a + '">' + ic + "</button>";
}

export function formatView(c: Ctx): string {
  const cur = presetOf();
  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div>' +
    '<span class="tr-greet">' + c.icon("Paragraph", 15, true) + c.esc(c.t("fm.eyebrow")) + '</span><h2 class="tr-title">' + c.esc(c.t("fm.title")) + " <em>" + c.esc(c.t("fm.titleEm")) + "</em> " + c.esc(c.t("fm.titleEnd")) + "</h2>" +
    '<p class="tr-sub">' + c.esc(c.t("fm.sub")) + "</p></section>" +
    '<section class="fm-presets" role="radiogroup" aria-label="' + c.esc(c.t("fm.preset")) + '">' +
    preset(c, "official", cur === "official", cur === "official" ? c.icon("Stamp", 18, "fill") : c.icon("Stamp", 18, true)) +
    preset(c, "business", cur === "business", cur === "business" ? c.icon("Briefcase", 18, "fill") : c.icon("Briefcase", 18, true)) +
    preset(c, "custom", !cur, !cur ? c.icon("SlidersHorizontal", 18, "fill") : c.icon("SlidersHorizontal", 18, true)) +
    '</section><p class="fm-note">' + c.esc(c.t("fm.presetNote")) + "</p>" +
    '<section class="tr-card fm-preview-card"><h3 class="fm-card-title"><span class="fm-live"></span>' + c.esc(c.t("fm.preview")) + "</h3>" + page(c) + "</section>";

  const fonts: string[] = [];
  for (let i = 0; i < FONT_OPTIONS.length; i++) fonts.push(FONT_OPTIONS[i] as string);
  if (fonts.indexOf(s.fontName) < 0) fonts.unshift(s.fontName);
  const items: PickItem[] = fonts.map((f) => ({ value: f, label: f, badge: '<span class="tr-code fm-font-badge" style="font-family:\'' + c.esc(f) + "',serif\">Aa</span>" }));
  h += '<section class="tr-card fm-card"><h3 class="fm-card-title">' + c.icon("TextAa", 15, "bold") + c.esc(c.t("fm.typography")) + "</h3>" +
    picker(c, "fmfont", s.fontName, items, c.t("fm.font"), c.t("fm.font")) +
    '<div class="fm-row">' + stepper(c, "size", c.t("fm.size")) + '<div class="fm-step"><span class="fm-step-label">' + c.esc(c.t("fm.align")) + '</span><div class="tr-seg fm-seg" role="radiogroup" aria-label="' + c.esc(c.t("fm.align")) + '">' +
    alignBtn(c, "left", c.icon("TextAlignLeft", 15, "bold")) + alignBtn(c, "center", c.icon("TextAlignCenter", 15, "bold")) +
    alignBtn(c, "right", c.icon("TextAlignRight", 15, "bold")) + alignBtn(c, "justify", c.icon("TextAlignJustify", 15, "bold")) + "</div></div></div></section>";

  h += '<section class="tr-card fm-card"><h3 class="fm-card-title">' + c.icon("Paragraph", 15, "bold") + c.esc(c.t("fm.paragraph")) + '</h3><div class="fm-step"><span class="fm-step-label">' + c.esc(c.t("fm.lineSpacing")) +
    '</span><div class="tr-seg fm-seg fm-seg-wide" role="radiogroup" aria-label="' + c.esc(c.t("fm.lineSpacing")) + '">';
  for (let i = 0; i < LINE_SPACING_OPTIONS.length; i++) {
    const v = LINE_SPACING_OPTIONS[i] as number;
    h += '<button type="button" role="radio" aria-checked="' + (s.lineSpacing === v) + '"' + (s.lineSpacing === v ? ' class="on"' : "") + ' data-fline="' + v + '">' + fmt(v) + "</button>";
  }
  h += "</div></div>" + stepper(c, "indent", c.t("fm.firstLine")) + '<div class="fm-row">' + stepper(c, "before", c.t("fm.spaceBefore")) + stepper(c, "after", c.t("fm.spaceAfter")) + "</div></section>";

  // The main app lays the margins out with grid areas, which the IE11 stylesheet can't: three rows here (FORMAT_CSS).
  const m = s.margins;
  const pc = (v: number, of: number) => Math.round(v / of * 10000) / 100 + "%";
  h += '<section class="tr-card fm-card"><h3 class="fm-card-title">' + c.icon("FileText", 15, "bold") + c.esc(c.t("fm.margins")) + '</h3><div class="ql-fmm">' +
    '<div class="ql-fmm-v">' + stepper(c, "top", c.t("fm.margin.top"), true) + '</div><div class="ql-fmm-h"><div class="ql-fmm-s">' + stepper(c, "left", c.t("fm.margin.left"), true) + "</div>" +
    '<div class="fm-m-sheet" style="height:107px" aria-hidden="true"><div class="fm-m-area" style="top:' + pc(m.top, 29.7) + ";bottom:" + pc(m.bottom, 29.7) + ";left:" + pc(m.left, 21) + ";right:" + pc(m.right, 21) + '"><i></i><i></i><i></i><i></i><i></i></div></div>' +
    '<div class="ql-fmm-s">' + stepper(c, "right", c.t("fm.margin.right"), true) + '</div></div><div class="ql-fmm-v">' + stepper(c, "bottom", c.t("fm.margin.bottom"), true) + "</div></div>" +
    '<p class="fm-note">' + c.esc(c.t("fm.marginsNote")) + "</p></section>";

  const can = c.hasWordApi();
  h += '<section class="tr-card"><div class="tr-seg fm-scope" role="radiogroup" aria-label="' + c.esc(c.t("common.scope")) + '">' +
    '<button type="button" role="radio" aria-checked="' + (scope === "selection") + '"' + (scope === "selection" ? ' class="on"' : "") + ' data-fscope="selection">' + c.icon("TextT", 14, "bold") + c.esc(c.t("common.selection")) + "</button>" +
    '<button type="button" role="radio" aria-checked="' + (scope === "document") + '"' + (scope === "document" ? ' class="on"' : "") + ' data-fscope="document">' + c.icon("FileText", 14, "bold") + c.esc(c.t("common.document")) + "</button></div>" +
    '<button type="button" class="tr-go" id="ql-fapply"' + (busy || !can ? " disabled" : "") + ">" + (busy ? spin(c, 18) : c.icon("Paragraph", 18, "bold")) + c.esc(c.t(busy ? "fm.applying" : "fm.apply")) + "</button>" +
    (can ? "" : '<p class="tr-hint">' + c.esc(c.t("needApi")) + "</p>");
  if (result && result.ok) {
    h += '<div class="tl-notice ok" role="status">' + c.icon("CheckCircle", 16, "fill") + "<span>" + c.esc(c.t("fm.applied", { n: result.n })) + "</span></div>" +
      (result.margins ? "" : '<div class="tl-notice info" role="status">' + c.icon("Info", 16, "fill") + "<span>" + c.esc(c.t("fm.marginsSkipped")) + "</span></div>");
  } else if (result) h += '<div class="tl-notice error" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(result.text) + "</span></div>";
  return h + '<div class="tp-soon">' + c.icon("Info", 16, "fill") + "<span>" + c.esc(c.t("fm.applySoon")) + "</span></div></section></div>";
}

/** The margins' three rows (the main app's .fm-margins grid). */
export const FORMAT_CSS = [
  ".ql-fmm-v{width:104px;margin:0 auto}",
  ".ql-fmm-h{display:flex;align-items:center;margin:8px 0}",
  ".ql-fmm-s{flex:1 1 0%;min-width:0}",
  ".ql-fmm .fm-m-sheet{flex:0 0 76px;box-sizing:border-box;margin:0 8px}",
].join("");

const LIMIT: Record<string, { min: number; max: number }> = {
  size: LIMITS.fontSizePt, indent: LIMITS.indentCm, before: LIMITS.spacingPt, after: LIMITS.spacingPt,
};
const STEP: Record<string, number> = { size: 0.5, indent: 0.25, before: 1, after: 1 };
const SIDES = ["top", "right", "bottom", "left"];
const limitOf = (key: string) => LIMIT[key] || LIMITS.marginCm;

function getVal(key: string): number {
  if (SIDES.indexOf(key) >= 0) return s.margins[key as keyof PageMarginsCm];
  return key === "size" ? s.fontSizePt : key === "indent" ? s.firstLineIndentCm : key === "before" ? s.spaceBeforePt : s.spaceAfterPt;
}
function setVal(key: string, v: number) {
  const l = limitOf(key);
  const x = Math.min(l.max, Math.max(l.min, Math.round(v * 100) / 100));
  if (SIDES.indexOf(key) >= 0) s.margins[key as keyof PageMarginsCm] = x;
  else if (key === "size") s.fontSizePt = x;
  else if (key === "indent") s.firstLineIndentCm = x;
  else if (key === "before") s.spaceBeforePt = x;
  else s.spaceAfterPt = x;
}

function supports(set: string, version: string): boolean {
  try {
    return !!Office.context.requirements.isSetSupported(set, version);
  } catch (e) {
    return false;
  }
}

function apply(c: Ctx) {
  const f = normalizeSettings(s);
  const v13 = supports("WordApi", "1.3");
  const where = scope;
  busy = true;
  result = null;
  c.rerender();
  Word.run((ctx) => {
    let ps: Word.ParagraphCollection;
    const sel = ctx.document.getSelection();
    if (where === "selection") sel.load("text");
    return ctx.sync().then(() => {
      if (where === "selection" && !/\S/.test(sel.text || "")) return -1;
      ps = where === "selection" ? sel.paragraphs : ctx.document.body.paragraphs;
      ps.load(v13 ? "items/style,items/styleBuiltIn,items/isListItem,items/tableNestingLevel" : "items/style");
      return ctx.sync().then(() => {
        for (let i = 0; i < ps.items.length; i++) {
          const p = ps.items[i] as Word.Paragraph;
          p.font.name = f.fontName;
          if (v13 && p.tableNestingLevel > 0) continue;
          const heading = v13 ? /^(Title|Subtitle|Heading\d)$/.test(String(p.styleBuiltIn)) : HEADING.test(String(p.style || ""));
          p.lineSpacing = 12 * f.lineSpacing;
          if (heading) continue;
          p.font.size = f.fontSizePt;
          p.spaceBefore = f.spaceBeforePt;
          p.spaceAfter = f.spaceAfterPt;
          if (v13 && p.isListItem) continue;
          p.alignment = ALIGN_WORD[f.alignment] as Word.Alignment;
          p.firstLineIndent = f.firstLineIndentCm * PT_PER_CM;
        }
        return ctx.sync().then(() => ps.items.length);
      });
    });
  }).then((n) => {
    if (n < 0) return end({ ok: false, text: c.t("ai.noSelection") });
    if (where === "selection") return end({ ok: true, n, margins: true });
    if (!supports("WordApiDesktop", "1.3")) return end({ ok: true, n, margins: false });
    margins(f).then(() => end({ ok: true, n, margins: true }), () => end({ ok: true, n, margins: false }));
  }, () => end({ ok: false, text: c.t("ai.err.word") }));

  function end(r: typeof result) {
    busy = false;
    result = r;
    c.rerender();
  }
}

function margins(f: FormattingSettings): OfficeExtension.IPromise<unknown> {
  return Word.run((ctx) => {
    const sections = ctx.document.sections;
    sections.load("items");
    return ctx.sync().then(() => {
      for (let i = 0; i < sections.items.length; i++) {
        const p = (sections.items[i] as Word.Section).pageSetup;
        p.topMargin = f.margins.top * PT_PER_CM;
        p.bottomMargin = f.margins.bottom * PT_PER_CM;
        p.leftMargin = f.margins.left * PT_PER_CM;
        p.rightMargin = f.margins.right * PT_PER_CM;
      }
      return ctx.sync();
    });
  });
}

export function bindFormat(c: Ctx) {
  const changed = () => c.rerender();
  // The sample page is as wide as its card allows, up to 300 px (the main app watches the card's size).
  const desk = document.getElementById("ql-fdesk");
  const w = desk ? Math.min(300, desk.clientWidth - 72) : 0;
  if (w > 60 && Math.abs(w - pageWidth) > 1) {
    pageWidth = w;
    return c.rerender();
  }
  bindPickers(c, (_id, v) => {
    s.fontName = v;
    changed();
  });
  c.on("ql-freset", "click", () => {
    s = copy(OFFICIAL_PRESET);
    changed();
  });
  c.onEach("data-fpreset", (id) => {
    s = copy(PRESETS[id as PresetId]);
    changed();
  });
  c.onEach("data-falign", (v) => {
    s.alignment = v as Alignment;
    changed();
  });
  c.onEach("data-fline", (v) => {
    s.lineSpacing = Number(v);
    changed();
  });
  c.onEach("data-fscope", (v) => {
    scope = v === "selection" ? "selection" : "document";
    changed();
  });
  c.onEach("data-fstep", (key, el) => {
    setVal(key, getVal(key) + Number(el.getAttribute("data-fdir")) * (STEP[key] || 0.25));
    changed();
  });
  const keys = ["size", "indent", "before", "after"].concat(SIDES);
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i] as string;
    const input = document.getElementById("ql-f-" + key) as HTMLInputElement | null;
    if (!input) continue;
    input.addEventListener("change", () => {
      const v = parseFloat(input.value.replace(",", "."));
      if (!isNaN(v)) setVal(key, v);
      input.value = fmt(getVal(key));
      // Not at once: a click on a button may have taken the focus, and a redraw now would lose it.
      setTimeout(changed, 200);
    });
    input.addEventListener("keydown", (e) => {
      if ((e as KeyboardEvent).keyCode === 13) input.blur();
    });
  }
  c.on("ql-fapply", "click", () => apply(c));
}
