// Formatting in the lite pane, like the main app's (src/modules/formatting): a preset or one's own
// font, size, alignment and spacing, seen on a sample page first, then applied the way an editor
// would (headings keep their size and alignment, list items their indents, tables their layout).
// Page margins need WordApiDesktop 1.3, which Office 2016/2019 lack: the pane says so instead.

import {
  FONT_OPTIONS, LIMITS, LINE_SPACING_OPTIONS, OFFICIAL_PRESET, PRESETS, normalizeSettings, settingsEqual,
  type Alignment, type FormattingSettings, type PresetId,
} from "../modules/formatting/presets";
import type { Ctx } from "./kit";

const ALIGN_WORD: Record<Alignment, string> = { left: "Left", center: "Centered", right: "Right", justify: "Justified" };
const ALIGN_ICON: Record<Alignment, string> = { left: "TextAlignLeft", center: "TextAlignCenter", right: "TextAlignRight", justify: "TextAlignJustify" };
const ALIGNS: Alignment[] = ["left", "center", "right", "justify"];
const PT_PER_CM = 72 / 2.54;
const HEADING = /^(Title|Subtitle|Heading ?\d|Заголовок|Название|Подзаголовок|Sarlavha)/i;

let s: FormattingSettings = copy(OFFICIAL_PRESET);
let scope: "selection" | "document" = "document";
let result = "";
let resultKind: "ok" | "err" | "" = "";

function copy(x: FormattingSettings): FormattingSettings {
  return JSON.parse(JSON.stringify(x)) as FormattingSettings;
}
const fmt = (n: number) => String(Math.round(n * 100) / 100);

function presetOf(): PresetId | null {
  const ids: PresetId[] = ["official", "business"];
  for (let i = 0; i < ids.length; i++) if (settingsEqual(s, PRESETS[ids[i] as PresetId])) return ids[i] as PresetId;
  return null;
}

function stepper(c: Ctx, key: string, label: string, value: number): string {
  return '<div class="ql-stepper"><span class="ql-small">' + c.esc(label) + "</span><span>" +
    '<button type="button" data-fstep="' + key + '" data-fdir="-1">−</button>' +
    '<input type="text" id="ql-f-' + key + '" value="' + fmt(value) + '">' +
    '<button type="button" data-fstep="' + key + '" data-fdir="1">+</button></span></div>';
}

export function formatView(c: Ctx): string {
  let h = c.hero("Paragraph", "fm.eyebrow", "fm.title", "fm.titleEm", "fm.sub", "fm.titleEnd");
  if (!c.hasWordApi()) return h + '<div class="ql-card"><p class="ql-status err">' + c.esc(c.t("needApi")) + "</p></div>";
  const preset = presetOf();
  h += '<div class="ql-presets">';
  const ids: PresetId[] = ["official", "business"];
  for (let i = 0; i < ids.length; i++) {
    const id = ids[i] as PresetId;
    h += '<button type="button" class="ql-preset' + (preset === id ? " on" : "") + '" data-fpreset="' + id + '">' + c.icon(id === "official" ? "Stamp" : "Briefcase", 18) +
      "<span><b>" + c.esc(c.t("fm.preset." + id)) + '</b><br><span class="ql-small">' + c.esc(c.t("fm.preset." + id + "Desc")) + "</span></span></button>";
  }
  h += '<div class="ql-preset' + (!preset ? " on" : "") + '">' + c.icon("SlidersHorizontal", 18) + "<span><b>" + c.esc(c.t("fm.preset.custom")) + '</b><br><span class="ql-small">' +
    c.esc(c.t("fm.preset.customDesc")) + "</span></span></div></div>" +
    '<p class="ql-small" style="margin:0 4px 10px">' + c.esc(c.t("fm.presetNote")) + "</p>";

  // The sample page, about a third of A4.
  const k = 0.75;
  const para = "font-family:'" + s.fontName + "',serif;font-size:" + Math.round(s.fontSizePt * k * 10) / 10 + "px;line-height:" + Math.round(s.fontSizePt * k * 1.2 * s.lineSpacing) + "px;" +
    "text-align:" + s.alignment + ";text-indent:" + Math.round(s.firstLineIndentCm * 28.35 * k / 2) + "px;margin:" + Math.round(s.spaceBeforePt * k / 2) + "px 0 " + Math.round(s.spaceAfterPt * k / 2) + "px";
  h += '<div class="ql-card"><span class="ql-cap">' + c.esc(c.t("fm.preview")) + '</span><div class="ql-page"><p style="' + para + ';text-align:center;text-indent:0;font-weight:bold">' +
    c.esc(c.t("fm.sampleTitle")) + "</p>";
  for (let i = 0; i < 3; i++) h += '<p style="' + para + '">' + c.esc(c.t("fm.sample")) + "</p>";
  h += '</div><p class="ql-small" style="text-align:center">' + c.esc(c.t("fm.page") + " · " + s.fontName + " · " + fmt(s.fontSizePt) + " pt · " + fmt(s.lineSpacing)) + "</p></div>";

  h += '<div class="ql-card"><span class="ql-cap">' + c.esc(c.t("fm.typography")) + "</span><label>" + c.esc(c.t("fm.font")) + '</label><select id="ql-ffont">';
  const fonts: string[] = [];
  for (let i = 0; i < FONT_OPTIONS.length; i++) fonts.push(FONT_OPTIONS[i] as string);
  if (fonts.indexOf(s.fontName) < 0) fonts.unshift(s.fontName);
  for (let i = 0; i < fonts.length; i++) h += "<option" + (fonts[i] === s.fontName ? " selected" : "") + ">" + c.esc(fonts[i] as string) + "</option>";
  h += "</select>" + stepper(c, "size", c.t("fm.size"), s.fontSizePt) +
    "<label>" + c.esc(c.t("fm.align")) + '</label><span class="ql-seg">';
  for (let i = 0; i < ALIGNS.length; i++) {
    const a = ALIGNS[i] as Alignment;
    h += '<a data-falign="' + a + '" title="' + c.esc(c.t("fm.align." + a)) + '"' + (s.alignment === a ? ' class="on"' : "") + ">" + c.icon(ALIGN_ICON[a], 15) + "</a>";
  }
  h += "</span></div>";

  h += '<div class="ql-card"><span class="ql-cap">' + c.esc(c.t("fm.paragraph")) + "</span><label>" + c.esc(c.t("fm.lineSpacing")) + '</label><span class="ql-seg">';
  for (let i = 0; i < LINE_SPACING_OPTIONS.length; i++) {
    const v = LINE_SPACING_OPTIONS[i] as number;
    h += '<a data-fline="' + v + '"' + (s.lineSpacing === v ? ' class="on"' : "") + ">" + fmt(v) + "</a>";
  }
  h += "</span>" + stepper(c, "indent", c.t("fm.firstLine"), s.firstLineIndentCm) +
    stepper(c, "before", c.t("fm.spaceBefore"), s.spaceBeforePt) + stepper(c, "after", c.t("fm.spaceAfter"), s.spaceAfterPt) + "</div>";

  h += '<div class="ql-card"><span class="ql-cap">' + c.esc(c.t("common.scope")) + '</span><span class="ql-seg ql-seg-wide">' +
    '<a data-fscope="selection"' + (scope === "selection" ? ' class="on"' : "") + ">" + c.esc(c.t("common.selection")) + "</a>" +
    '<a data-fscope="document"' + (scope === "document" ? ' class="on"' : "") + ">" + c.esc(c.t("common.document")) + "</a></span>" +
    '<button class="ql-btn wide" id="ql-fapply" type="button">' + c.icon("Paragraph", 18) + c.esc(c.t("fm.apply")) + "</button>" +
    '<div class="ql-status' + (resultKind ? " " + resultKind : "") + '" id="ql-st">' + c.esc(result) + "</div>" +
    '<p class="ql-small">' + c.esc(c.t("fm.applySoon")) + "</p>" +
    (scope === "document" ? '<p class="ql-small">' + c.esc(c.t("fm.marginsSkipped")) + "</p>" : "") + "</div>";
  return h;
}

const LIMIT: Record<string, { min: number; max: number }> = {
  size: LIMITS.fontSizePt, indent: LIMITS.indentCm, before: LIMITS.spacingPt, after: LIMITS.spacingPt,
};
const STEP: Record<string, number> = { size: 0.5, indent: 0.25, before: 1, after: 1 };

function getVal(key: string): number {
  return key === "size" ? s.fontSizePt : key === "indent" ? s.firstLineIndentCm : key === "before" ? s.spaceBeforePt : s.spaceAfterPt;
}
function setVal(key: string, v: number) {
  const l = LIMIT[key] as { min: number; max: number };
  const x = Math.min(l.max, Math.max(l.min, Math.round(v * 100) / 100));
  if (key === "size") s.fontSizePt = x;
  else if (key === "indent") s.firstLineIndentCm = x;
  else if (key === "before") s.spaceBeforePt = x;
  else s.spaceAfterPt = x;
}

function apply(c: Ctx) {
  const f = normalizeSettings(s);
  const v13 = (() => {
    try {
      return !!Office.context.requirements.isSetSupported("WordApi", "1.3");
    } catch (e) {
      return false;
    }
  })();
  result = c.t("fm.applying");
  resultKind = "";
  c.rerender();
  Word.run((ctx) => {
    let ps: Word.ParagraphCollection;
    const sel = ctx.document.getSelection();
    if (scope === "selection") {
      sel.load("text");
    }
    return ctx.sync().then(() => {
      if (scope === "selection" && !/\S/.test(sel.text || "")) return -1;
      ps = scope === "selection" ? sel.paragraphs : ctx.document.body.paragraphs;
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
    if (n < 0) {
      result = c.t("ai.noSelection");
      resultKind = "err";
    } else {
      result = c.t("fm.applied", { n });
      resultKind = "ok";
    }
    c.rerender();
  }, () => {
    result = c.t("ai.err.word");
    resultKind = "err";
    c.rerender();
  });
}

export function bindFormat(c: Ctx) {
  const changed = () => {
    result = "";
    resultKind = "";
    c.rerender();
  };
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
    setVal(key, getVal(key) + Number(el.getAttribute("data-fdir")) * (STEP[key] as number));
    changed();
  });
  const keys = ["size", "indent", "before", "after"];
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i] as string;
    const input = document.getElementById("ql-f-" + key) as HTMLInputElement | null;
    if (!input) continue;
    const commit = () => {
      const v = parseFloat(input.value.replace(",", "."));
      if (!isNaN(v)) setVal(key, v);
      changed();
    };
    input.addEventListener("change", commit);
    input.addEventListener("keydown", (e) => {
      if ((e as KeyboardEvent).keyCode === 13) commit();
    });
  }
  const font = document.getElementById("ql-ffont") as HTMLSelectElement | null;
  if (font) font.addEventListener("change", () => {
    s.fontName = font.value;
    changed();
  });
  c.on("ql-fapply", "click", () => apply(c));
}
