// Cleaning cell values: what each "Clean" tool does to one cell. Pure functions, so they are tested
// without Excel; excelCells.transformSelection runs them over the selection. Formulas are never passed
// in: only constants change.

import { propRegex } from "../transliteration/alifbo";

export type CleanOp = "trim" | "upper" | "lower" | "proper" | "toNumber" | "lineBreaks" | "fillDown";

/** Spaces of any kind (non-breaking, doubled, at the ends) made single. */
export const tidySpaces = (s: string) => s.replace(/[\s   ]+/g, " ").trim();

/** The first letter of a word. Office 2016/2019 (IE11) shares this module and has no \p{…}: Latin and Cyrillic letters there. */
const WORD_START = propRegex("(^|[\\s\\-–—(«\"“/])(\\p{L})", "(^|[\\s\\-–—(«\"“/])([A-Za-zÀ-ɏЀ-ӿ])", "g");

/**
 * Each word capitalised, the rest lower case. A letter after an apostrophe stays small (oʻzbek →
 * Oʻzbek, where Excel's PROPER gives OʻZbek); parts of hyphenated names are capitalised (Abdulla-Xoja).
 */
export function properCase(s: string): string {
  return s.toLocaleLowerCase().replace(WORD_START, (_, sep: string, ch: string) => sep + ch.toLocaleUpperCase());
}

/**
 * A number written as text → the number: "1 250 000", "1,250.50", "12,5", "15%", "1 250 000 soʻm",
 * "$1,200". Returns null when the text is not a number.
 */
export function parseNumber(raw: string): number | null {
  let s = raw.replace(/[\s   ]/g, "");
  s = s.replace(/^(uzs|usd|\$|€|₽)/i, "").replace(/(uzs|usd|so[ʻʼ'‘`]?m|сум|сўм|руб\.?|р\.|\$|€|₽)$/i, "");
  if (!s) return null;
  let percent = false;
  if (s.charAt(s.length - 1) === "%") {
    percent = true;
    s = s.slice(0, -1);
  }
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1);
  }
  if (!/^[-+]?[\d.,]+$/.test(s) || !/\d/.test(s)) return null;
  const lastDot = s.lastIndexOf(".");
  const lastComma = s.lastIndexOf(",");
  if (lastDot >= 0 && lastComma >= 0) {
    // Both: the last one is the decimal point.
    const dec = lastDot > lastComma ? "." : ",";
    const thou = dec === "." ? "," : ".";
    s = s.split(thou).join("").replace(dec, ".");
  } else if (lastComma >= 0) {
    // Only commas: 1,250,000 groups thousands; 12,5 is a decimal comma.
    s = /^[-+]?\d{1,3}(,\d{3})+$/.test(s) ? s.split(",").join("") : s.split(",").length === 2 ? s.replace(",", ".") : "";
  } else if ((s.match(/\./g) ?? []).length > 1) {
    // 1.250.000: dots grouping thousands.
    s = /^[-+]?\d{1,3}(\.\d{3})+$/.test(s) ? s.split(".").join("") : "";
  }
  if (!s) return null;
  const n = Number(s);
  if (!isFinite(n)) return null;
  return (neg ? -n : n) / (percent ? 100 : 1);
}

/** The new value of one constant cell, or undefined to leave it. Text only, except fillDown. */
export function cleanValue(op: Exclude<CleanOp, "fillDown">, value: unknown): string | number | undefined {
  if (typeof value !== "string" || value === "") return undefined;
  let next: string | number;
  switch (op) {
    case "trim": next = tidySpaces(value); break;
    case "upper": next = value.toLocaleUpperCase(); break;
    case "lower": next = value.toLocaleLowerCase(); break;
    case "proper": next = properCase(value); break;
    case "lineBreaks": next = value.replace(/\s*[\r\n]+\s*/g, " ").trim(); break;
    case "toNumber": {
      const n = parseNumber(value);
      if (n === null) return undefined;
      next = n;
      break;
    }
  }
  return next === value ? undefined : next;
}

/** Empty cells take the value of the cell above them (for lists where a name is written only once). */
export function fillDownGrid(values: readonly (readonly unknown[])[], formulas: readonly (readonly unknown[])[]): (unknown | undefined)[][] {
  const out: (unknown | undefined)[][] = values.map((r) => r.map(() => undefined));
  const cols = values[0]?.length ?? 0;
  for (let c = 0; c < cols; c++) {
    let last: unknown = undefined;
    for (let r = 0; r < values.length; r++) {
      const v = values[r]?.[c];
      const f = formulas[r]?.[c];
      if (v === "" || v === null || v === undefined) {
        if (last !== undefined && !(typeof f === "string" && f.startsWith("="))) (out[r] as unknown[])[c] = last;
      } else {
        last = v;
      }
    }
  }
  return out;
}
