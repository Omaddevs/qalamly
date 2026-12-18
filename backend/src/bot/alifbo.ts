// A copy of the add-in's src/modules/transliteration/alifbo.ts (the server image is built from backend/
// alone). test/bot.test.ts checks that the two stay the same: change the add-in's file, then copy it here.

/**
 * Uzbek script converter: joriy lotin ("old") ↔ yangi lotin ("new": Ö Ğ Ş Ç) ↔ kirill ("cyr").
 * Ported from qalam-ai's shared/alifbo.js so the web app and the Word add-in convert identically.
 * Deterministic and offline: no AI, no network. Every conversion goes through the "new" Latin form.
 */

export const SCRIPTS = ["old", "new", "cyr"] as const;
export type Script = (typeof SCRIPTS)[number];

const APOS = "ʻ‘'`’ʼ";
/**
 * Letters for engines without Unicode property escapes (Internet Explorer 11 in Office 2016/2019,
 * where the lite pane runs): Latin with its accented forms, modifier letters (ʻ ʼ), Greek, Cyrillic.
 */
export const LETTERS_FALLBACK = "A-Za-zªµºÀ-ÖØ-öø-ˁˆ-ˑˠ-ˤͰ-ͽΆ-ϿЀ-ԯ";

/** One word: letters, optionally joined by an apostrophe (oʻ, gʻ, maʼno). */
export function wordRegex(unicode = true): RegExp {
  if (unicode) {
    try {
      return new RegExp(`[\\p{L}]+(?:[${APOS}][\\p{L}]*)*`, "gu");
    } catch {
      // no \p{L} here: the fallback below
    }
  }
  const L = LETTERS_FALLBACK;
  return new RegExp(`[${L}]+(?:[${APOS}][${L}]*)*`, "g");
}

export const WORD = wordRegex();

/**
 * A regex with Unicode property escapes (\p{L}) where the engine has them, else the same pattern
 * written with plain ranges. Built at run time: a /\p{L}/u literal is a syntax error in IE11, which
 * the Office 2016/2019 pane runs in (it shares this module and autoType.ts).
 */
export function propRegex(source: string, fallback: string, flags = ""): RegExp {
  try {
    return new RegExp(source, flags + "u");
  } catch {
    return new RegExp(fallback, flags);
  }
}

/** Every match of a global regex, as [text, index] (String#matchAll without iterators). */
export function allMatches(re: RegExp, text: string): Array<[string, number]> {
  const g = new RegExp(re.source, "g" + ((re as { unicode?: boolean }).unicode ? "u" : ""));
  const out: Array<[string, number]> = [];
  let m: RegExpExecArray | null;
  while ((m = g.exec(text))) {
    out.push([m[0], m.index]);
    if (!m[0]) g.lastIndex++;
  }
  return out;
}
const CYR_VOWELS = "аеёиоуўэюя";
const LAT_VOWELS = "aeiouö";

export function detectScript(text: string): Script {
  if (/[Ѐ-ӿ]/.test(text)) return "cyr";
  if (/[ÖöĞğŞşÇç]/.test(text)) return "new";
  return "old";
}

const oldToNew = (w: string) =>
  w
    .replace(new RegExp(`o[${APOS}]`, "g"), "ö")
    .replace(new RegExp(`g[${APOS}]`, "g"), "ğ")
    .replace(/sh/g, "ş")
    .replace(/ch/g, "ç")
    .replace(new RegExp(`[${APOS}]`, "g"), "ʼ");

const newToOld = (w: string) => w.replace(/ö/g, "oʻ").replace(/ğ/g, "gʻ").replace(/ş/g, "sh").replace(/ç/g, "ch");

const LAT_CYR: Record<string, string> = {
  a: "а", b: "б", d: "д", f: "ф", g: "г", h: "ҳ", i: "и", j: "ж", k: "к", l: "л", m: "м",
  n: "н", o: "о", p: "п", q: "қ", r: "р", s: "с", t: "т", u: "у", v: "в", x: "х", y: "й",
  z: "з", c: "с", w: "в", ö: "ў", ğ: "ғ", ş: "ш", ç: "ч", ʼ: "ъ",
};
const Y_PAIRS: Record<string, string> = { ye: "е", yo: "ё", yu: "ю", ya: "я" };

function newToCyr(w: string): string {
  let out = "";
  for (let i = 0; i < w.length; i++) {
    const pair = Y_PAIRS[w.slice(i, i + 2)];
    if (pair) {
      out += pair;
      i++;
      continue;
    }
    const ch = w[i] as string;
    if (ch === "e") {
      out += i === 0 || LAT_VOWELS.includes(w[i - 1] as string) ? "э" : "е";
      continue;
    }
    out += LAT_CYR[ch] ?? ch;
  }
  return out;
}

const CYR_LAT: Record<string, string> = {
  а: "a", б: "b", в: "v", г: "g", д: "d", ё: "yo", ж: "j", з: "z", и: "i", й: "y", к: "k",
  л: "l", м: "m", н: "n", о: "o", п: "p", р: "r", с: "s", т: "t", у: "u", ф: "f", х: "x",
  ц: "ts", ч: "ç", ш: "ş", щ: "şç", ъ: "ʼ", ы: "i", ь: "", э: "e", ю: "yu", я: "ya",
  ў: "ö", қ: "q", ғ: "ğ", ҳ: "h",
};

function cyrToNew(w: string): string {
  let out = "";
  for (let i = 0; i < w.length; i++) {
    const ch = w[i] as string;
    if (ch === "е") {
      const prev = w[i - 1] ?? "";
      out += i === 0 || CYR_VOWELS.includes(prev) || prev === "ъ" || prev === "ь" ? "ye" : "e";
      continue;
    }
    out += CYR_LAT[ch] ?? ch;
  }
  return out;
}

const TO_NEW: Record<Script, (w: string) => string> = { old: oldToNew, new: (w) => w, cyr: cyrToNew };
const FROM_NEW: Record<Script, (w: string) => string> = { old: newToOld, new: (w) => w, cyr: newToCyr };

function restoreCase(src: string, out: string): string {
  if (!out || src === src.toLowerCase()) return out;
  const letters = src.replace(new RegExp(`[${APOS}]`, "g"), "");
  if (letters.length > 1 && letters === letters.toUpperCase()) return out.toUpperCase();
  if (src[0] !== src[0]?.toLowerCase()) return (out[0] as string).toUpperCase() + out.slice(1);
  return out;
}

/** Convert text between scripts. Non-letters (digits, punctuation, spacing) pass through unchanged. */
export function convert(text: string, from: Script, to: Script): string {
  if (!text || from === to) return text;
  return text.replace(WORD, (word) => restoreCase(word, FROM_NEW[to](TO_NEW[from](word.toLowerCase()))));
}
