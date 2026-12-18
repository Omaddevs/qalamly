/**
 * Auto-convert while typing: which words, just finished by the user, should change script.
 * Pure logic (no Word): the engine reads the text before the cursor, asks this module what
 * to replace, and remembers the result as the next snapshot.
 *
 * Shared with the Office 2016/2019 pane (src/legacy/autoconvert.ts), which runs in Internet
 * Explorer 11: no regex literals with \p{…}, matchAll, startsWith or iterating a Map here.
 */
import { allMatches, convert, detectScript, LETTERS_FALLBACK, propRegex, WORD, type Script } from "./alifbo";
import type { FromScript } from "./plan";

const APOS = "ʻ‘'`’ʼ";
const APOS_RE = new RegExp(`[${APOS}]`, "g");
/** Separators that may still turn out to be part of a token (qalam.uz, a@b, path/to): wait for the next key. */
const PENDING_TAIL = /^[.@/\\_\-:]+$/;
/** Characters that glue a word into an address, file name or code identifier: leave such words alone. */
const GLUE = /[@/\\_\d]/;
/** Longest word Word's search accepts comfortably; longer "words" are not typing anyway. */
const MAX_WORD = 100;
const L = LETTERS_FALLBACK;
const LETTER = propRegex("\\p{L}", `[${L}]`);
/** A lower-case letter followed by a capital: iPhone, camelCase. */
const CAMEL = propRegex("\\p{Ll}\\p{Lu}", "[a-zß-öø-ÿа-яёўқғҳ][A-ZÀ-ÖØ-ÞА-ЯЁЎҚҒҲ]");
const starts = (s: string, prefix: string) => s.slice(0, prefix.length) === prefix;

export interface TypedWord {
  /** The word as it is in the document now. */
  word: string;
  /** Its offset in the text before the cursor. */
  start: number;
  /** Which occurrence of `word` it is in that text (0-based), so Word's search can find this exact one. */
  occurrence: number;
  /** The converted text. */
  next: string;
}

export interface LastConversion {
  original: string;
  result: string;
  start: number;
}

/** The word under the cursor while it is being typed: what is shown and the keys typed for it. */
export interface LiveWord {
  start: number;
  shown: string;
  raw: string;
}

export interface TypingState {
  /** Words the user rejected (by undoing a conversion), lower-case. */
  ignored: Set<string>;
  last: LastConversion | null;
  live: LiveWord | null;
  /** The last live change, to notice when the user undoes it. */
  undo: { start: number; before: string; after: string } | null;
  /** Start of a word the user undid while typing it: left alone until a new word starts. */
  frozen: number | null;
}

export const newTypingState = (): TypingState => ({ ignored: new Set(), last: null, live: null, undo: null, frozen: null });

/** Lower-case with one apostrophe form, so Word's AutoCorrect (smart quotes, capitals) is not seen as an edit. */
const norm = (s: string) => s.toLowerCase().replace(APOS_RE, "'");

function commonPrefix(a: string, b: string): number {
  const n = Math.min(a.length, b.length);
  let i = 0;
  while (i < n && a[i] === b[i]) i++;
  return i;
}

/** Start of the word that touches `index` (or `index` itself when it is not inside a word). */
function wordStartAt(text: string, index: number): number {
  let start = index;
  for (const [w, s] of allMatches(WORD, text)) {
    if (s > index) break;
    if (s + w.length >= index) start = Math.min(start, s);
  }
  return start;
}

/**
 * Where the newly typed text starts, comparing the text before the cursor now with the
 * previous snapshot. Null when the change is not typing at the cursor (the cursor moved,
 * the user deleted, or edited elsewhere), so nothing old is ever touched.
 */
export function typedRegionStart(prev: string | null, before: string): number | null {
  if (prev === null) return null;
  const p = norm(prev);
  const b = norm(before);
  if (b.length <= p.length && starts(p, b)) return null; // deleting or unchanged
  if (starts(b, p)) return wordStartAt(before, prev.length);
  // Small local rewrite near the cursor (AutoCorrect, undo of our own change): look from where it differs.
  const at = commonPrefix(p, b);
  if (b.length - at <= 6 && p.length - at <= 6) return wordStartAt(before, at);
  return null;
}

/** Drop a closing quote typed after a word ("salom'"), but keep oʻ / gʻ. */
function trimTrailingApostrophe(word: string): string {
  const m = word.match(new RegExp(`[${APOS}]+$`));
  if (!m) return word;
  const head = word.slice(0, -m[0].length);
  return /[og]$/i.test(head) ? word : head;
}

const compatible = (detected: Script, from: FromScript) =>
  from === "auto" || detected === from || (detected === "old" && from === "new");

/** Whether a finished word should change. Leaves English-looking words, identifiers and rejected words alone. */
export function convertWord(word: string, from: FromScript, to: Script, ignored: ReadonlySet<string>): string | null {
  if (word.length > MAX_WORD || ignored.has(norm(word))) return null;
  const detected = detectScript(word);
  if (!compatible(detected, from)) return null;
  const source: Script = from === "auto" ? detected : from === "new" && detected === "old" ? "new" : from;
  if (source === to) return null;
  if (source !== "cyr") {
    // Uzbek Latin has no c (outside ch) and no w: such words are English, names or code.
    if (/w|c(?!h)/i.test(word)) return null;
    if (CAMEL.test(word)) return null; // iPhone, camelCase
  }
  const next = convert(word, source, to);
  return next === word ? null : next;
}

/**
 * The words to convert in the text before the cursor, given the previous snapshot of it.
 * A word counts as finished once a separator (space, punctuation, line break) follows it.
 */
export function planTyping(prev: string | null, before: string, from: FromScript, to: Script, state: TypingState): TypedWord[] {
  const region = typedRegionStart(prev, before);
  if (region === null) return [];
  const out: TypedWord[] = [];
  for (const [found, start] of allMatches(WORD, before)) {
    if (start < region) continue;
    const word = trimTrailingApostrophe(found);
    const end = start + word.length;
    const after = before.slice(end);
    if (!after) continue; // still being typed
    if (PENDING_TAIL.test(after)) continue; // maybe qalam.uz — wait for the next key
    const prevChar = before[start - 1] ?? "";
    if (GLUE.test(prevChar) || GLUE.test(after[0] ?? "") || (after[0] === "." && LETTER.test(after[1] ?? ""))) continue;
    if (prevChar === "." && LETTER.test(before[start - 2] ?? "")) continue;

    if (state.frozen === start) continue;
    // The user undid our last change here: remember the word and never convert it again.
    const last = state.last;
    if (last && last.start === start && last.original === word && prev?.slice(start, start + last.result.length) === last.result) {
      state.ignored.add(norm(word));
      state.last = null;
      continue;
    }
    const next = convertWord(word, from, to, state.ignored);
    if (next === null) continue;
    out.push({ word, start, occurrence: countBefore(before, word, start), next });
  }
  return out;
}

/** Non-overlapping occurrences of `word` that start before `start` (Word's search finds them the same way). */
function countBefore(text: string, word: string, start: number): number {
  let n = 0;
  let i = text.indexOf(word);
  while (i !== -1 && i < start) {
    n++;
    i = text.indexOf(word, i + word.length);
  }
  return n;
}

/** The text before the cursor once `words` are replaced: the next snapshot. */
export function applyTyping(before: string, words: readonly TypedWord[]): string {
  let text = before;
  for (const w of words.slice().sort((a, b) => b.start - a.start)) {
    text = text.slice(0, w.start) + w.next + text.slice(w.start + w.word.length);
  }
  return text;
}

/** The word touching the cursor (starts with a letter; may hold apostrophes: oʻ, gʻ). */
const TRAILING = propRegex(`\\p{L}[\\p{L}${APOS}]*$`, `[${L}][${L}${APOS}]*$`);

/** The keys that would have produced `shown`: the word itself, or its source form if it is already converted. */
function rawOf(shown: string, from: FromScript, to: Script): string {
  if (detectScript(shown) !== to || to === "old") return shown;
  return convert(shown, to, from === "auto" ? "old" : from);
}

/**
 * Live conversion of the word being typed, letter by letter: every look re-converts all the
 * keys typed for the word, so digraphs settle as they complete (c → c, ch → ч; y → й, ya → я),
 * and a word that turns out to be English (sh → ш, show → show) goes back to what was typed.
 * Returns the change to make, or null. Call after planTyping, with the same snapshot.
 */
export function planLive(prev: string | null, before: string, from: FromScript, to: Script, state: TypingState): TypedWord | null {
  const m = before.match(TRAILING);
  if (!m || m.index === undefined) {
    state.live = null;
    return null;
  }
  const shown = m[0];
  const start = m.index;
  if (state.frozen !== null && state.frozen !== start) state.frozen = null;

  const live = state.live && state.live.start === start ? state.live : null;
  const undo = state.undo;
  if (undo && undo.start === start && shown === undo.before && live?.shown === undo.after) {
    // ⌘Z put back what the user typed: respect it for the rest of this word.
    state.frozen = start;
    state.undo = null;
    state.live = { start, shown, raw: shown };
    return null;
  }

  const raw = live && starts(shown, live.shown) ? live.raw + shown.slice(live.shown.length) : rawOf(shown, from, to);
  state.live = { start, shown, raw };
  if (state.frozen === start || typedRegionStart(prev, before) === null) return null; // not typing here

  const prevChar = before[start - 1] ?? "";
  if (GLUE.test(prevChar) || (prevChar === "." && LETTER.test(before[start - 2] ?? ""))) return null;

  const next = convertWord(raw, from, to, state.ignored) ?? raw;
  if (next === shown) return null;
  return { word: shown, start, occurrence: countBefore(before, shown, start), next };
}

/** Record a live change that was made in the document. */
export function commitLive(state: TypingState, change: TypedWord): void {
  state.undo = { start: change.start, before: change.word, after: change.next };
  if (state.live) state.live = { ...state.live, shown: change.next };
}

export interface PieceEdit {
  index: number;
  text: string;
}

/**
 * Map word changes onto Word's text pieces (the range split at spaces), so they can be
 * written without a search round trip. Null when the pieces don't add up to `text` or a
 * word doesn't sit inside one piece: then the caller falls back to searching.
 */
export function mapToPieces(
  pieces: readonly string[], text: string, changes: readonly TypedWord[],
): { edits: PieceEdit[]; pieceOf: number[] } | null {
  if (pieces.join("") !== text) return null;
  const offsets: number[] = [];
  let at = 0;
  for (const p of pieces) {
    offsets.push(at);
    at += p.length;
  }
  const byPiece: Record<number, TypedWord[]> = {};
  const order: number[] = [];
  const pieceOf: number[] = [];
  for (const c of changes) {
    const end = c.start + c.word.length;
    let i = offsets.length - 1;
    while (i > 0 && (offsets[i] as number) > c.start) i--;
    const pStart = offsets[i] as number;
    if (end > pStart + (pieces[i] as string).length || text.slice(c.start, end) !== c.word) return null;
    if (!byPiece[i]) {
      byPiece[i] = [];
      order.push(i);
    }
    (byPiece[i] as TypedWord[]).push({ ...c, start: c.start - pStart });
    pieceOf.push(i);
  }
  const edits = order.map((index) => ({ index, text: applyTyping(pieces[index] as string, byPiece[index] as TypedWord[]) }));
  return { edits, pieceOf };
}
