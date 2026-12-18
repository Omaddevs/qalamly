// Exact differences between two texts, without AI: paragraphs first (Myers' diff), then words
// inside each paragraph that was changed rather than added or removed.

import { propRegex } from "../transliteration/alifbo";

export type Op<T> = { type: "same" | "removed" | "added"; items: T[] };

/** Myers' O((N+M)·D) diff. Past `maxD` edits it gives up and reports A removed, B added. */
export function diff<T>(a: readonly T[], b: readonly T[], eq: (x: T, y: T) => boolean = (x, y) => x === y, maxD = 4000): Op<T>[] {
  const n = a.length;
  const m = b.length;
  const max = Math.min(n + m, maxD);
  const off = max + 1;
  const v = new Int32Array(2 * max + 3);
  const trace: Int32Array[] = [];
  let found = -1;
  outer: for (let d = 0; d <= max; d++) {
    trace.push(v.slice());
    for (let k = -d; k <= d; k += 2) {
      let x = k === -d || (k !== d && (v[off + k - 1] as number) < (v[off + k + 1] as number)) ? (v[off + k + 1] as number) : (v[off + k - 1] as number) + 1;
      let y = x - k;
      while (x < n && y < m && eq(a[x] as T, b[y] as T)) {
        x++;
        y++;
      }
      v[off + k] = x;
      if (x >= n && y >= m) {
        found = d;
        break outer;
      }
    }
  }
  if (found < 0) {
    const out: Op<T>[] = [];
    if (n) out.push({ type: "removed", items: [...a] });
    if (m) out.push({ type: "added", items: [...b] });
    return out;
  }
  // Walk back through the trace.
  const steps: { type: Op<T>["type"]; item: T }[] = [];
  let x = n;
  let y = m;
  for (let d = found; d > 0; d--) {
    const vd = trace[d] as Int32Array;
    const k = x - y;
    const prevK = k === -d || (k !== d && (vd[off + k - 1] as number) < (vd[off + k + 1] as number)) ? k + 1 : k - 1;
    const prevX = vd[off + prevK] as number;
    const prevY = prevX - prevK;
    while (x > prevX && y > prevY) steps.push({ type: "same", item: a[--x] as T }), y--;
    if (x === prevX) steps.push({ type: "added", item: b[--y] as T });
    else steps.push({ type: "removed", item: a[--x] as T });
  }
  while (x > 0 && y > 0) steps.push({ type: "same", item: a[--x] as T }), y--;
  steps.reverse();
  const out: Op<T>[] = [];
  for (const s of steps) {
    const last = out[out.length - 1];
    if (last && last.type === s.type) last.items.push(s.item);
    else out.push({ type: s.type, items: [s.item] });
  }
  return out;
}

/** Paragraphs of a text: trimmed, inner spacing made single, empty ones left out. */
export const paragraphsOf = (text: string): string[] =>
  text.replace(/\r\n?/g, "\n").split(/\n|\u000b/).map((p) => p.replace(/\s+/g, " ").trim()).filter(Boolean);

export type Piece = { type: "same" | "removed" | "added"; text: string };

export type Change =
  | { type: "added"; b: string; bIndex: number }
  | { type: "removed"; a: string; aIndex: number }
  | { type: "changed"; a: string; b: string; aIndex: number; bIndex: number; pieces: Piece[] };

/** Words and the spaces and punctuation between them. */
// Built at run time: Office 2016/2019 (IE11) shares this module and has no \p{…} (there: Latin and Cyrillic ranges).
const TOKEN = propRegex("[\\p{L}\\p{N}ʻʼ'’‘`-]+|\\s+|[^\\p{L}\\p{N}\\s]", "[A-Za-z0-9À-ɏЀ-ӿʻʼ'’‘`-]+|\\s+|[^A-Za-z0-9À-ɏЀ-ӿ\\s]", "g");
const tokens = (s: string) => s.match(TOKEN) ?? [];

/** A word-level view of how paragraph a became b. */
export function wordDiff(a: string, b: string): Piece[] {
  return diff(tokens(a), tokens(b)).map((op) => ({ type: op.type, text: op.items.join("") }));
}

/** How alike two paragraphs are (0–1), by shared words. */
function likeness(a: string, b: string): number {
  const wa = a.toLowerCase().split(/\s+/);
  const wb: Record<string, true> = Object.create(null) as Record<string, true>;
  let size = 0;
  for (const w of b.toLowerCase().split(/\s+/)) if (!wb[w]) { wb[w] = true; size++; }
  const shared = wa.filter((w) => wb[w]).length;
  return (2 * shared) / Math.max(1, wa.length + size);
}

/**
 * The paragraph changes from A to B, in order. Within a run of removed and added paragraphs,
 * pairs that are alike enough are shown as one changed paragraph with its word changes.
 */
export function compareTexts(a: readonly string[], b: readonly string[]): Change[] {
  const out: Change[] = [];
  let ai = 0;
  let bi = 0;
  const ops = diff(a, b);
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i] as Op<string>;
    if (op.type === "same") {
      ai += op.items.length;
      bi += op.items.length;
      continue;
    }
    // A removed run, maybe followed by an added one (or the reverse): pair them up.
    const next = ops[i + 1];
    const removed = op.type === "removed" ? op.items : next?.type === "removed" ? next.items : [];
    const added = op.type === "added" ? op.items : next?.type === "added" ? next.items : [];
    if (next && next.type !== "same") i++;
    const pairs = Math.min(removed.length, added.length);
    let r = 0;
    let d = 0;
    for (let k = 0; k < pairs; k++) {
      const x = removed[k] as string;
      const y = added[k] as string;
      if (likeness(x, y) >= 0.35) {
        out.push({ type: "changed", a: x, b: y, aIndex: ai + k, bIndex: bi + k, pieces: wordDiff(x, y) });
      } else {
        out.push({ type: "removed", a: x, aIndex: ai + k });
        out.push({ type: "added", b: y, bIndex: bi + k });
      }
      r++;
      d++;
    }
    for (; r < removed.length; r++) out.push({ type: "removed", a: removed[r] as string, aIndex: ai + r });
    for (; d < added.length; d++) out.push({ type: "added", b: added[d] as string, bIndex: bi + d });
    ai += removed.length;
    bi += added.length;
  }
  return out;
}
