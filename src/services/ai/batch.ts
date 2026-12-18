// Batching for POST /translate. No imports: the Office 2016/2019 pane (src/legacy) uses it too.

/** Server limits for one /translate request. */
export const TRANSLATE_ITEMS = 100;
export const TRANSLATE_CHARS = 5000;

/** Split items into batches that each fit one request. Items longer than the limit go alone (and are cut). */
export function batchItems<T>(items: readonly T[], length: (item: T) => number, maxItems = TRANSLATE_ITEMS, maxChars = TRANSLATE_CHARS): T[][] {
  const batches: T[][] = [];
  let cur: T[] = [];
  let chars = 0;
  for (const it of items) {
    const n = Math.min(length(it), maxChars);
    if (cur.length && (cur.length >= maxItems || chars + n > maxChars)) {
      batches.push(cur);
      cur = [];
      chars = 0;
    }
    cur.push(it);
    chars += n;
  }
  if (cur.length) batches.push(cur);
  return batches;
}
