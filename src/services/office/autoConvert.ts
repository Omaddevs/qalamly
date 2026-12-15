// Auto-convert while typing (WordApi 1.3). Word gives add-ins no keystrokes, so the engine
// looks at the text around the cursor on every selection change (and on a timer as a
// safety net), converts the word being typed letter by letter, and finishes each word the
// user completed. Changes are made in place: formatting is kept and ⌘Z / Ctrl+Z undoes one.
//
// Speed: a look is one round trip to Word; a change is one more. The text pieces of the
// paragraph are read together with its text, so changes are written without searching.

import type { Script } from "../../modules/transliteration/alifbo";
import type { FromScript } from "../../modules/transliteration/plan";
import {
  applyTyping, commitLive, mapToPieces, newTypingState, planLive, planTyping, type TypedWord,
} from "../../modules/transliteration/autoType";
import { writeEpoch, writesPaused } from "./writeGuard";

/** Timer while the user is typing, and when idle (ms). Selection events usually come first. */
const POLL_ACTIVE_MS = 250;
const POLL_IDLE_MS = 1200;
/** How long after the last change the user still counts as typing (ms). */
const ACTIVE_FOR_MS = 4000;
/** Delay after a selection event, so a burst of keys becomes one look (ms). */
const EVENT_DELAY_MS = 25;
/** Paragraphs (text before the cursor) up to this long are read as pieces in the first round trip. */
const PIECES_MAX = 4000;
const PIECE_ENDS = [" "];
/** Cursor positions that mean Word left the cursor in front of the end of a replaced word. */
const CURSOR_BEHIND = ["After", "AdjacentAfter", "OverlapsAfter"];

export interface AutoConvertOptions {
  from: FromScript;
  to: Script;
  /** Called with how many words were converted in one look. */
  onConverted?: (n: number) => void;
}

export interface AutoConvertEngine {
  setScripts(from: FromScript, to: Script): void;
  stop(): void;
}

const wordReady = () => typeof Word !== "undefined" && typeof Word.run === "function";
/** The cursor is inside a word when a letter (or oʻ's apostrophe) follows it. */
const IN_WORD_AFTER = /^[\p{L}ʻ‘'`’ʼ]/u;

/** Find each word by its occurrence and queue its replacement (fallback when pieces can't be used). */
async function searchAndReplace(context: Word.RequestContext, range: Word.Range | Word.Paragraph, words: readonly TypedWord[]) {
  const found = words.map((w) => {
    const hits = range.search(w.word, { matchCase: true });
    hits.load("items/text");
    return hits;
  });
  await context.sync();
  const done = new Map<TypedWord, Word.Range>();
  words.forEach((w, i) => {
    const hit = found[i]?.items[w.occurrence];
    if (hit && hit.text === w.word) done.set(w, hit.insertText(w.next, Word.InsertLocation.replace));
  });
  return done;
}

export function startAutoConvert(options: AutoConvertOptions): AutoConvertEngine {
  let { from, to } = options;
  const state = newTypingState();
  /** Text before the cursor, in its paragraph, at the last look. */
  let snapshot: string | null = null;
  let epoch = writeEpoch();
  let running = false;
  let again = false;
  let stopped = false;
  let lastActive = Date.now();
  let eventTimer: ReturnType<typeof setTimeout> | undefined;
  let pollTimer: ReturnType<typeof setTimeout> | undefined;

  const reset = () => {
    snapshot = null;
    state.live = null;
  };

  /** Enter was pressed after a word: that word, ending the previous paragraph, is finished now. */
  const finishPrevious = async (context: Word.RequestContext, para: Word.Paragraph, prev: string) => {
    const previous = para.getPreviousOrNullObject();
    previous.load("text");
    await context.sync();
    if (previous.isNullObject) return 0;
    const ended = planTyping(prev, `${previous.text ?? ""}\n`, from, to, state);
    if (!ended.length) return 0;
    const done = await searchAndReplace(context, previous, ended);
    await context.sync();
    state.last = null;
    return done.size;
  };

  const lookOnce = (context: Word.RequestContext) => async () => {
    // Round trip 1: the text before and after the cursor in its paragraph (and its pieces).
    const sel = context.document.getSelection();
    sel.load("isEmpty");
    const para = sel.paragraphs.getFirst();
    const cursor = sel.getRange(Word.RangeLocation.start);
    const before = para.getRange(Word.RangeLocation.start).expandTo(cursor);
    before.load("text");
    const after = cursor.expandTo(para.getRange(Word.RangeLocation.end));
    after.load("text");
    // Not at a paragraph start: an empty range has no pieces, and Word may refuse to split it.
    const pieces = snapshot && snapshot.length < PIECES_MAX ? before.getTextRanges(PIECE_ENDS, false) : null;
    pieces?.load("items/text");
    await context.sync();

    if (!sel.isEmpty) return reset(); // selecting, not typing
    const text = before.text ?? "";
    const prev = snapshot;
    if (text !== prev) lastActive = Date.now();

    const words = planTyping(prev, text, from, to, state);
    // Only the end of a word is typed live; inside a word (sal|om) the user is editing it.
    const live = IN_WORD_AFTER.test(after.text ?? "") ? null : planLive(prev, text, from, to, state);
    const all = live ? [...words, live] : words;

    if (!all.length) {
      snapshot = text;
      if (!text && prev && /\p{L}/u.test(prev.slice(-1))) {
        const n = await finishPrevious(context, para, prev);
        if (n) options.onConverted?.(n);
      }
      return;
    }

    // Round trip 2: write the changes, and check the cursor in the same batch.
    const done = new Map<TypedWord, Word.Range>();
    const mapped = pieces ? mapToPieces(pieces.items.map((p) => p.text), text, all) : null;
    if (pieces && mapped) {
      const written = new Map<number, Word.Range>();
      for (const e of mapped.edits) written.set(e.index, pieces.items[e.index]!.insertText(e.text, Word.InsertLocation.replace));
      all.forEach((w, i) => done.set(w, written.get(mapped.pieceOf[i]!)!));
    } else {
      for (const [w, r] of await searchAndReplace(context, before, all)) done.set(w, r);
    }
    const liveRange = live ? done.get(live) : undefined;
    const liveEnd = liveRange?.getRange(Word.RangeLocation.end);
    const rel = liveEnd?.compareLocationWith(context.document.getSelection());
    await context.sync();
    if (liveEnd && rel && CURSOR_BEHIND.includes(rel.value)) {
      liveEnd.select(Word.SelectionMode.end);
      await context.sync();
    }

    const finished = words.filter((w) => done.has(w));
    const last = finished[finished.length - 1];
    if (last) state.last = { original: last.word, result: last.next, start: last.start };
    let n = finished.length;
    if (live && liveRange) {
      if (state.undo?.start !== live.start) n++; // count each word once, on its first change
      commitLive(state, live);
    } else if (live) {
      state.live = null; // not found: read it again next time
    }
    snapshot = applyTyping(text, all.filter((w) => done.has(w)));
    lastActive = Date.now();
    if (n) options.onConverted?.(n);
  };

  const look = async () => {
    if (stopped || !wordReady() || writesPaused()) return;
    if (running) {
      again = true;
      return;
    }
    if (epoch !== writeEpoch()) {
      epoch = writeEpoch();
      reset(); // the add-in itself just wrote: that is not typing
    }
    running = true;
    try {
      await Word.run((context) => lookOnce(context)());
    } catch {
      reset(); // e.g. the cursor is somewhere Word can't read; start fresh next time
    } finally {
      running = false;
      if (again && !stopped) {
        again = false;
        void look();
      }
    }
  };

  const onSelection = () => {
    lastActive = Date.now();
    clearTimeout(eventTimer);
    eventTimer = setTimeout(() => void look(), EVENT_DELAY_MS);
  };
  const poll = () => {
    if (stopped) return;
    const delay = Date.now() - lastActive < ACTIVE_FOR_MS ? POLL_ACTIVE_MS : POLL_IDLE_MS;
    pollTimer = setTimeout(() => void look().finally(poll), delay);
  };
  const doc = typeof Office !== "undefined" ? Office.context?.document : undefined;
  doc?.addHandlerAsync?.(Office.EventType.DocumentSelectionChanged, onSelection);
  void look().finally(poll);

  return {
    setScripts(nextFrom, nextTo) {
      from = nextFrom;
      to = nextTo;
      reset();
      state.last = null;
      state.undo = null;
      state.frozen = null;
    },
    stop() {
      stopped = true;
      clearTimeout(pollTimer);
      clearTimeout(eventTimer);
      doc?.removeHandlerAsync?.(Office.EventType.DocumentSelectionChanged, { handler: onSelection });
    },
  };
}
