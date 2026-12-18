// Auto-convert while typing for the Office 2016/2019 pane: the engine of
// src/services/office/autoConvert.ts in ES5, with Office's own promises (Word.run chains, no
// async). Which words change is decided by the same module as in the main app
// (src/modules/transliteration/autoType.ts). Needs WordApi 1.3 (text pieces).
//
// The pane's own writes must not look like typing: writes() bumps a counter that makes the
// engine start fresh.

import type { Script } from "../modules/transliteration/alifbo";
import { LETTERS_FALLBACK, propRegex } from "../modules/transliteration/alifbo";
import type { FromScript } from "../modules/transliteration/plan";
import {
  applyTyping, commitLive, mapToPieces, newTypingState, planLive, planTyping, type TypedWord,
} from "../modules/transliteration/autoType";

const POLL_ACTIVE_MS = 250;
const POLL_IDLE_MS = 1200;
const ACTIVE_FOR_MS = 4000;
const EVENT_DELAY_MS = 25;
const PIECES_MAX = 4000;
const CURSOR_BEHIND = ["After", "AdjacentAfter", "OverlapsAfter"];
const IN_WORD_AFTER = propRegex("^[\\p{L}ʻ‘'`’ʼ]", "^[" + LETTERS_FALLBACK + "ʻ‘'`’ʼ]");
const LETTER_END = propRegex("\\p{L}$", "[" + LETTERS_FALLBACK + "]$");

let epoch = 0;
/** The pane changed the document itself: running engines start fresh. */
export function wrote() {
  epoch++;
}

export function hasPieces(): boolean {
  try {
    return typeof Word !== "undefined" && !!Office.context.requirements.isSetSupported("WordApi", "1.3");
  } catch (e) {
    return false;
  }
}

export interface Engine {
  setScripts(from: FromScript, to: Script): void;
  stop(): void;
}

type P<T> = OfficeExtension.IPromise<T>;

/** Find each word by its occurrence and replace it (when the text pieces don't line up). */
function searchAndReplace(ctx: Word.RequestContext, range: Word.Range | Word.Paragraph, words: TypedWord[]): P<Array<Word.Range | null>> {
  const found: Word.RangeCollection[] = [];
  for (let i = 0; i < words.length; i++) {
    const hits = range.search((words[i] as TypedWord).word, { matchCase: true });
    hits.load("items/text");
    found.push(hits);
  }
  return ctx.sync().then(() => {
    const out: Array<Word.Range | null> = [];
    for (let i = 0; i < words.length; i++) {
      const w = words[i] as TypedWord;
      const hit = (found[i] as Word.RangeCollection).items[w.occurrence];
      out.push(hit && hit.text === w.word ? hit.insertText(w.next, "Replace") : null);
    }
    return out;
  });
}

export function startAutoConvert(opts: { from: FromScript; to: Script; onConverted: (n: number) => void }): Engine {
  let from = opts.from;
  let to = opts.to;
  const state = newTypingState();
  let snapshot: string | null = null;
  let seen = epoch;
  let running = false;
  let again = false;
  let stopped = false;
  let lastActive = new Date().getTime();
  let eventTimer = 0;
  let pollTimer = 0;

  const reset = () => {
    snapshot = null;
    state.live = null;
  };

  /** Enter was pressed after a word: that word, ending the previous paragraph, is finished now. */
  const finishPrevious = (ctx: Word.RequestContext, para: Word.Paragraph, prev: string): P<number> => {
    const previous = para.getPreviousOrNullObject();
    previous.load("text");
    return ctx.sync().then(() => {
      if (previous.isNullObject) return 0;
      const ended = planTyping(prev, (previous.text || "") + "\n", from, to, state);
      if (!ended.length) return 0;
      return searchAndReplace(ctx, previous, ended).then((done) => ctx.sync().then(() => {
        state.last = null;
        let n = 0;
        for (let i = 0; i < done.length; i++) if (done[i]) n++;
        return n;
      }));
    });
  };

  const lookOnce = (ctx: Word.RequestContext): P<number> => {
    // Round trip 1: the text before and after the cursor in its paragraph (and its pieces).
    const sel = ctx.document.getSelection();
    sel.load("isEmpty");
    const para = sel.paragraphs.getFirst();
    const cursor = sel.getRange("Start");
    const before = para.getRange("Start").expandTo(cursor);
    before.load("text");
    const after = cursor.expandTo(para.getRange("End"));
    after.load("text");
    const pieces = snapshot && snapshot.length < PIECES_MAX ? before.getTextRanges([" "], false) : null;
    if (pieces) pieces.load("items/text");
    return ctx.sync().then((): P<number> | number => {
      if (!sel.isEmpty) {
        reset(); // selecting, not typing
        return 0;
      }
      const text = before.text || "";
      const prev = snapshot;
      if (text !== prev) lastActive = new Date().getTime();
      const words = planTyping(prev, text, from, to, state);
      const live = IN_WORD_AFTER.test(after.text || "") ? null : planLive(prev, text, from, to, state);
      const all = live ? words.concat([live]) : words;

      if (!all.length) {
        snapshot = text;
        if (!text && prev && LETTER_END.test(prev)) return finishPrevious(ctx, para, prev);
        return 0;
      }

      // Round trip 2: write the changes, and check the cursor in the same batch.
      const afterWrite = (done: Array<Word.Range | null>): P<Array<Word.Range | null>> => {
        const liveRange = live ? done[all.length - 1] : null;
        const liveEnd = liveRange ? liveRange.getRange("End") : null;
        const rel = liveEnd ? liveEnd.compareLocationWith(ctx.document.getSelection()) : null;
        return ctx.sync().then(() => {
          if (liveEnd && rel && CURSOR_BEHIND.indexOf(rel.value) >= 0) {
            liveEnd.select("End");
            return ctx.sync().then(() => done);
          }
          return done;
        });
      };
      const texts: string[] = [];
      if (pieces) for (let i = 0; i < pieces.items.length; i++) texts.push((pieces.items[i] as Word.Range).text);
      const mapped = pieces ? mapToPieces(texts, text, all) : null;
      let written: P<Array<Word.Range | null>>;
      if (pieces && mapped) {
        const byPiece: Record<number, Word.Range> = {};
        for (let i = 0; i < mapped.edits.length; i++) {
          const e = mapped.edits[i] as { index: number; text: string };
          byPiece[e.index] = (pieces.items[e.index] as Word.Range).insertText(e.text, "Replace");
        }
        const out: Array<Word.Range | null> = [];
        for (let i = 0; i < all.length; i++) out.push(byPiece[mapped.pieceOf[i] as number] || null);
        written = afterWrite(out);
      } else {
        written = searchAndReplace(ctx, before, all).then(afterWrite);
      }
      return written.then((done) => {
        const finished: TypedWord[] = [];
        for (let i = 0; i < words.length; i++) if (done[i]) finished.push(words[i] as TypedWord);
        const last = finished[finished.length - 1];
        if (last) state.last = { original: last.word, result: last.next, start: last.start };
        let n = finished.length;
        const liveRange = live ? done[all.length - 1] : null;
        if (live && liveRange) {
          if (!state.undo || state.undo.start !== live.start) n++; // each word once, on its first change
          commitLive(state, live);
        } else if (live) {
          state.live = null;
        }
        const made: TypedWord[] = [];
        for (let i = 0; i < all.length; i++) if (done[i]) made.push(all[i] as TypedWord);
        snapshot = applyTyping(text, made);
        lastActive = new Date().getTime();
        return n;
      });
    });
  };

  const look = (done?: () => void) => {
    const end = () => {
      if (done) done();
    };
    if (stopped || typeof Word === "undefined") return end();
    if (running) {
      again = true;
      return end();
    }
    if (seen !== epoch) {
      seen = epoch;
      reset(); // the pane itself just wrote: that is not typing
    }
    running = true;
    const finish = () => {
      running = false;
      if (again && !stopped) {
        again = false;
        look();
      }
      end();
    };
    try {
      Word.run((ctx) => lookOnce(ctx)).then((n: number) => {
        if (n) opts.onConverted(n);
        finish();
      }, () => {
        reset(); // e.g. the cursor is somewhere Word can't read; start fresh next time
        finish();
      });
    } catch (e) {
      reset();
      finish();
    }
  };

  const onSelection = () => {
    lastActive = new Date().getTime();
    window.clearTimeout(eventTimer);
    eventTimer = window.setTimeout(() => look(), EVENT_DELAY_MS);
  };
  const poll = () => {
    if (stopped) return;
    const delay = new Date().getTime() - lastActive < ACTIVE_FOR_MS ? POLL_ACTIVE_MS : POLL_IDLE_MS;
    pollTimer = window.setTimeout(() => look(poll), delay);
  };
  let doc: Office.Document | null = null;
  try {
    doc = Office.context.document;
    doc.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelection);
  } catch (e) {
    doc = null; // the timer still looks
  }
  look(poll);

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
      window.clearTimeout(pollTimer);
      window.clearTimeout(eventTimer);
      try {
        if (doc) doc.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler: onSelection });
      } catch (e) {
        // gone with the document
      }
    },
  };
}
