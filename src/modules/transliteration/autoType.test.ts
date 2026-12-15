import { describe, expect, it } from "vitest";
import { convert } from "./alifbo";
import { applyTyping, commitLive, convertWord, mapToPieces, newTypingState, planLive, planTyping, typedRegionStart } from "./autoType";

const words = (prev: string | null, before: string, to: "old" | "new" | "cyr" = "new", state = newTypingState()) =>
  planTyping(prev, before, "auto", to, state).map((w) => w.next);

describe("typedRegionStart", () => {
  it("starts at the word that was being typed", () => {
    expect(typedRegionStart("salom ch", "salom ch ")).toBe(6);
    expect(typedRegionStart("salom ", "salom ch ")).toBe(6);
  });
  it("ignores AutoCorrect's capitals and smart quotes", () => {
    expect(typedRegionStart("o'z", "Oʻz ")).toBe(0);
  });
  it("does nothing when the cursor moved or the user deleted", () => {
    expect(typedRegionStart(null, "ch ")).toBeNull();
    expect(typedRegionStart("salom dunyo", "salom")).toBeNull();
    expect(typedRegionStart("bir ikki uç tört beş", "boşqa abzats matni ")).toBeNull();
  });
});

describe("planTyping", () => {
  it("converts a word once a separator follows it", () => {
    expect(words("ch", "ch")).toEqual([]);
    expect(words("ch", "ch ")).toEqual(["ç"]);
    expect(words("o'zbek", "o'zbek,")).toEqual(["özbek"]);
    expect(words("Toshkent", "Toshkent\n", "cyr")).toEqual(["Тошкент"]);
  });
  it("converts every word finished since the last look, but never older text", () => {
    expect(words("shahar ", "shahar choy shirin ")).toEqual(["çoy", "şirin"]);
  });
  it("keeps oʻ while it is being typed and drops a closing quote", () => {
    expect(words("o", "o'")).toEqual([]);
    expect(words("'shosh", "'shosh' ")).toEqual(["şoş"]);
  });
  it("waits on dots and leaves addresses, files and English alone", () => {
    expect(words("qalam", "qalam.")).toEqual([]);
    expect(words("qalam.", "qalam.uz ")).toEqual([]);
    expect(words("user@mail", "user@mail ")).toEqual([]);
    expect(words("code", "code ")).toEqual([]);
    expect(words("show", "show ")).toEqual([]);
    expect(words("iPhone", "iPhone ")).toEqual([]);
  });
  it("finds the right occurrence of a repeated word", () => {
    const [w] = planTyping("ch ch", "ch ch ", "auto", "new", newTypingState());
    expect(w).toMatchObject({ start: 3, occurrence: 1 });
  });
  it("stops converting a word the user undid", () => {
    const state = newTypingState();
    const plan = planTyping("ch", "ch ", "auto", "new", state);
    const after = applyTyping("ch ", plan);
    expect(after).toBe("ç ");
    state.last = { original: "ch", result: "ç", start: 0 };
    expect(planTyping(after, "ch ", "auto", "new", state)).toEqual([]);
    expect(state.ignored.has("ch")).toBe(true);
    expect(planTyping("ch ", "ch ch ", "auto", "new", state)).toEqual([]);
  });
  it("converts a second, newly typed copy of the last word", () => {
    const state = newTypingState();
    state.last = { original: "ch", result: "ç", start: 0 };
    expect(planTyping("ç ch", "ç ch ", "auto", "new", state).map((w) => w.next)).toEqual(["ç"]);
  });
});

describe("convertWord", () => {
  it("honours an explicit source script", () => {
    expect(convertWord("salom", "new", "cyr", new Set())).toBe("салом");
    expect(convertWord("салом", "old", "new", new Set())).toBeNull();
    expect(convertWord("салом", "cyr", "new", new Set())).toBe("salom");
  });
  it("skips words already in the target script", () => {
    expect(convertWord("çoy", "auto", "new", new Set())).toBeNull();
    expect(convertWord("чой", "auto", "cyr", new Set())).toBeNull();
  });
});

describe("planLive", () => {
  /** Type `keys` one at a time, applying each live change like the engine does. */
  function type(keys: string, to: "old" | "new" | "cyr", from: "auto" | "old" | "new" | "cyr" = "auto") {
    const state = newTypingState();
    let doc = "";
    let prev: string | null = "";
    for (const k of keys) {
      doc += k;
      const done = planTyping(prev, doc, from, to, state);
      const live = planLive(prev, doc, from, to, state);
      const all = live ? [...done, live] : done;
      doc = applyTyping(doc, all);
      if (live) commitLive(state, live);
      prev = doc;
    }
    return doc;
  }
  it("converts the word under the cursor letter by letter", () => {
    expect(type("ch", "cyr")).toBe("ч");
    expect(type("ch", "new")).toBe("ç");
    expect(type("shahar", "cyr")).toBe("шаҳар");
    expect(type("yangi", "cyr")).toBe("янги");
    expect(type("o'zbek", "new")).toBe("özbek");
    expect(type("Toshkent shahri ", "cyr")).toBe("Тошкент шаҳри ");
    expect(type("ekan", "cyr")).toBe("экан");
  });
  it("goes back to what was typed when the word turns out to be English", () => {
    expect(type("show", "cyr")).toBe("show");
    expect(type("show me", "cyr")).toBe("show ме");
  });
  it("converts Cyrillic typing to Latin", () => {
    expect(type("шаҳар", "new")).toBe("şahar");
  });
  it("does not touch a word the cursor was only moved to", () => {
    const state = newTypingState();
    expect(planLive(null, "salom ch", "auto", "cyr", state)).toBeNull();
  });
  it("respects an undo while typing", () => {
    const state = newTypingState();
    const c = planLive("c", "ch", "auto", "cyr", state)!;
    commitLive(state, c);
    expect(c.next).toBe("ч");
    expect(planLive("ч", "ch", "auto", "cyr", state)).toBeNull();
    expect(planLive("ch", "chi", "auto", "cyr", state)).toBeNull();
    expect(planTyping("chi", "chi ", "auto", "cyr", state)).toEqual([]);
  });
});

describe("mapToPieces", () => {
  const w = (word: string, start: number, next: string) => ({ word, start, next, occurrence: 0 });
  it("rewrites only the pieces that hold a change", () => {
    expect(mapToPieces(["salom ", "ch,", "sh"], "salom ch,sh", [w("ch", 6, "ч"), w("sh", 9, "ш")])).toEqual({
      edits: [{ index: 1, text: "ч," }, { index: 2, text: "ш" }],
      pieceOf: [1, 2],
    });
  });
  it("merges two changes in one piece", () => {
    expect(mapToPieces(["ch,sh"], "ch,sh", [w("ch", 0, "ч"), w("sh", 3, "ш")])?.edits).toEqual([{ index: 0, text: "ч,ш" }]);
  });
  it("gives up when Word's pieces don't match the text", () => {
    expect(mapToPieces(["salom", "ch"], "salom ch", [w("ch", 6, "ч")])).toBeNull();
    expect(mapToPieces(["ab", "cd"], "abcd", [w("bc", 1, "x")])).toBeNull();
  });
});

describe("typing simulation", () => {
  const SENTENCES = [
    "Oʻzbekiston Respublikasi poytaxti Toshkent shahri. ",
    "Bugun choy ichib, yangi kitob oʻqidim! ",
    "Yoshlar ertaga gʻalaba qozonishadi, shubhasiz. ",
    "Shahar chekkasida yashovchi yigit: «Assalomu alaykum» dedi. ",
    "Maʼno va maʼlumot; sheʼr, choʻl, togʻ. ",
    "YANGI YIL BAYRAMI MUBORAK! ",
  ];
  /** Deterministic "random" chunk sizes: 1–4 keys reach Word between two looks. */
  function* chunks(text: string, seed: number) {
    let i = 0;
    let x = seed;
    while (i < text.length) {
      x = (x * 1103515245 + 12345) % 2147483648;
      const n = 1 + (x % 4);
      yield text.slice(i, i + n);
      i += n;
    }
  }
  for (const to of ["new", "cyr"] as const) {
    for (const [k, sentence] of SENTENCES.entries()) {
      it(`types sentence ${k + 1} into ${to} like the converter would`, () => {
        for (const seed of [1, 7, 42, 99]) {
          const state = newTypingState();
          let doc = "";
          let prev: string | null = "";
          for (const keys of chunks(sentence, seed)) {
            doc += keys;
            const done = planTyping(prev, doc, "auto", to, state);
            const live = planLive(prev, doc, "auto", to, state);
            const all = live ? [...done, live] : done;
            doc = applyTyping(doc, all);
            if (live) commitLive(state, live);
            prev = doc;
          }
          expect(doc).toBe(convert(sentence.replace(/'/g, "ʻ"), "old", to));
        }
      });
    }
  }
});

describe("editing while typing", () => {
  function session(to: "new" | "cyr") {
    const state = newTypingState();
    let doc = "";
    let prev: string | null = "";
    const step = (next: string) => {
      doc = next;
      const done = planTyping(prev, doc, "auto", to, state);
      const live = planLive(prev, doc, "auto", to, state);
      const all = live ? [...done, live] : done;
      doc = applyTyping(doc, all);
      if (live) commitLive(state, live);
      prev = doc;
      return doc;
    };
    return { step, key: (k: string) => step(doc + k), back: () => step(doc.slice(0, -1)) };
  }
  it("keeps converting correctly after Backspace", () => {
    const s = session("cyr");
    s.key("s"); s.key("h"); s.key("a");
    expect(s.back()).toBe("ш");
    expect(s.key("o")).toBe("шо");
    expect(s.key("h")).toBe("шоҳ");
    expect(s.key(" ")).toBe("шоҳ ");
  });
  it("converts Russian-keyboard typing into Latin", () => {
    const s = session("new");
    let out = "";
    for (const k of "Ўзбекистон шаҳри. ") out = s.key(k);
    expect(out).toBe("Özbekiston şahri. ");
  });
});
