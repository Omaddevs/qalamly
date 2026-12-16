// Uzbek spelling check (POST /ai/spellcheck): what Claude reports, kept only where it is safe to apply.
//
// Claude names each mistake by the wrong text ("find") inside a paragraph. A report is kept only when
// that text is really there and every place it occurs is whole words, so fixing it replaces exactly
// the mistake and never part of a longer word.

export const SPELL_KINDS = ["spelling", "grammar", "punctuation"] as const;
export type SpellKind = (typeof SPELL_KINDS)[number];

export interface SpellIssue {
  /** Index of the paragraph in the request. */
  paragraph: number;
  find: string;
  replace: string;
  kind: SpellKind;
  note: string;
  /** How many times the text occurs in the paragraph (all are the same mistake and get the same fix). */
  count: number;
}

export const SPELL_SCHEMA = {
  type: "object",
  properties: {
    issues: {
      type: "array",
      items: {
        type: "object",
        properties: {
          paragraph: { type: "integer" },
          find: { type: "string" },
          replace: { type: "string" },
          kind: { type: "string", enum: [...SPELL_KINDS] },
          note: { type: "string" },
        },
        required: ["paragraph", "find", "replace", "kind", "note"],
        additionalProperties: false,
      },
    },
  },
  required: ["issues"],
  additionalProperties: false,
} as const;

/** At most this many mistakes are reported for one request. */
export const MAX_ISSUES = 300;

const LETTER = /[\p{L}\p{M}ʻʼ‘’'`]/u;

/** Places where `find` starts in `text`, or null when one of them is only part of a word. */
export function wholeWordPlaces(text: string, find: string): number[] | null {
  const places: number[] = [];
  for (let at = text.indexOf(find); at >= 0; at = text.indexOf(find, at + 1)) {
    const before = text[at - 1];
    const after = text[at + find.length];
    if (LETTER.test(find[0] as string) && before !== undefined && LETTER.test(before)) return null;
    if (LETTER.test(find[find.length - 1] as string) && after !== undefined && LETTER.test(after)) return null;
    places.push(at);
  }
  return places;
}

/** The raw reports Claude gave, checked against the paragraphs sent. */
export function keepIssues(paragraphs: readonly string[], raw: readonly unknown[]): SpellIssue[] {
  const out: SpellIssue[] = [];
  const seen = new Set<string>();
  for (const r of raw) {
    if (out.length >= MAX_ISSUES) break;
    if (!r || typeof r !== "object") continue;
    const { paragraph, find, replace, kind, note } = r as Record<string, unknown>;
    if (typeof paragraph !== "number" || !Number.isInteger(paragraph)) continue;
    if (typeof find !== "string" || typeof replace !== "string" || !find.trim() || find === replace) continue;
    if (find.length > 200 || replace.length > 300) continue;
    const text = paragraphs[paragraph];
    if (text === undefined) continue;
    const key = `${paragraph}\u0000${find}`;
    if (seen.has(key)) continue;
    const places = wholeWordPlaces(text, find);
    if (!places?.length) continue;
    seen.add(key);
    out.push({
      paragraph, find, replace,
      kind: (SPELL_KINDS as readonly unknown[]).includes(kind) ? (kind as SpellKind) : "spelling",
      note: typeof note === "string" ? note.trim().slice(0, 200) : "",
      count: places.length,
    });
  }
  return out;
}
