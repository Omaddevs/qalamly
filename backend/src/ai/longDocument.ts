// Long documents in the Word chat. The add-in sends the whole outline; when it is too long to put
// in the prompt, Claude gets a condensed view (the start in full, then the headings) and two
// tools, answered here on the server, to read any part or search it. Nothing reaches the document.
//
// Outline format (src/services/office/document.ts): a few header lines (page, body text…), then
// entries starting "[n] " (a paragraph) or "[a-b] " (a table, whose rows follow on lines that
// start with two spaces).

import type Anthropic from "@anthropic-ai/sdk";

/** Outlines up to this size go to Claude whole. */
export const INLINE_DOCUMENT_CHARS = 80_000;
/** The condensed view shows the document's start in full up to this size. */
const START_CHARS = 25_000;
/** At most this much text in one read_document answer. */
const READ_CHARS = 40_000;
const FIND_MAX = 40;
const FIND_ENTRY_CHARS = 600;

interface Entry {
  from: number;
  to: number;
  text: string;
  heading: boolean;
  table: boolean;
}

export function parseOutline(doc: string): { head: string[]; entries: Entry[] } {
  const head: string[] = [];
  const entries: Entry[] = [];
  for (const line of doc.split("\n")) {
    const m = /^\[(\d+)(?:-(\d+))?\] /.exec(line);
    if (m) {
      const from = Number(m[1]);
      entries.push({
        from, to: m[2] ? Number(m[2]) : from, text: line, table: !!m[2],
        heading: /^\[\d+\] (Title|Subtitle|H[1-4]): /.test(line),
      });
    } else if (entries.length) {
      (entries[entries.length - 1] as Entry).text += `\n${line}`;
    } else {
      head.push(line);
    }
  }
  return { head, entries };
}

const firstLine = (s: string) => s.split("\n")[0] as string;
const cut = (s: string, n: number) => (s.length > n ? `${s.slice(0, n)}…` : s);

/** What Claude sees of a long document: the header, the start in full, then headings and table titles. */
export function condensedOutline(doc: string, budget = INLINE_DOCUMENT_CHARS): string {
  const { head, entries } = parseOutline(doc);
  const total = entries.length ? (entries[entries.length - 1] as Entry).to + 1 : 0;
  const out = [
    ...head,
    `(Long document: ${total} paragraphs, ${doc.length} characters. Shown: the start in full, then only headings and ` +
      "the first line of each table; \"… [a-b] not shown\" marks paragraphs left out. Read any part with read_document " +
      "and search with find_in_document before changing text you have not seen.)",
  ];
  let size = out.join("\n").length;
  let gapFrom: number | null = null;
  const closeGap = (before: number) => {
    if (gapFrom !== null && before > gapFrom) out.push(`… [${gapFrom}-${before - 1}] not shown`);
    gapFrom = null;
  };
  for (const e of entries) {
    const full = size < START_CHARS;
    const line = full ? e.text : e.heading ? cut(e.text, 300) : e.table ? firstLine(e.text) : null;
    if (line !== null && size + line.length + 60 < budget) {
      closeGap(e.from);
      out.push(line);
      size += line.length + 1;
    } else if (gapFrom === null) {
      gapFrom = e.from;
    }
  }
  closeGap(total);
  return out.join("\n");
}

/** The entries covering paragraphs from..to, up to READ_CHARS. */
export function readOutline(doc: string, from: number, to: number): string {
  const { entries } = parseOutline(doc);
  const out: string[] = [];
  let size = 0;
  for (const e of entries) {
    if (e.to < from || e.from > to) continue;
    if (size + e.text.length > READ_CHARS && out.length) {
      out.push(`(Stopped before [${e.from}]: read again from ${e.from}.)`);
      break;
    }
    out.push(cut(e.text, READ_CHARS));
    size += e.text.length + 1;
  }
  return out.length ? out.join("\n") : `No paragraphs in ${from}..${to}.`;
}

/** Entries containing the text (case ignored). */
export function findInOutline(doc: string, query: string): string {
  const q = query.toLocaleLowerCase();
  const hits = parseOutline(doc).entries.filter((e) => e.text.toLocaleLowerCase().includes(q));
  if (!hits.length) return `No paragraph contains "${query}".`;
  const shown = hits.slice(0, FIND_MAX).map((e) => cut(e.text, FIND_ENTRY_CHARS));
  if (hits.length > FIND_MAX) shown.push(`(First ${FIND_MAX} of ${hits.length} matches: search for something more specific.)`);
  return shown.join("\n");
}

export const READ_TOOLS: Anthropic.Beta.BetaTool[] = [
  {
    name: "read_document",
    description: "Read paragraphs [from]..[to] of the long document (outline lines with their formatting and tables). " +
      "It only reads: nothing changes.",
    input_schema: {
      type: "object",
      properties: { from: { type: "integer" }, to: { type: "integer" } },
      required: ["from", "to"],
      additionalProperties: false,
    },
  },
  {
    name: "find_in_document",
    description: "Find the paragraphs of the long document that contain a text (case ignored); returns their outline lines.",
    input_schema: {
      type: "object",
      properties: { text: { type: "string" } },
      required: ["text"],
      additionalProperties: false,
    },
  },
];

const READ_NAMES = new Set(READ_TOOLS.map((t) => t.name));
export const isReadTool = (name: string) => READ_NAMES.has(name);

/** Answer a read tool call. */
export function answerReadTool(doc: string, name: string, input: unknown): { ok: boolean; content: string } {
  const x = (typeof input === "object" && input ? input : {}) as Record<string, unknown>;
  if (name === "read_document") {
    const from = Number(x.from);
    const to = Number(x.to);
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || to < from) {
      return { ok: false, content: "Give whole numbers from and to, with to not less than from." };
    }
    return { ok: true, content: readOutline(doc, from, to) };
  }
  const text = typeof x.text === "string" ? x.text.trim() : "";
  if (!text || text.length > 200) return { ok: false, content: "Give a text of 1 to 200 characters to find." };
  return { ok: true, content: findInOutline(doc, text) };
}
