// The Excel workbook in the chat. The add-in sends a snapshot of it (src/services/office/excelWorkbook.ts):
// every sheet with its used range, cell contents, tables, charts and pivot tables. Here it becomes
// text for Claude. When it is too long for the prompt, Claude sees the start of each sheet and reads
// any other part with two tools answered here on the server (read_range, find_in_workbook).

import type Anthropic from "@anthropic-ai/sdk";
import { z } from "zod";

/** At most this many cells come in one snapshot (the add-in stops reading before it). */
export const MAX_SNAPSHOT_CELLS = 200_000;
/** A workbook up to this size (as text) goes to Claude whole. */
export const INLINE_WORKBOOK_CHARS = 80_000;
/** In the condensed view, each sheet shows its first rows up to this share of the budget. */
const ROWS_SHOWN_PER_SHEET = 40;
const READ_CHARS = 40_000;
const FIND_MAX = 60;

const cell = z.string().max(2_000);
export const Workbook = z.object({
  activeSheet: z.string().max(31),
  /** "Sheet1!B2:D5". */
  selection: z.string().max(2_000).optional(),
  sheets: z.array(z.object({
    name: z.string().max(31),
    visible: z.boolean(),
    /** Address of the used range on the sheet ("A1:F120"); absent when the sheet is empty. */
    used: z.string().max(40).optional(),
    /** Its top-left cell: row and column, from 0. */
    top: z.number().int().min(0).max(1_048_575),
    left: z.number().int().min(0).max(16_383),
    /** Rows and columns of the used range. */
    rows: z.number().int().min(0).max(1_048_576),
    columns: z.number().int().min(0).max(16_384),
    /** Cells from the top-left: a constant as text, a formula as "=… ⇒ result". Fewer rows than `rows` when cut. */
    cells: z.array(z.array(cell).max(16_384)).max(1_048_576),
    /** Number formats by column letter, where most cells of the column share one (not General). */
    formats: z.record(z.string().max(3), z.string().max(255)).optional(),
    frozen: z.object({ rows: z.number().int().min(0), columns: z.number().int().min(0) }).optional(),
    merged: z.array(z.string().max(40)).max(500).optional(),
    tables: z.array(z.object({
      name: z.string().max(255), range: z.string().max(40), headers: z.array(z.string().max(255)).max(16_384),
      style: z.string().max(100).optional(), totals: z.boolean().optional(),
    })).max(500).optional(),
    charts: z.array(z.object({ name: z.string().max(255), type: z.string().max(60), title: z.string().max(255).optional() })).max(500).optional(),
    pivots: z.array(z.object({ name: z.string().max(255), range: z.string().max(40).optional() })).max(500).optional(),
    conditionalFormats: z.number().int().min(0).optional(),
    protected: z.boolean().optional(),
  })).min(1).max(500),
  names: z.array(z.object({ name: z.string().max(255), value: z.string().max(1_000) })).max(1_000).optional(),
}).refine((w) => w.sheets.reduce((n, s) => n + s.cells.reduce((k, r) => k + r.length, 0), 0) <= MAX_SNAPSHOT_CELLS, `at most ${MAX_SNAPSHOT_CELLS} cells`);
export type Workbook = z.infer<typeof Workbook>;
type Sheet = Workbook["sheets"][number];

/** 0 → A, 25 → Z, 26 → AA. */
export function columnLetter(index: number): string {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** "AA" → 26. */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const quoteSheet = (name: string) => (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const clip = (s: string, n: number) => (s.length > n ? `${s.slice(0, n)}…` : s);
/** A cell as shown in a row line: one line, "|" kept apart from the separators. */
const cellText = (s: string) => clip(s.replace(/\r?\n/g, "⏎").replace(/\|/g, "¦"), 300);

/** One row: "12: A=… | C=…", empty cells left out. Row and column as on the sheet. */
function rowLine(sheet: Sheet, r: number): string | null {
  const row = sheet.cells[r];
  if (!row) return null;
  const parts: string[] = [];
  row.forEach((v, c) => {
    if (v !== "") parts.push(`${columnLetter(sheet.left + c)}=${cellText(v)}`);
  });
  return parts.length ? `${sheet.top + r + 1}: ${parts.join(" | ")}` : null;
}

function sheetHeader(sheet: Sheet, active: boolean): string[] {
  const out: string[] = [];
  const flags = [active ? "active" : "", sheet.visible ? "" : "hidden", sheet.protected ? "protected" : ""].filter(Boolean);
  const size = sheet.used ? `used range ${sheet.used}, ${sheet.rows} rows × ${sheet.columns} columns` : "empty";
  out.push(`## Sheet ${quoteSheet(sheet.name)}${flags.length ? ` (${flags.join(", ")})` : ""}: ${size}`);
  if (sheet.frozen && (sheet.frozen.rows || sheet.frozen.columns)) out.push(`Frozen: ${sheet.frozen.rows} rows, ${sheet.frozen.columns} columns`);
  const formats = Object.entries(sheet.formats ?? {});
  if (formats.length) out.push(`Number formats: ${formats.map(([c, f]) => `${c}: ${f}`).join("; ")}`);
  if (sheet.merged?.length) out.push(`Merged: ${sheet.merged.slice(0, 40).join(", ")}${sheet.merged.length > 40 ? ", …" : ""}`);
  for (const t of sheet.tables ?? []) {
    out.push(`Table ${t.name} ${t.range}${t.style ? `, ${t.style}` : ""}${t.totals ? ", total row" : ""}: ${t.headers.map((h) => clip(h, 60)).join(" | ")}`);
  }
  for (const c of sheet.charts ?? []) out.push(`Chart "${c.name}": ${c.type}${c.title ? `, title "${c.title}"` : ""}`);
  for (const p of sheet.pivots ?? []) out.push(`Pivot table ${p.name}${p.range ? ` at ${p.range}` : ""}`);
  if (sheet.conditionalFormats) out.push(`Conditional formats: ${sheet.conditionalFormats}`);
  return out;
}

function workbookHeader(w: Workbook): string[] {
  const out = [
    `Workbook: ${w.sheets.length} sheet${w.sheets.length === 1 ? "" : "s"} (${w.sheets.map((s) => quoteSheet(s.name)).join(", ")}). Active sheet: ${quoteSheet(w.activeSheet)}.`,
  ];
  if (w.selection) out.push(`Selection: ${w.selection}`);
  if (w.names?.length) out.push(`Defined names: ${w.names.slice(0, 100).map((n) => `${n.name} = ${clip(n.value, 120)}`).join("; ")}`);
  return out;
}

const cutNote = (sheet: Sheet) =>
  sheet.cells.length < sheet.rows
    ? [`(Only the first ${sheet.cells.length} of ${sheet.rows} rows were read from this sheet; formulas over whole columns still see all of them.)`]
    : [];

/** The whole workbook as text. */
export function formatWorkbook(w: Workbook): string {
  const out = workbookHeader(w);
  for (const sheet of w.sheets) {
    out.push("", ...sheetHeader(sheet, sheet.name === w.activeSheet));
    sheet.cells.forEach((_, r) => {
      const line = rowLine(sheet, r);
      if (line) out.push(line);
    });
    out.push(...cutNote(sheet));
  }
  return out.join("\n");
}

/** What Claude sees of a big workbook: everything but the cells, then the first rows of each sheet (the active one first). */
export function condensedWorkbook(w: Workbook, budget = INLINE_WORKBOOK_CHARS): string {
  const out = [
    ...workbookHeader(w),
    "(Big workbook: each sheet shows only its first rows; \"… rows a-b not shown\" marks the rest. Read any part with " +
      "read_range and search with find_in_workbook before changing or judging data you have not seen. To compute totals, " +
      "averages and counts over many rows, write formulas instead of adding up what you read.)",
  ];
  let size = out.join("\n").length;
  const order = [...w.sheets].sort((a, b) => Number(b.name === w.activeSheet) - Number(a.name === w.activeSheet));
  const perSheet = Math.max(4_000, Math.floor((budget - size) / Math.max(1, order.length)));
  for (const sheet of order) {
    const head = ["", ...sheetHeader(sheet, sheet.name === w.activeSheet)];
    out.push(...head);
    size += head.join("\n").length;
    let used = 0;
    let shown = 0;
    let lastShown = -1;
    for (let r = 0; r < sheet.cells.length; r++) {
      const line = rowLine(sheet, r);
      if (!line) continue;
      const fits = shown < ROWS_SHOWN_PER_SHEET && used + line.length < perSheet && size + line.length + 80 < budget;
      if (!fits) break;
      out.push(line);
      used += line.length + 1;
      size += line.length + 1;
      shown++;
      lastShown = r;
    }
    if (lastShown + 1 < sheet.cells.length) {
      const note = `… rows ${sheet.top + lastShown + 2}-${sheet.top + sheet.cells.length} not shown`;
      out.push(note);
      size += note.length + 1;
    }
    out.push(...cutNote(sheet));
  }
  return out.join("\n");
}

/** Text of the workbook for the prompt, and whether it was condensed. */
export function workbookForPrompt(w: Workbook): { text: string; long: boolean } {
  const full = formatWorkbook(w);
  if (full.length <= INLINE_WORKBOOK_CHARS) return { text: full, long: false };
  return { text: condensedWorkbook(w), long: true };
}

// ── Reading tools (answered on the server) ────────────────────────────────────

/** "Sheet!B2:D9", "'My sheet'!A:C", "B2", "5:9" → sheet and bounds (rows/columns from 0, inclusive). */
export function parseRef(ref: string, activeSheet: string): { sheet: string; r1: number; c1: number; r2: number; c2: number } | null {
  let sheet = activeSheet;
  let addr = ref.trim();
  const bang = addr.lastIndexOf("!");
  if (bang >= 0) {
    sheet = addr.slice(0, bang).trim();
    if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    addr = addr.slice(bang + 1);
  }
  addr = addr.replace(/\$/g, "").toUpperCase();
  const [a, b = a] = addr.split(":") as [string, string?];
  const cellRe = /^([A-Z]{1,3})?(\d{1,7})?$/;
  const m1 = cellRe.exec(a);
  const m2 = cellRe.exec(b as string);
  if (!m1 || !m2 || (!m1[1] && !m1[2]) || (!m2[1] && !m2[2])) return null;
  const col = (m: RegExpExecArray, end: boolean) => (m[1] ? columnIndex(m[1]) : end ? 16_383 : 0);
  const row = (m: RegExpExecArray, end: boolean) => (m[2] ? Number(m[2]) - 1 : end ? 1_048_575 : 0);
  const r1 = row(m1, false), r2 = row(m2, true), c1 = col(m1, false), c2 = col(m2, true);
  if (r1 < 0 || r2 < 0) return null;
  return { sheet, r1: Math.min(r1, r2), r2: Math.max(r1, r2), c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
}

export function readRange(w: Workbook, ref: string): { ok: boolean; content: string } {
  const p = parseRef(ref, w.activeSheet);
  if (!p) return { ok: false, content: `"${ref}" is not a range address like "Sheet1!A1:F50", "B:D" or "10:40".` };
  const sheet = w.sheets.find((s) => s.name.toLowerCase() === p.sheet.toLowerCase());
  if (!sheet) return { ok: false, content: `There is no sheet "${p.sheet}". Sheets: ${w.sheets.map((s) => s.name).join(", ")}.` };
  const out: string[] = [];
  let size = 0;
  const from = Math.max(0, p.r1 - sheet.top);
  const to = Math.min(sheet.cells.length - 1, p.r2 - sheet.top);
  for (let r = from; r <= to; r++) {
    const row = sheet.cells[r] ?? [];
    const parts: string[] = [];
    row.forEach((v, c) => {
      const col = sheet.left + c;
      if (v !== "" && col >= p.c1 && col <= p.c2) parts.push(`${columnLetter(col)}=${cellText(v)}`);
    });
    if (!parts.length) continue;
    const line = `${sheet.top + r + 1}: ${parts.join(" | ")}`;
    if (size + line.length > READ_CHARS && out.length) {
      out.push(`(Stopped before row ${sheet.top + r + 1}: read again from there.)`);
      return { ok: true, content: out.join("\n") };
    }
    out.push(line);
    size += line.length + 1;
  }
  if (p.r2 - sheet.top >= sheet.cells.length && sheet.cells.length < sheet.rows) {
    out.push(`(Rows after ${sheet.top + sheet.cells.length} were not read from the workbook.)`);
  }
  return { ok: true, content: out.length ? out.join("\n") : `The range ${ref} is empty.` };
}

export function findInWorkbook(w: Workbook, query: string): string {
  const q = query.toLocaleLowerCase();
  const hits: string[] = [];
  let total = 0;
  for (const sheet of w.sheets) {
    sheet.cells.forEach((row, r) => row.forEach((v, c) => {
      if (!v.toLocaleLowerCase().includes(q)) return;
      total++;
      if (hits.length < FIND_MAX) hits.push(`${quoteSheet(sheet.name)}!${columnLetter(sheet.left + c)}${sheet.top + r + 1}: ${cellText(v)}`);
    }));
  }
  if (!hits.length) return `No cell contains "${query}".`;
  if (total > FIND_MAX) hits.push(`(First ${FIND_MAX} of ${total} cells: search for something more specific, or read the range.)`);
  return hits.join("\n");
}

export const WORKBOOK_READ_TOOLS: Anthropic.Beta.BetaTool[] = [
  {
    name: "read_range",
    description: "Read cells of the big workbook: a range like \"Sotuv!A1:H200\", whole rows \"Sotuv!300:400\" or columns \"B:D\". " +
      "It only reads: nothing changes.",
    input_schema: { type: "object", properties: { range: { type: "string" } }, required: ["range"], additionalProperties: false },
  },
  {
    name: "find_in_workbook",
    description: "Find the cells of the workbook whose contents (values or formulas) contain a text, case ignored; returns their addresses and contents.",
    input_schema: { type: "object", properties: { text: { type: "string" } }, required: ["text"], additionalProperties: false },
  },
];

const READ_NAMES = new Set(WORKBOOK_READ_TOOLS.map((t) => t.name));
export const isWorkbookReadTool = (name: string) => READ_NAMES.has(name);

export function answerWorkbookReadTool(w: Workbook, name: string, input: unknown): { ok: boolean; content: string } {
  const x = (typeof input === "object" && input ? input : {}) as Record<string, unknown>;
  if (name === "read_range") {
    const ref = typeof x.range === "string" ? x.range.trim() : "";
    if (!ref || ref.length > 300) return { ok: false, content: "Give a range address." };
    return readRange(w, ref);
  }
  const text = typeof x.text === "string" ? x.text.trim() : "";
  if (!text || text.length > 200) return { ok: false, content: "Give a text of 1 to 200 characters to find." };
  return { ok: true, content: findInWorkbook(w, text) };
}

/** Size of the snapshot in characters, for pricing the request. */
export function workbookChars(w: Workbook): number {
  let n = 0;
  for (const s of w.sheets) for (const row of s.cells) for (const v of row) n += v.length + 1;
  return n;
}
