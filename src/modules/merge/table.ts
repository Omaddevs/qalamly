// The rows of a mail merge: from an Excel workbook (.xlsx, first sheet), a CSV file or a table
// pasted from Excel (tab-separated). The first row holds the column names.

import { unzip } from "../chat/attachments";

export interface Table {
  columns: string[];
  rows: string[][];
}

const decodeXml = (s: string) => s
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
  .replace(/&amp;/g, "&");

/** Rows of text to a table: blank rows dropped, every row as wide as the header, names made unique. */
export function toTable(raw: string[][]): Table {
  const rows = raw.map((r) => r.map((c) => c.trim())).filter((r) => r.some((c) => c));
  const head = rows.shift() ?? [];
  const width = Math.max(head.length, ...rows.map((r) => r.length));
  const seen = new Map<string, number>();
  const columns = Array.from({ length: width }, (_, i) => {
    const base = head[i] || `${i + 1}`;
    const n = (seen.get(base) ?? 0) + 1;
    seen.set(base, n);
    return n > 1 ? `${base} ${n}` : base;
  });
  return { columns, rows: rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? "")) };
}

/** CSV or tab-separated text (quotes as in Excel's CSV); the separator is guessed from the first line. */
export function parseDelimited(text: string): Table {
  return toTable(delimitedRows(text));
}

/** The cells of CSV or tab-separated text, row by row, as written (no header taken, nothing dropped). */
export function delimitedRows(text: string): string[][] {
  const src = text.replace(/^﻿/, "").replace(/\r\n?/g, "\n");
  const first = src.split("\n", 1)[0] ?? "";
  const sep = ["\t", ";", ","].map((c) => [c, first.split(c).length] as const).sort((a, b) => b[1] - a[1])[0]?.[0] ?? ",";
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i] as string;
    if (quoted) {
      if (ch === '"' && src[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"' && !cell) quoted = true;
    else if (ch === sep) { row.push(cell); cell = ""; }
    else if (ch === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; }
    else cell += ch;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows;
}

/** "B12" → column 1 (from 0). */
const columnOf = (ref: string) => {
  let n = 0;
  for (const ch of ref.replace(/\d+$/, "")) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
};

const BUILTIN_DATE = new Set([14, 15, 16, 17, 22, 27, 30, 36, 50, 57]);
const pad = (n: number) => String(n).padStart(2, "0");
/** An Excel date number as dd.mm.yyyy (with the time when there is one). */
export function excelDate(serial: number): string {
  const ms = Math.round((serial - 25569) * 86400_000);
  const d = new Date(ms);
  const date = `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`;
  const time = d.getUTCHours() || d.getUTCMinutes() ? ` ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}` : "";
  return date + time;
}

/** The first sheet of an .xlsx workbook. Dates come out as dd.mm.yyyy, numbers as Excel stores them. */
export async function parseXlsx(bytes: Uint8Array): Promise<Table> {
  return toTable(await xlsxRows(bytes));
}

/** The first sheet of an .xlsx workbook, row by row from A1, empty rows and cells kept in place. */
export async function xlsxRows(bytes: Uint8Array): Promise<string[][]> {
  const files = await unzip(bytes, (n) => n === "xl/workbook.xml" || n === "xl/_rels/workbook.xml.rels" || n === "xl/sharedStrings.xml" || n === "xl/styles.xml" || n.startsWith("xl/worksheets/sheet"));
  const text = (n: string) => (files.has(n) ? new TextDecoder().decode(files.get(n)) : "");
  // The first sheet in the workbook's order.
  const wb = text("xl/workbook.xml");
  const rels = text("xl/_rels/workbook.xml.rels");
  const rid = /<sheet\b[^>]*\br:id="([^"]+)"/.exec(wb)?.[1];
  const target = rid ? new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`<Relationship\\b[^>]*Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)?.[1] : undefined;
  const sheetName = target ? `xl/${target.replace(/^\/?xl\//, "")}` : [...files.keys()].filter((n) => n.startsWith("xl/worksheets/sheet")).sort()[0];
  const sheet = sheetName ? text(sheetName) : "";
  if (!sheet) throw new Error("no sheet");

  const shared = [...text("xl/sharedStrings.xml").matchAll(/<si>([\s\S]*?)<\/si>/g)]
    .map((m) => [...(m[1] as string).matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => decodeXml(t[1] as string)).join(""));
  // Which cell styles show dates.
  const styles = text("xl/styles.xml");
  const custom = new Map([...styles.matchAll(/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g)].map((m) => [Number(m[1]), decodeXml(m[2] as string)]));
  const xfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? "";
  const dateStyle = [...xfs.matchAll(/<xf\b[^>]*?(?:\/>|>)/g)].map((m) => {
    const id = Number(/numFmtId="(\d+)"/.exec(m[0])?.[1] ?? 0);
    const code = custom.get(id)?.replace(/"[^"]*"|\[[^\]]*\]/g, "") ?? "";
    return BUILTIN_DATE.has(id) || /[dy]/i.test(code);
  });

  const rows: string[][] = [];
  for (const r of sheet.matchAll(/<row\b[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const row: string[] = [];
    let next = 0;
    for (const c of (r[1] ?? "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = c[1] ?? "";
      const inner = c[2] ?? "";
      const ref = /\br="([A-Z]+\d+)"/.exec(attrs)?.[1];
      const col = ref ? columnOf(ref) : next;
      next = col + 1;
      const type = /\bt="([^"]+)"/.exec(attrs)?.[1];
      const v = /<v>([^<]*)<\/v>/.exec(inner)?.[1];
      let value = "";
      if (type === "s") value = shared[Number(v)] ?? "";
      else if (type === "inlineStr") value = [...inner.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => decodeXml(t[1] as string)).join("");
      else if (type === "b") value = v === "1" ? "TRUE" : "FALSE";
      else if (v !== undefined) {
        const style = Number(/\bs="(\d+)"/.exec(attrs)?.[1] ?? 0);
        value = type !== "str" && type !== "e" && dateStyle[style] && !Number.isNaN(Number(v)) ? excelDate(Number(v)) : decodeXml(v);
      }
      row[col] = value;
    }
    const at = Number(/\br="(\d+)"/.exec(r[0])?.[1] ?? rows.length + 1) - 1;
    while (rows.length < at) rows.push([]);
    rows.push(Array.from(row, (x) => x ?? ""));
  }
  return rows;
}
