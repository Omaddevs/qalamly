// A snapshot of the open Excel workbook for the chat (backend/src/ai/workbook.ts reads it): every
// sheet's used range with its cells (constants as text, formulas as "=… ⇒ result"), number formats,
// tables, charts and pivot tables. Big sheets are read in chunks and cut at a cell budget.

/** Cells read from the whole workbook at most (the server takes up to 200 000). */
export const MAX_SNAPSHOT_CELLS = 150_000;
/** Cells per read: keeps each answer from Excel (on the web at most 5 MB) small. */
const CHUNK_CELLS = 20_000;
const CELL_CHARS = 2_000;

export interface SheetSnapshot {
  name: string;
  visible: boolean;
  used?: string;
  top: number;
  left: number;
  rows: number;
  columns: number;
  cells: string[][];
  formats?: Record<string, string>;
  frozen?: { rows: number; columns: number };
  merged?: string[];
  tables?: { name: string; range: string; headers: string[]; style?: string; totals?: boolean }[];
  charts?: { name: string; type: string; title?: string }[];
  pivots?: { name: string; range?: string }[];
  conditionalFormats?: number;
  protected?: boolean;
}

export interface WorkbookSnapshot {
  activeSheet: string;
  selection?: string;
  sheets: SheetSnapshot[];
  names?: { name: string; value: string }[];
}

export class ExcelUnavailableError extends Error {
  constructor() {
    super("Excel is not available");
    this.name = "ExcelUnavailableError";
  }
}

export const excelSupports = (version: string) =>
  typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("ExcelApi", version) === true;

/** 0 → A, 27 → AB. */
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

/** "AB" → 27. */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** "Sheet1!A1:B2" or "'My sheet'!A1" → the address on its sheet ("A1:B2"). */
export const localAddress = (address: string) => address.slice(address.lastIndexOf("!") + 1);

/** A number format that shows dates or times (not General, not a plain number or percent). */
export function isDateFormat(format: string): boolean {
  if (!format || format === "General") return false;
  const bare = format.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "").replace(/\\./g, "");
  return /[dy]/i.test(bare) || /h/i.test(bare) || (/m/i.test(bare) && /[s:]/i.test(bare)) || /^m+$/i.test(bare.trim());
}

const pad = (n: number) => String(n).padStart(2, "0");

/** Excel's date serial → "2025-03-15" (with " 14:30" when it has a time; a time alone → "14:30"). */
export function serialToIso(serial: number): string {
  const ms = Math.round(serial * 86_400_000);
  const d = new Date(Date.UTC(1899, 11, 30) + ms);
  const time = `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}${d.getUTCSeconds() ? `:${pad(d.getUTCSeconds())}` : ""}`;
  const hasTime = Math.abs(serial % 1) > 1e-9;
  if (serial < 1 && serial >= 0) return time;
  const date = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  return hasTime ? `${date} ${time}` : date;
}

/** A value as the AI sees it. */
export function valueText(value: unknown, format: string): string {
  if (value === null || value === undefined || value === "") return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return isDateFormat(format) ? serialToIso(value) : String(value);
  return String(value);
}

/** One cell: a constant as text, a formula as "=… ⇒ result". */
export function cellText(formula: unknown, value: unknown, format: string): string {
  const text = typeof formula === "string" && formula.startsWith("=")
    ? `${formula} ⇒ ${valueText(value, format)}`
    : valueText(value, format);
  return text.length > CELL_CHARS ? `${text.slice(0, CELL_CHARS - 1)}…` : text;
}

/** The number format most cells of each column share (at least half of the non-empty ones), General left out. */
export function columnFormats(formats: readonly (readonly string[])[], values: readonly (readonly unknown[])[], left: number): Record<string, string> {
  const out: Record<string, string> = {};
  const columns = formats[0]?.length ?? 0;
  for (let c = 0; c < columns; c++) {
    // A record, not a Map: Office 2016/2019 (IE11) shares this module and can't iterate a Map.
    const counts: Record<string, number> = Object.create(null) as Record<string, number>;
    const order: string[] = [];
    let filled = 0;
    for (let r = 0; r < formats.length; r++) {
      const v = values[r]?.[c];
      if (v === "" || v === null || v === undefined) continue;
      filled++;
      const f = formats[r]?.[c] ?? "General";
      if (f === "General") continue;
      if (!(f in counts)) order.push(f);
      counts[f] = (counts[f] ?? 0) + 1;
    }
    let best: [string, number] | null = null;
    for (const f of order) if (!best || (counts[f] as number) > best[1]) best = [f, counts[f] as number];
    if (best && best[1] * 2 >= filled) out[columnLetter(left + c)] = best[0];
  }
  return out;
}

const tryLoad = async (context: Excel.RequestContext) => {
  try {
    await context.sync();
    return true;
  } catch {
    return false;
  }
};

/** Read the workbook. Optional parts (charts, pivots, frozen panes…) are skipped where this Excel lacks them. */
export async function readWorkbook(maxCells = MAX_SNAPSHOT_CELLS): Promise<WorkbookSnapshot> {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") throw new ExcelUnavailableError();
  return Excel.run(async (context) => {
    const wb = context.workbook;
    const sheets = wb.worksheets;
    sheets.load("items/name,items/visibility");
    const active = sheets.getActiveWorksheet();
    active.load("name");
    const selection = wb.getSelectedRange();
    selection.load("address");
    const names = wb.names;
    names.load("items/name,items/value,items/visible");
    await context.sync();

    const per = sheets.items.map((ws) => {
      const used = ws.getUsedRangeOrNullObject(true);
      used.load("address,rowIndex,columnIndex,rowCount,columnCount");
      ws.protection.load("protected");
      const tables = ws.tables;
      tables.load("items/name,items/style,items/showTotals");
      const charts = ws.charts;
      charts.load("items/name,items/chartType");
      return { ws, used, tables, charts };
    });
    await context.sync();

    // Extras, each guarded: a failing one must not cost the snapshot.
    const charts = per.map((p) => p.charts.items.map((c) => {
      const title = c.title;
      title.load("text");
      return { c, title };
    }));
    const titlesOk = await tryLoad(context);
    const pivots = excelSupports("1.8") ? per.map((p) => {
      const coll = p.ws.pivotTables;
      coll.load("items/name");
      return coll;
    }) : null;
    const pivotsOk = pivots ? await tryLoad(context) : false;
    const frozen = excelSupports("1.7") ? per.map((p) => {
      const loc = p.ws.freezePanes.getLocationOrNullObject();
      loc.load("address,rowCount,columnCount");
      return loc;
    }) : null;
    const frozenOk = frozen ? await tryLoad(context) : false;
    const tableInfo = per.map((p) => p.tables.items.map((t) => {
      const range = t.getRange();
      range.load("address");
      const header = t.getHeaderRowRange();
      header.load("values");
      return { t, range, header };
    }));
    const tablesOk = await tryLoad(context);
    const merged = excelSupports("1.13") ? per.map((p) => {
      if (p.used.isNullObject) return null;
      const areas = p.used.getMergedAreasOrNullObject();
      areas.load("address");
      return areas;
    }) : null;
    const mergedOk = merged ? await tryLoad(context) : false;
    const cfCounts = excelSupports("1.6") ? per.map((p) => (p.used.isNullObject ? null : p.used.conditionalFormats.getCount())) : null;
    const cfOk = cfCounts ? await tryLoad(context) : false;

    // Cells: the active sheet first, so the budget goes to it.
    let budget = maxCells;
    const order = per.map((_, i) => i).sort((a, b) =>
      Number(per[b]?.ws.name === active.name) - Number(per[a]?.ws.name === active.name));
    const cells: string[][][] = per.map(() => []);
    const formats: (Record<string, string> | undefined)[] = per.map(() => undefined);
    for (const i of order) {
      const { ws, used } = per[i] as (typeof per)[number];
      if (used.isNullObject || budget <= 0) continue;
      const cols = used.columnCount;
      const rows = Math.min(used.rowCount, Math.floor(budget / Math.max(1, cols)));
      budget -= rows * cols;
      const step = Math.max(1, Math.floor(CHUNK_CELLS / Math.max(1, cols)));
      const allFormats: string[][] = [];
      const allValues: unknown[][] = [];
      for (let r = 0; r < rows; r += step) {
        const n = Math.min(step, rows - r);
        const part = ws.getRangeByIndexes(used.rowIndex + r, used.columnIndex, n, cols);
        part.load("formulas,values,numberFormat");
        await context.sync();
        part.values.forEach((row, k) => {
          const f = part.formulas[k] ?? [];
          const nf = part.numberFormat[k] ?? [];
          const line = row.map((v, c) => cellText(f[c], v, String(nf[c] ?? "General")));
          // Trailing empty cells carry nothing.
          let end = line.length;
          while (end > 0 && line[end - 1] === "") end--;
          (cells[i] as string[][]).push(line.slice(0, end));
          allFormats.push(nf.map(String));
          allValues.push(row);
        });
      }
      formats[i] = columnFormats(allFormats, allValues, used.columnIndex);
    }

    const out: WorkbookSnapshot = {
      activeSheet: active.name,
      selection: selection.address,
      sheets: per.map((p, i) => {
        const s: SheetSnapshot = {
          name: p.ws.name,
          visible: p.ws.visibility === "Visible",
          top: p.used.isNullObject ? 0 : p.used.rowIndex,
          left: p.used.isNullObject ? 0 : p.used.columnIndex,
          rows: p.used.isNullObject ? 0 : p.used.rowCount,
          columns: p.used.isNullObject ? 0 : p.used.columnCount,
          cells: cells[i] ?? [],
        };
        if (!p.used.isNullObject) s.used = localAddress(p.used.address);
        if (p.ws.protection.protected) s.protected = true;
        const f = formats[i];
        if (f && Object.keys(f).length) s.formats = f;
        const loc = frozenOk ? frozen?.[i] : undefined;
        if (loc && !loc.isNullObject) {
          s.frozen = { rows: loc.rowCount >= 1_048_576 ? 0 : loc.rowCount, columns: loc.columnCount >= 16_384 ? 0 : loc.columnCount };
        }
        const m = mergedOk ? merged?.[i] : null;
        if (m && !m.isNullObject && m.address) s.merged = m.address.split(",").map(localAddress).slice(0, 500);
        if (tablesOk && tableInfo[i]?.length) {
          s.tables = (tableInfo[i] ?? []).map(({ t, range, header }) => ({
            name: t.name, range: localAddress(range.address), headers: (header.values[0] ?? []).map(String),
            style: t.style || undefined, totals: t.showTotals || undefined,
          }));
        }
        if (charts[i]?.length) {
          s.charts = (charts[i] ?? []).map(({ c, title }) => ({ name: c.name, type: String(c.chartType), title: titlesOk && title.text ? title.text : undefined }));
        }
        const pv = pivotsOk ? pivots?.[i] : null;
        if (pv?.items.length) s.pivots = pv.items.map((x) => ({ name: x.name }));
        const cf = cfOk ? cfCounts?.[i] : null;
        if (cf && cf.value > 0) s.conditionalFormats = cf.value;
        return s;
      }),
    };
    const visibleNames = names.items.filter((n) => n.visible).map((n) => ({ name: n.name, value: String(n.value).slice(0, 1_000) }));
    if (visibleNames.length) out.names = visibleNames.slice(0, 1_000);
    return out;
  });
}
