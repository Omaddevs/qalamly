// What mail merge does with files in the browser (unzipped with the browser's own streams): read an
// .xlsx file's first sheet, and fill a .docx once per row. The work itself is table.ts and merge.ts,
// shared with the Office 2016/2019 pane.

import { unzip } from "../chat/attachments";
import { mergePackage } from "./merge";
import { toTable, xlsxPartWanted, xlsxRowsOf, type Table } from "./table";

/** The first sheet of an .xlsx workbook, row by row from A1, empty rows and cells kept in place. */
export async function xlsxRows(bytes: Uint8Array): Promise<string[][]> {
  const files = await unzip(bytes, xlsxPartWanted);
  const parts: Record<string, string> = {};
  for (const [name, data] of files) parts[name] = new TextDecoder().decode(data);
  return xlsxRowsOf(parts);
}

/** The first sheet of an .xlsx workbook. Dates come out as dd.mm.yyyy, numbers as Excel stores them. */
export async function parseXlsx(bytes: Uint8Array): Promise<Table> {
  return toTable(await xlsxRows(bytes));
}


/** A .docx with its body repeated and filled once per row. */
export async function mergeDocx(template: Uint8Array, rows: readonly ((field: string) => string | undefined)[]): Promise<Uint8Array> {
  const files = await unzip(template, () => true);
  return mergePackage([...files], rows);
}
