// What the lite pane's build puts in place of src/services/office/excelCells and excelWorkbook for
// the Excel templates (src/modules/excelKit/excelTemplates.ts), which need only these two helpers:
// the real modules are async and use Unicode regular expressions that IE11 can't run.

/** A sheet name as a reference needs it: quoted when it has spaces or signs, or looks like a cell. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*$/.test(name) && !/^[A-Z]{1,3}\d+$/i.test(name) ? name : "'" + name.replace(/'/g, "''") + "'";
}

/** 0 → A, 26 → AA. */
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
