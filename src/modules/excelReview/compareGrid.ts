// Cell-by-cell differences between two sheets (or a sheet and a file), by position from A1.

import { columnName } from "../../services/office/excelReview";

export interface CellDiff {
  address: string;
  a: string;
  b: string;
}

/** A number written with spaces, a decimal comma or a percent sign, as a number; otherwise null. */
function asNumber(s: string): number | null {
  const t = s.replace(/[\s ]/g, "").replace(/%$/, "");
  if (!/^[-+]?\d+(?:[.,]\d+)?$/.test(t)) return null;
  const n = Number(t.replace(",", "."));
  return Number.isFinite(n) ? (s.trim().endsWith("%") ? n / 100 : n) : null;
}

/** Two cells hold the same value: the same text (spacing aside), or the same number however it is written. */
export function sameCell(a: string, b: string): boolean {
  const x = a.trim();
  const y = b.trim();
  if (x === y) return true;
  const nx = asNumber(x);
  const ny = asNumber(y);
  return nx !== null && ny !== null && Math.abs(nx - ny) < 1e-9 * Math.max(1, Math.abs(nx));
}

/** Every cell where the two grids differ, row by row. */
export function diffGrids(a: readonly (readonly string[])[], b: readonly (readonly string[])[]): CellDiff[] {
  const out: CellDiff[] = [];
  const rows = Math.max(a.length, b.length);
  for (let r = 0; r < rows; r++) {
    const ra = a[r] ?? [];
    const rb = b[r] ?? [];
    const cols = Math.max(ra.length, rb.length);
    for (let c = 0; c < cols; c++) {
      const x = ra[c] ?? "";
      const y = rb[c] ?? "";
      if (!sameCell(x, y)) out.push({ address: `${columnName(c)}${r + 1}`, a: x, b: y });
    }
  }
  return out;
}

/** A grid as tab-separated text (for AI), cut at `max` characters. */
export function gridText(grid: readonly (readonly string[])[], max = 110_000): string {
  const text = grid.map((r) => r.join("\t").replace(/\s+$/, "")).join("\n").replace(/\n+$/, "");
  return text.length > max ? `${text.slice(0, max)}\n…` : text;
}
