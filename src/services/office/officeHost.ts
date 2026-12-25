// Office host detection. Every other Office.js service builds on this:
// never assume Word on Windows, Mac and the web support the same API sets.

export const WORD_API_VERSIONS = [
  "1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9",
] as const;

export const EXCEL_API_VERSIONS = [
  "1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10", "1.11", "1.12", "1.13", "1.14", "1.15", "1.16", "1.17",
] as const;

export const POWERPOINT_API_VERSIONS = [
  "1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10",
] as const;

/** Which Office app the add-in runs in. */
export type OfficeApp = "word" | "excel" | "powerpoint" | "other";

export interface HostInfo {
  inOffice: boolean;
  /** The app: Word, Excel or another; null outside Office. */
  app: OfficeApp | null;
  host: string | null;
  platform: string | null;
  version: string | null;
  /** Highest contiguous WordApi requirement set supported, e.g. "1.5". */
  wordApi: string | null;
  /** Highest contiguous ExcelApi requirement set supported, e.g. "1.12" (in Excel). */
  excelApi: string | null;
  /** Highest contiguous PowerPointApi requirement set supported, e.g. "1.8" (in PowerPoint). */
  pptApi?: string | null;
}

/** Highest version for which every version up to it is supported. Pure, so it is unit-testable. */
export function highestContiguousVersion(
  versions: readonly string[],
  isSupported: (version: string) => boolean,
): string | null {
  let highest: string | null = null;
  for (const v of versions) {
    if (!isSupported(v)) break;
    highest = v;
  }
  return highest;
}

export function isWordApiSupported(version: string): boolean {
  return typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("WordApi", version) === true;
}

export function isExcelApiSupported(version: string): boolean {
  return typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("ExcelApi", version) === true;
}

export function isPowerPointApiSupported(version: string): boolean {
  return typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("PowerPointApi", version) === true;
}

/** Office.HostType value ("Word", "Excel", "PowerPoint"…) → the app. */
export function appOf(host: string | null): OfficeApp | null {
  if (!host) return null;
  return host === "Word" ? "word" : host === "Excel" ? "excel" : host === "PowerPoint" ? "powerpoint" : "other";
}

/** Resolves once Office.js is initialised. Outside Office (plain browser) it resolves with inOffice=false. */
export async function initOffice(timeoutMs = 10_000): Promise<HostInfo> {
  const notInOffice: HostInfo = { inOffice: false, app: null, host: null, platform: null, version: null, wordApi: null, excelApi: null };
  if (typeof Office === "undefined" || typeof Office.onReady !== "function") return notInOffice;

  const info = await Promise.race([
    Office.onReady(),
    new Promise<null>((resolve) => setTimeout(() => resolve(null), timeoutMs)),
  ]);
  if (!info || !info.host) return notInOffice;

  const diagnostics = Office.context?.diagnostics;
  const app = appOf(String(info.host));
  return {
    inOffice: true,
    app,
    host: String(info.host),
    platform: info.platform ? String(info.platform) : null,
    version: diagnostics?.version ?? null,
    wordApi: app === "word" ? highestContiguousVersion(WORD_API_VERSIONS, isWordApiSupported) : null,
    excelApi: app === "excel" ? highestContiguousVersion(EXCEL_API_VERSIONS, isExcelApiSupported) : null,
    pptApi: app === "powerpoint" ? highestContiguousVersion(POWERPOINT_API_VERSIONS, isPowerPointApiSupported) : null,
  };
}

/**
 * The PowerPoint add-in's minimum: 1.3 adds slides from the template's own layouts, 1.4 tells each
 * shape's type, place and size and formats text (Microsoft 365, PowerPoint 2021+ and the web). Newer
 * sets add pictures inside shapes and tables (1.8) and indent levels (1.10), each used where present.
 */
export const MIN_PPT_API = "1.4";

/** The Excel add-in's minimum Excel API requirement set (see manifest.excel.xml). */
export const MIN_EXCEL_API = "1.7";

/** The add-in's minimum Word API requirement set (see manifest.xml). */
export const MIN_WORD_API = "1.3";

/** True when a requirement-set version such as "1.9" is at least `min` ("1.3"). Compares numerically, so 1.10 > 1.9. */
export function meetsVersion(version: string | null, min: string = MIN_WORD_API): boolean {
  if (!version) return false;
  const a = version.split(".").map(Number);
  const b = min.split(".").map(Number);
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const x = a[i] ?? 0;
    const y = b[i] ?? 0;
    if (Number.isNaN(x)) return false;
    if (x !== y) return x > y;
  }
  return true;
}

/**
 * Word for Mac: its task pane (WKWebView) does not save files from a download link, so a
 * download button there would do nothing. Word on Windows and on the web save them.
 */
export function isWordForMac(): boolean {
  return typeof Office !== "undefined" && String(Office.context?.platform ?? "") === "Mac";
}
