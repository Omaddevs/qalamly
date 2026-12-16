// Office host detection. Every other Office.js service builds on this:
// never assume Word on Windows, Mac and the web support the same API sets.

export const WORD_API_VERSIONS = [
  "1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9",
] as const;

export interface HostInfo {
  inOffice: boolean;
  host: string | null;
  platform: string | null;
  version: string | null;
  /** Highest contiguous WordApi requirement set supported, e.g. "1.5". */
  wordApi: string | null;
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

/** Resolves once Office.js is initialised. Outside Office (plain browser) it resolves with inOffice=false. */
export async function initOffice(timeoutMs = 10_000): Promise<HostInfo> {
  const notInOffice: HostInfo = { inOffice: false, host: null, platform: null, version: null, wordApi: null };
  if (typeof Office === "undefined" || typeof Office.onReady !== "function") return notInOffice;

  const info = await Promise.race([
    Office.onReady(),
    new Promise<null>((resolve) => setTimeout(() => resolve(null), timeoutMs)),
  ]);
  if (!info || !info.host) return notInOffice;

  const diagnostics = Office.context?.diagnostics;
  return {
    inOffice: true,
    host: String(info.host),
    platform: info.platform ? String(info.platform) : null,
    version: diagnostics?.version ?? null,
    wordApi: highestContiguousVersion(WORD_API_VERSIONS, isWordApiSupported),
  };
}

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
