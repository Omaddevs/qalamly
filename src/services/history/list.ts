// The history lists: day headings, search, and the one-line preview. Plain functions without storage,
// shared with the Office 2016/2019 pane (src/legacy/history.ts, IE11).

export type DayGroup = "pinned" | "today" | "yesterday" | "week" | "month" | "older";

/** Which heading an entry goes under, by its time relative to `now` (local days). */
export function dayGroup(at: number, now: number = Date.now()): Exclude<DayGroup, "pinned"> {
  const day = (t: number) => {
    const d = new Date(t);
    return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  };
  const days = Math.round((day(now) - day(at)) / 86_400_000);
  if (days <= 0) return "today";
  if (days === 1) return "yesterday";
  if (days < 7) return "week";
  if (days < 30) return "month";
  return "older";
}

/** Entries under their headings, in order; empty headings left out. */
export function groupByDay<T>(items: readonly T[], at: (item: T) => number, pinned: (item: T) => boolean = () => false, now = Date.now()): { group: DayGroup; items: T[] }[] {
  const order: DayGroup[] = ["pinned", "today", "yesterday", "week", "month", "older"];
  return order
    .map((group) => ({ group, items: items.filter((item) => (pinned(item) ? "pinned" : dayGroup(at(item), now)) === group) }))
    .filter((g) => g.items.length > 0);
}

/** Does the entry contain every word of the query (case and Cyrillic/Latin case folded)? */
export function matchesQuery(query: string, ...texts: (string | undefined)[]): boolean {
  const words = query.toLocaleLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return true;
  const hay = texts.filter(Boolean).join("\n").toLocaleLowerCase();
  return words.every((w) => hay.indexOf(w) >= 0);
}

/** The text of a chat to search in: its title and every message. */
export const chatSearchText = (c: { title: string; messages: readonly { text: string }[] }) => [c.title, ...c.messages.map((m) => m.text)].join("\n");

/** A message's text on one line, without Markdown marks, for a list preview. */
export function plainSnippet(text: string, max = 110): string {
  const flat = text
    .replace(/```[\s\S]*?```/g, " ")
    .replace(/^\s*(#{1,6}|>>|\^\^|[-*+]|\d+[.)]|\|)\s*/gm, "")
    .replace(/[*_`|]+/g, "")
    .replace(/\s+/g, " ")
    .trim();
  return flat.length > max ? `${flat.slice(0, max - 1).replace(/\s+$/, "")}…` : flat;
}
