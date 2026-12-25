// The pure side of building slides: what the template's boxes are and how much text fits in them,
// how a slot's text becomes PowerPoint paragraphs (bullets, sub-bullets, bold terms), and how a
// picture is cut to a box. No Office.js here, so all of it is unit-tested.

/** Mirrors backend/src/ai/slides.ts. */
export type SlotKind = "title" | "subtitle" | "body" | "text" | "picture" | "table";

export interface Slot {
  key: string;
  kind: SlotKind;
  w: number;
  h: number;
  font?: number;
  chars: number;
  lines: number;
  sample?: string;
}

export interface TemplateDesc {
  width: number;
  height: number;
  layouts: { key: string; name: string; type?: string; slots: Slot[] }[];
  samples: { key: string; layout?: string; slots: Slot[] }[];
}

export type SlideRole =
  | "title" | "outline" | "section" | "intro" | "content" | "comparison" | "table" | "picture" | "quote" | "conclusion" | "references" | "thanks";

export interface DeckFill {
  slot: string;
  text: string | null;
  table: { header: string[]; rows: string[][] } | null;
  image: string | null;
}

export interface DeckSlide {
  use: string;
  role: SlideRole;
  fills: DeckFill[];
  notes: string;
}

export interface Deck {
  title: string;
  slides: DeckSlide[];
}

// ── Boxes ────────────────────────────────────────────────────────────────────

/** Font size assumed where the box does not say. */
export const DEFAULT_FONT: Record<SlotKind, number> = { title: 36, subtitle: 20, body: 20, text: 16, picture: 0, table: 14 };

/**
 * About how much text fits in a box: an average character is about half the font size wide, a line
 * 1.2 times its height; the box's inner margins (7.2 pt left and right, 3.6 pt top and bottom) and,
 * in a body, the bullet indent take room.
 */
export function estimateRoom(kind: SlotKind, w: number, h: number, font = DEFAULT_FONT[kind]): { chars: number; lines: number } {
  if (kind === "picture" || kind === "table" || !font) return { chars: 0, lines: 0 };
  const innerW = Math.max(0, w - 14.4 - (kind === "body" ? font * 1.2 : 0));
  const innerH = Math.max(0, h - 7.2);
  const perLine = Math.max(1, Math.floor(innerW / (font * 0.5)));
  const lines = Math.max(1, Math.floor(innerH / (font * 1.2)));
  return { chars: perLine * lines, lines };
}

/** PowerPoint's placeholder type (PowerPointApi 1.8) as a slot; null for what the add-in leaves alone. */
export function kindOfPlaceholder(type: string | null | undefined): SlotKind | null {
  switch (type) {
    case "Title": case "CenterTitle": case "VerticalTitle": return "title";
    case "Subtitle": return "subtitle";
    case "Body": case "Content": case "VerticalBody": case "VerticalContent": case "Object": return "body";
    case "Picture": case "OnlineImage": case "Bitmap": return "picture";
    case "Table": return "table";
    default: return null; // Date, Footer, SlideNumber, Header, Chart, SmartArt, Media, ClipArt…
  }
}

// Placeholder names as PowerPoint writes them in English, Russian and Uzbek ("Title 1", "Заголовок 1"…).
const NAME_KINDS: [RegExp, SlotKind | null][] = [
  [/date|дата|sana|footer|нижний колонтитул|колонтитул|altbilgi|slide number|номер слайда|slayd raqami|header/i, null],
  [/subtitle|подзаголовок|sarlavha osti|kichik sarlavha/i, "subtitle"],
  [/title|заголовок|sarlavha/i, "title"],
  [/picture|image|рисунок|изображение|rasm/i, "picture"],
  [/table|таблица|jadval/i, "table"],
  [/chart|diagram|диаграмма|smartart|media|медиа|clip/i, null],
  [/content|text|body|object|объект|текст|содержимое|matn|tarkib|obyekt/i, "body"],
];

/** A placeholder's kind from its name, where PowerPoint does not say its type (before PowerPointApi 1.8). */
export function kindOfPlaceholderName(name: string): SlotKind | null | undefined {
  for (const [re, kind] of NAME_KINDS) if (re.test(name)) return kind;
  return undefined;
}

// ── Text ─────────────────────────────────────────────────────────────────────

export interface Paragraph {
  text: string;
  /** 0 for a bullet or line, 1 for a sub-bullet. */
  level: 0 | 1;
  bullet: boolean;
  /** Bold parts as [start, length] inside the paragraph's text. */
  bold: [number, number][];
}

const BULLET = /^(\s*)[-•*–]\s+/;

/** One line of slot text: its bullet and level, its text without the ** marks and where those were. */
function parseLine(line: string, plain: boolean): Paragraph {
  const m = BULLET.exec(line);
  const level: 0 | 1 = m && (m[1] ?? "").replace(/\t/g, "  ").length >= 2 ? 1 : 0;
  let rest = m ? line.slice(m[0].length) : line.trim();
  rest = rest.trim();
  const bold: [number, number][] = [];
  let text = "";
  const parts = rest.split("**");
  // Odd parts are between ** marks. With an odd number of marks the last one has no pair: the text
  // after it stays plain. Single * (italic marks) are dropped.
  const paired = (i: number) => i % 2 === 1 && (parts.length % 2 === 1 || i < parts.length - 1);
  parts.forEach((part, i) => {
    const clean = part.replace(/\*/g, "");
    if (paired(i) && clean) bold.push([text.length, clean.length]);
    text += clean;
  });
  return { text, level: plain ? 0 : level, bullet: !plain && !!m, bold };
}

/**
 * Slot text as paragraphs. Titles and subtitles take no bullets. Blank lines are dropped (a slide's
 * paragraph spacing comes from the template).
 */
export function parseSlotText(text: string, kind: SlotKind): Paragraph[] {
  const plain = kind === "title" || kind === "subtitle";
  return text.replace(/\r\n?/g, "\n").split("\n")
    .filter((l) => l.trim())
    .map((l) => parseLine(l, plain))
    .filter((p) => p.text);
}

export interface JoinedText {
  text: string;
  /** Each paragraph's place in the joined text. */
  paragraphs: { start: number; length: number; level: 0 | 1; bullet: boolean }[];
  bold: [number, number][];
}

/** Paragraphs as one text for PowerPoint ("\n" between them, one character each) with the offsets to format. */
export function joinParagraphs(list: readonly Paragraph[]): JoinedText {
  let text = "";
  const paragraphs: JoinedText["paragraphs"] = [];
  const bold: [number, number][] = [];
  list.forEach((p, i) => {
    if (i) text += "\n";
    const start = text.length;
    paragraphs.push({ start, length: p.text.length, level: p.level, bullet: p.bullet });
    for (const [s, l] of p.bold) bold.push([start + s, l]);
    text += p.text;
  });
  return { text, paragraphs, bold };
}

/**
 * Without indent levels (before PowerPointApi 1.10) a sub-bullet would look like a bullet: it is
 * written under its bullet with a dash instead.
 */
export function flattenLevels(list: readonly Paragraph[]): Paragraph[] {
  return list.map((p) => (p.level ? { ...p, level: 0, text: `– ${p.text}`, bold: p.bold.map(([s, l]) => [s + 2, l] as [number, number]) } : p));
}

/** A table as lines for a text box, where tables cannot be added (before PowerPointApi 1.8). */
export function tableAsText(t: { header: string[]; rows: string[][] }): string {
  return t.rows.map((r) => {
    const [first, ...rest] = r;
    const pairs = rest.map((v, i) => (t.header[i + 1] ? `${t.header[i + 1]}: ${v}` : v)).filter((s) => s.trim());
    return `- **${first ?? ""}** — ${pairs.join("; ")}`;
  }).join("\n");
}

/** A font size for a table that fits its rows in the box, between 10 and 18 pt. */
export function tableFont(rows: number, h: number): number {
  return Math.max(10, Math.min(18, Math.floor(h / ((rows + 1) * 2.1))));
}

/** Does this text likely overflow its box? Then the box shrinks text to fit. */
export function overflows(paragraphs: readonly Paragraph[], slot: Pick<Slot, "chars" | "lines">): boolean {
  if (!slot.chars) return false;
  const chars = paragraphs.reduce((n, p) => n + p.text.length + (p.level ? 6 : 0), 0);
  const perLine = Math.max(1, slot.chars / Math.max(1, slot.lines));
  const lines = paragraphs.reduce((n, p) => n + Math.max(1, Math.ceil((p.text.length + (p.level ? 6 : 0)) / perLine)), 0);
  return chars > slot.chars * 0.9 || lines > slot.lines;
}

// ── Pictures ─────────────────────────────────────────────────────────────────

/**
 * The part of a w×h picture that fills a box of the given shape without stretching: centred across,
 * a little above centre down (faces and tops of buildings tend to be there).
 */
export function coverCrop(w: number, h: number, boxW: number, boxH: number): { sx: number; sy: number; sw: number; sh: number } {
  const want = boxW / boxH;
  if (!(want > 0) || !(w > 0) || !(h > 0)) return { sx: 0, sy: 0, sw: w, sh: h };
  if (w / h > want) {
    const sw = Math.round(h * want);
    return { sx: Math.round((w - sw) / 2), sy: 0, sw, sh: h };
  }
  const sh = Math.round(w / want);
  return { sx: 0, sy: Math.round((h - sh) * 0.4), sw: w, sh };
}

/** The credit for a picture, as written in its alternative text and in the list of picture credits. */
export function creditLine(p: { title: string; author: string; license: string }): string {
  return [p.title, p.author, p.license, "Wikimedia Commons"].filter(Boolean).join(" · ");
}
