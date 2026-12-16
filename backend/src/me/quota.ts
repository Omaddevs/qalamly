// Daily AI allowance per user (UTC days), counted in units: each kind of request costs what it
// roughly costs us, so one long template section weighs more than a short translation.
// A request takes its units before the AI is called, atomically, so parallel requests can't go
// over the limit; tokens are added afterwards.

import type { Db } from "../db.js";
import { AppError } from "../errors.js";
import { currentPlan, type UserRow } from "../auth/users.js";
import type { AppSettings } from "../settings.js";

/** What a request is, for pricing it. */
export type AiKind = "translate" | "write" | "chat" | "templatePlan" | "templateWrite" | "spellcheck" | "scan" | "compare";

/** Units each kind of request takes from the daily allowance, before size is counted. */
export const COST: Record<AiKind, number> = {
  translate: 1,
  write: 1,
  chat: 2,
  templatePlan: 1,
  templateWrite: 3,
  spellcheck: 1,
  scan: 2,
  compare: 2,
};

/** How size adds to the price of chat and translation. */
export const SIZE = {
  /** Chat: +1 unit for each full block of this many characters (messages, text files, document). */
  chatChars: 10_000,
  /** Chat: a long document counts up to this many characters (the AI reads only the parts it needs). */
  documentChars: 100_000,
  /** Chat: +1 unit for each image. */
  image: 1,
  /** Chat: +1 unit for each started block of this many base64 characters of PDF (about 750 KB). */
  pdfDataChars: 1_000_000,
  /** Translation: 1 unit for each started block of this many characters. */
  translateChars: 2_000,
  /** Spelling check: 1 unit for each started block of this many characters. */
  spellcheckChars: 4_000,
  /** No single request costs more than this, so one big request never needs a whole day. */
  maxUnits: 30,
} as const;

interface ChatSize {
  messages: { text: string; attachments?: ({ kind: "image" | "pdf"; data: string } | { kind: "text"; text: string })[] }[];
  document?: string;
  selection?: string;
  /** Characters of an Excel workbook snapshot: counted like a document. */
  workbookChars?: number;
}

/** Units for a chat request. The whole conversation is sent each turn, so long ones cost more. */
export function chatCost(body: ChatSize): number {
  let chars = Math.min((body.document?.length ?? 0) + (body.workbookChars ?? 0), SIZE.documentChars) + (body.selection?.length ?? 0);
  let files = 0;
  for (const m of body.messages) {
    chars += m.text.length;
    for (const a of m.attachments ?? []) {
      if (a.kind === "text") chars += a.text.length;
      else if (a.kind === "image") files += SIZE.image;
      else files += Math.ceil(a.data.length / SIZE.pdfDataChars);
    }
  }
  return Math.min(SIZE.maxUnits, COST.chat + Math.floor(chars / SIZE.chatChars) + files);
}

/** Units for turning these files into a document: like chat, each image and each block of PDF adds. */
export function scanCost(files: { kind: "image" | "pdf"; data: string }[]): number {
  const extra = files.reduce((n, f) => n + (f.kind === "image" ? SIZE.image : Math.ceil(f.data.length / SIZE.pdfDataChars)), 0);
  return Math.min(SIZE.maxUnits, COST.scan + extra);
}

/** Units for comparing two versions: like chat, by their text and files. */
export function compareCost(sides: ({ kind: "image" | "pdf"; data: string } | { kind: "text"; text: string })[]): number {
  let chars = 0;
  let files = 0;
  for (const s of sides) {
    if (s.kind === "text") chars += s.text.length;
    else files += s.kind === "image" ? SIZE.image : Math.ceil(s.data.length / SIZE.pdfDataChars);
  }
  return Math.min(SIZE.maxUnits, COST.compare + Math.floor(chars / SIZE.chatChars) + files);
}

/** Units for checking the spelling of these paragraphs. */
export function spellcheckCost(texts: string[]): number {
  const chars = texts.reduce((n, t) => n + t.length, 0);
  return Math.min(SIZE.maxUnits, Math.max(COST.spellcheck, Math.ceil(chars / SIZE.spellcheckChars)));
}

/** Units for translating these texts. */
export function translateCost(texts: string[]): number {
  const chars = texts.reduce((n, t) => n + t.length, 0);
  return Math.min(SIZE.maxUnits, Math.max(COST.translate, Math.ceil(chars / SIZE.translateChars)));
}

export interface QuotaState {
  day: string;
  /** Units used today. */
  used: number;
  limit: number;
  remaining: number;
  /** AI requests made today, whatever their weight. */
  requests: number;
  resetsAt: string;
  cost: Record<AiKind, number>;
}

const today = () => new Date().toISOString().slice(0, 10);
const tomorrowIso = () => {
  const d = new Date();
  d.setUTCHours(24, 0, 0, 0);
  return d.toISOString();
};

export class Quota {
  constructor(private readonly db: Db, private readonly settings: AppSettings) {}

  /** The user's own limit set by the admin, else the plan's (admin settings, else the environment). */
  limitFor(user: Pick<UserRow, "plan" | "plan_expires_at"> & Partial<Pick<UserRow, "daily_units">>): number {
    if (user.daily_units != null) return user.daily_units;
    const limits = this.settings.limits();
    return currentPlan(user) === "free" ? limits.free : limits.pro;
  }

  /** Today's usage starts again from zero (admin). */
  resetToday(userId: string): void {
    this.db.prepare("UPDATE usage SET units = 0 WHERE user_id = ? AND day = ?").run(userId, today());
  }

  state(user: UserRow): QuotaState {
    const day = today();
    const row = this.db.prepare("SELECT requests, units FROM usage WHERE user_id = ? AND day = ?")
      .get(user.id, day) as { requests: number; units: number } | undefined;
    const used = row?.units ?? 0;
    const limit = this.limitFor(user);
    return {
      day, used, limit, remaining: Math.max(0, limit - used), requests: row?.requests ?? 0,
      resetsAt: tomorrowIso(), cost: COST,
    };
  }

  /** Take the request's units (COST[kind], or chatCost / translateCost) from today's allowance, or throw QUOTA_EXCEEDED. */
  take(user: UserRow, cost: number): void {
    const limit = this.limitFor(user);
    const day = today();
    this.db.prepare("INSERT OR IGNORE INTO usage (user_id, day) VALUES (?, ?)").run(user.id, day);
    const res = this.db.prepare(
      "UPDATE usage SET requests = requests + 1, units = units + ? WHERE user_id = ? AND day = ? AND units + ? <= ?",
    ).run(cost, user.id, day, cost, limit);
    if (Number(res.changes) === 0) throw new AppError("QUOTA_EXCEEDED", 429, { limit });
  }

  /** Give the units back when the AI call failed through no fault of the user. */
  refund(user: UserRow, cost: number): void {
    this.db.prepare(
      "UPDATE usage SET requests = MAX(0, requests - 1), units = MAX(0, units - ?) WHERE user_id = ? AND day = ?",
    ).run(cost, user.id, today());
  }

  addTokens(user: UserRow, input: number, output: number): void {
    this.db.prepare("UPDATE usage SET input_tokens = input_tokens + ?, output_tokens = output_tokens + ? WHERE user_id = ? AND day = ?")
      .run(input, output, user.id, today());
  }
}
