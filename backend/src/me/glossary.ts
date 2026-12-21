// The user's glossary: pairs of terms that translations must use ("buyurtmachi" ↔ "заказчик").
// One list for the account, the same in Word and Excel. A pair works in both directions.
// POST /translate picks the pairs whose term occurs in the text and shows only those to the AI
// (ai/routes.ts), so a long list costs nothing where it is not needed.
//
//   GET    /me/glossary      → { terms, limit }                                  (newest first)
//   POST   /me/glossary { source, sourceLang, target, targetLang } → { terms, limit }
//                              (a term already there for these languages gets the new translation)
//   DELETE /me/glossary/:id  → { terms, limit }

import type { FastifyInstance } from "fastify";
import { randomUUID } from "node:crypto";
import { z } from "zod";
import { LANGUAGES, type GlossaryPair, type Language } from "../ai/prompts.js";
import { requireUser } from "../auth/guard.js";
import { nowIso, tx, type Db } from "../db.js";
import { AppError } from "../errors.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";

export const GLOSSARY_LIMITS = {
  /** Terms an account may keep: without a subscription, and with one running in any app. After it ends the terms stay and still work. */
  free: 10,
  paid: 500,
  termChars: 100,
  /** What one translation request may show the AI, to keep its cost inside DAILY_CHARS (billing/products.ts). */
  perRequest: 50,
  perRequestChars: 3_000,
} as const;

export interface GlossaryTerm {
  id: string;
  source: string;
  sourceLang: Language;
  target: string;
  targetLang: Language;
}

const CYRILLIC: Record<string, string> = {
  а: "a", б: "b", в: "v", г: "g", д: "d", е: "e", ё: "yo", ж: "j", з: "z", и: "i", й: "y", к: "k", л: "l", м: "m", н: "n",
  о: "o", п: "p", р: "r", с: "s", т: "t", у: "u", ф: "f", х: "x", ц: "ts", ч: "ch", ш: "sh", щ: "sh", ъ: "", ы: "i", ь: "",
  э: "e", ю: "yu", я: "ya", ў: "o", қ: "q", ғ: "g", ҳ: "h",
};

/**
 * The text's words in one loose spelling, only for finding terms: no case, no accents or apostrophes,
 * and the three Uzbek alphabets alike (шартнома = shartnoma = şartnoma).
 */
export function foldWords(text: string): string[] {
  const s = text.normalize("NFC").toLowerCase()
    .replace(/['`´ʻʼ‘’]/g, "")
    .replace(/ş/g, "sh").replace(/ç/g, "ch").replace(/ı/g, "i")
    .replace(/[а-яёўқғҳ]/g, (c) => CYRILLIC[c] ?? c)
    .normalize("NFD").replace(/\p{M}/gu, "")
    .replace(/ye/g, "e");
  return s.match(/[\p{L}\p{N}]+/gu) ?? [];
}

/** The part of a word that stays when it takes endings: договор(а), поставк(а → и). */
const stem = (w: string) => (w.length <= 4 ? w : w.slice(0, Math.max(4, Math.ceil(w.length * 0.75))));

/** Does the term stand in the text, in any of its forms? Too many is harmless: the AI uses only what fits. */
function occurs(term: string, words: string[]): boolean {
  const stems = foldWords(term).map(stem);
  if (!stems.length) return false;
  return words.some((_, i) => stems.every((s, k) => words[i + k]?.startsWith(s)));
}

/** The pairs these texts need, turned to the direction of the translation. */
export function pickTerms(terms: GlossaryTerm[], texts: string[], source: Language | "auto", target: Language): GlossaryPair[] {
  if (!terms.length) return [];
  const items = texts.map(foldWords);
  const out: GlossaryPair[] = [];
  let chars = 0;
  for (const t of terms) {
    const pair = t.targetLang === target ? { from: t.sourceLang, term: t.source, translation: t.target }
      : t.sourceLang === target ? { from: t.targetLang, term: t.target, translation: t.source } : null;
    if (!pair || (source !== "auto" && pair.from !== source)) continue;
    if (!items.some((words) => occurs(pair.term, words))) continue;
    chars += pair.term.length + pair.translation.length;
    if (out.length >= GLOSSARY_LIMITS.perRequest || chars > GLOSSARY_LIMITS.perRequestChars) break;
    out.push({ term: pair.term, translation: pair.translation });
  }
  return out;
}

interface Row { id: string; source: string; source_lang: Language; target: string; target_lang: Language }
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

export class Glossary {
  constructor(private readonly db: Db) {}

  list(userId: string): GlossaryTerm[] {
    return (this.db.prepare("SELECT id, source, source_lang, target, target_lang FROM glossary WHERE user_id = ? ORDER BY updated_at DESC, rowid DESC")
      .all(userId) as unknown as Row[])
      .map((r) => ({ id: r.id, source: r.source, sourceLang: r.source_lang, target: r.target, targetLang: r.target_lang }));
  }

  add(userId: string, t: Omit<GlossaryTerm, "id">, limit: number): void {
    tx(this.db, () => {
      const all = this.list(userId);
      const old = all.find((x) =>
        (x.sourceLang === t.sourceLang && x.targetLang === t.targetLang && same(x.source, t.source))
        || (x.sourceLang === t.targetLang && x.targetLang === t.sourceLang && same(x.target, t.source)));
      if (!old && all.length >= limit) throw new AppError("GLOSSARY_FULL", 409, { limit });
      if (old) this.remove(userId, old.id);
      this.db.prepare("INSERT INTO glossary (id, user_id, source, source_lang, target, target_lang, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)")
        .run(old?.id ?? randomUUID(), userId, t.source, t.sourceLang, t.target, t.targetLang, nowIso());
    });
  }

  remove(userId: string, id: string): void {
    this.db.prepare("DELETE FROM glossary WHERE user_id = ? AND id = ?").run(userId, id);
  }
}

const term = z.string().transform((s) => s.replace(/\s+/g, " ").trim()).pipe(z.string().min(1).max(GLOSSARY_LIMITS.termChars));
const termBody = z.object({ source: term, sourceLang: z.enum(LANGUAGES), target: term, targetLang: z.enum(LANGUAGES) })
  .refine((b) => b.sourceLang !== b.targetLang, "the languages must differ");

export async function glossaryRoutes(app: FastifyInstance, s: Services) {
  const limitOf = (userId: string) =>
    s.subs.all(userId).some((x) => x.expires_at > nowIso()) ? GLOSSARY_LIMITS.paid : GLOSSARY_LIMITS.free;
  const view = (userId: string) => ({ terms: s.glossary.list(userId), limit: limitOf(userId) });

  app.get("/me/glossary", async (req) => view((await requireUser(s, req)).id));

  app.post("/me/glossary", async (req) => {
    const user = await requireUser(s, req);
    s.glossary.add(user.id, parseBody(termBody, req.body), limitOf(user.id));
    return view(user.id);
  });

  app.delete<{ Params: { id: string } }>("/me/glossary/:id", async (req) => {
    const user = await requireUser(s, req);
    s.glossary.remove(user.id, req.params.id);
    return view(user.id);
  });
}
