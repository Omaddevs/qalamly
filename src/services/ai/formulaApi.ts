// Excel formulas by AI (POST /ai/formula): write one from a description, or explain (and fix) one.

import { aiPost, AiRequestError } from "./chatApi";

export interface FormulaAnswer {
  /** The formula to put in the cell ("" when explaining a formula that is fine). */
  formula: string;
  /** Markdown, in the interface language. */
  explanation: string;
}

export async function askFormula(
  req: { mode: "write" | "explain"; request?: string; formula?: string; cell?: string; context?: string; lang: string; signal?: AbortSignal },
  fetchImpl?: typeof fetch,
): Promise<FormulaAnswer> {
  const lang = req.lang === "ru" || req.lang === "en" ? req.lang : "uz";
  const body = {
    mode: req.mode,
    ...(req.mode === "write" ? { request: req.request } : { formula: req.formula }),
    ...(req.cell ? { cell: req.cell } : {}),
    ...(req.context ? { context: req.context.slice(0, 30_000) } : {}),
    lang,
  };
  const res = await aiPost("/ai/formula", body, { lang: req.lang, signal: req.signal }, fetchImpl);
  const data = (await res.json().catch(() => null)) as { formula?: unknown; explanation?: unknown } | null;
  if (typeof data?.formula !== "string" || typeof data.explanation !== "string") throw new AiRequestError("AI_BAD_OUTPUT");
  return { formula: data.formula, explanation: data.explanation };
}
