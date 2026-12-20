// What an AI request really cost us, in US dollars, from its token counts.

import type { Usage } from "./service.js";

/** US dollars per 1M tokens: input, output, cache write (5 minutes), cache read. */
interface Price { input: number; output: number; cacheWrite: number; cacheRead: number }

const PRICES: Record<string, Price> = {
  "claude-sonnet-5-5": { input: 2, output: 10, cacheWrite: 2.5, cacheRead: 0.1 },
  "claude-opus-5-5": { input: 4, output: 20, cacheWrite: 5, cacheRead: 0.2 },
  "claude-haiku-5-5": { input: 0.1, output: 0.5, cacheWrite: 0.125, cacheRead: 0.01 },
};
/** A model not listed counts at the Opus price: better to overestimate than to lose money unseen. */
const FALLBACK = PRICES["claude-opus-5-5"] as Price;

/** Millionths of a dollar these tokens cost. */
export function costMicros(usage: Usage, model: string): number {
  const p = PRICES[model] ?? FALLBACK;
  return Math.round(usage.input * p.input + usage.output * p.output
    + (usage.cacheWrite ?? 0) * p.cacheWrite + (usage.cacheRead ?? 0) * p.cacheRead);
}
