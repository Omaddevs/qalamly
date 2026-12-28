// The Anthropic API key and credit, watched. When Anthropic refuses the key (revoked, deleted, the
// workspace disabled) or the prepaid credit / spend limit runs out, every AI request of every user
// fails, while /health still says the AI is on. On 2026-12-26 a refused key went on for two days
// before anyone noticed. Now the team's Telegram chat (the payments chat) is told at once, and again
// every few hours while it lasts, and the server checks the key when it starts. The state is kept in
// the database, so the team hears "works again" also when it was fixed by restarting the server.

import Anthropic from "@anthropic-ai/sdk";

/** How often the team is reminded while the AI is still down. */
const REMIND_MS = 3 * 3600_000;

export type KeyNotify = (text: string) => void;

/** Why Anthropic turns every request away: the key is refused, or the credit (or spend limit) ran out. */
export type AiProblem = "key" | "credit";

/** Where the watch keeps its state, so a restart remembers the problem (app_settings "ai_key"). */
export interface KeyStore {
  load(): KeyState | null;
  save(state: KeyState): void;
}
export interface KeyState {
  refused: boolean;
  /** When the team was last told (ms), so a restart does not tell them again at once. */
  alarmedAt: number;
  /** What is wrong; older saved states have only `refused` (the key). */
  problem?: AiProblem | null;
}

const FIX_KEY = [
  "Tuzatish:",
  "1. console.anthropic.com → API keys: yangi kalit yarating (billing va workspace faolligini ham tekshiring).",
  "2. Serverda /opt/qalamly/deploy/server.env: ANTHROPIC_API_KEY ni almashtiring (oldin nusxa oling).",
  "3. cd /opt/qalamly/deploy &amp;&amp; docker compose up -d api",
];

export const KEY_ALARM_TEXT = [
  "🚨 <b>AI ishlamayapti: Anthropic API kaliti rad etildi</b>",
  "",
  "Foydalanuvchilarning barcha AI soʻrovlari (chat, tarjima, imlo, shablonlar, PowerPoint, chek tekshiruvi) bajarilmayapti.",
  "",
  ...FIX_KEY,
].join("\n");

export const CREDIT_ALARM_TEXT = [
  "🚨 <b>AI ishlamayapti: Anthropic balansi tugadi</b> (yoki oylik sarf limitiga yetildi)",
  "",
  "Foydalanuvchilarning barcha AI soʻrovlari (chat, tarjima, imlo, shablonlar, PowerPoint, chek tekshiruvi) bajarilmayapti.",
  "",
  "Tuzatish:",
  "1. console.anthropic.com/settings/billing: balansni toʻldiring.",
  "2. Limit boʻlsa: console.anthropic.com/settings/limits → sarf limitini oshiring.",
  "Serverda hech narsa qilish shart emas: balans toʻlgach, AI oʻzi ishlay boshlaydi va bu yerga ✅ xabari keladi.",
].join("\n");

export const OK_TEXT = "✅ <b>AI yana ishlayapti</b>: Anthropic soʻrovlarni qabul qilyapti.";

/** Anthropic's words when the prepaid credit or the organization's spend limit ran out (HTTP 400). */
const CREDIT_WORDS = /credit balance is too low|reached your specified API usage limits|spend limit|purchase credits/i;

/** Whether an error message (or an answer body) from Anthropic says the credit or spend limit ran out. */
export const isCreditMessage = (text: unknown): boolean => typeof text === "string" && CREDIT_WORDS.test(text);

export class AiKeyWatch {
  private lastAlarm = 0;
  /** What is wrong now, as far as the last answers from Anthropic tell. */
  problem: AiProblem | null = null;

  private store: KeyStore | null = null;

  constructor(private notify: KeyNotify | null = null, private readonly now: () => number = Date.now) {}

  /** Whether the last answer from Anthropic refused the key. */
  get refused(): boolean {
    return this.problem === "key";
  }

  /** Who is told (set once the Telegram bot and the team chat are known). */
  setNotify(notify: KeyNotify | null): void {
    this.notify = notify;
  }

  /**
   * Keep the state across restarts: the key is usually replaced by restarting the server, and the
   * team must still hear that the AI works again.
   */
  setStore(store: KeyStore | null): void {
    this.store = store;
    try {
      const saved = store?.load();
      if (saved) {
        this.problem = saved.problem === "key" || saved.problem === "credit" ? saved.problem : saved.refused === true ? "key" : null;
        this.lastAlarm = Number.isFinite(saved.alarmedAt) ? saved.alarmedAt : 0;
      }
    } catch {
      // unreadable state: start fresh
    }
  }

  private save(): void {
    try {
      this.store?.save({ refused: this.problem === "key", alarmedAt: this.lastAlarm, problem: this.problem });
    } catch {
      // the alarm matters more than remembering it
    }
  }

  /** Anthropic turned a request away for this reason. A new reason is told at once. */
  private down(problem: AiProblem): void {
    const was = this.problem;
    this.problem = problem;
    const t = this.now();
    // The same problem: remind every few hours. A new one (key ↔ credit): tell at once.
    if (was === problem && this.lastAlarm && t - this.lastAlarm < REMIND_MS) return;
    this.lastAlarm = t;
    this.save();
    this.notify?.(problem === "key" ? KEY_ALARM_TEXT : CREDIT_ALARM_TEXT);
  }

  /** Anthropic refused the key. */
  rejected(): void {
    this.down("key");
  }

  /** Anthropic says the credit or the spend limit ran out. */
  outOfCredit(): void {
    this.down("credit");
  }

  /**
   * Anthropic took a request. `only: "key"` (listing models, which works without credit) clears a
   * refused key but says nothing about the credit.
   */
  accepted(only?: "key"): void {
    if (!this.problem) return;
    if (only === "key" && this.problem !== "key") return;
    this.problem = null;
    this.lastAlarm = 0;
    this.save();
    this.notify?.(OK_TEXT);
  }

  /** Whether an SDK error means the key itself is refused. */
  static isKeyError(err: unknown): boolean {
    return err instanceof Anthropic.AuthenticationError || err instanceof Anthropic.PermissionDeniedError;
  }

  /** Whether an SDK error means the credit or the spend limit ran out. */
  static isCreditError(err: unknown): boolean {
    return err instanceof Anthropic.APIError && (err.status === 400 || err.status === 402) && isCreditMessage(err.message);
  }

  /** Tell the watch what an SDK error means; true when it was the key or the credit. */
  noteError(err: unknown): boolean {
    if (AiKeyWatch.isKeyError(err)) {
      this.rejected();
      return true;
    }
    if (AiKeyWatch.isCreditError(err)) {
      this.outOfCredit();
      return true;
    }
    return false;
  }

  /**
   * Ask Anthropic whether the key works (listing models costs nothing, and works without credit).
   * Network trouble says nothing about the key: only a 401/403 counts.
   */
  async check(apiKey: string, fetchImpl: typeof fetch = fetch): Promise<"ok" | "refused" | "unknown"> {
    try {
      const res = await fetchImpl("https://api.anthropic.com/v1/models?limit=1", {
        headers: { "x-api-key": apiKey, "anthropic-version": "2023-06-01" },
        signal: AbortSignal.timeout(15_000),
      });
      if (res.status === 401 || res.status === 403) {
        this.rejected();
        return "refused";
      }
      if (res.ok) {
        this.accepted("key");
        return "ok";
      }
      return "unknown";
    } catch {
      return "unknown";
    }
  }
}

/** One watch for the whole server: the chat AI and the receipt reader share the key. */
export const aiKeyWatch = new AiKeyWatch();
