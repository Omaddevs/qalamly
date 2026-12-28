// The Anthropic API key, watched. When Anthropic refuses it (revoked, deleted, the workspace
// disabled), every AI request of every user fails, while /health still says the AI is on. On
// 2026-12-26 that went on for two days before anyone noticed. Now the team's Telegram chat (the
// payments chat) is told at once, and again every few hours while it lasts, and the server checks
// the key when it starts.

import Anthropic from "@anthropic-ai/sdk";

/** How often the team is reminded while the key is still refused. */
const REMIND_MS = 3 * 3600_000;

export type KeyNotify = (text: string) => void;

export const KEY_ALARM_TEXT = [
  "🚨 <b>AI ishlamayapti: Anthropic API kaliti rad etildi</b>",
  "",
  "Foydalanuvchilarning barcha AI soʻrovlari (chat, tarjima, imlo, shablonlar, PowerPoint, chek tekshiruvi) bajarilmayapti.",
  "",
  "Tuzatish:",
  "1. console.anthropic.com → API keys: yangi kalit yarating (billing va workspace faolligini ham tekshiring).",
  "2. Serverda /opt/qalamly/deploy/server.env: ANTHROPIC_API_KEY ni almashtiring (oldin nusxa oling).",
  "3. cd /opt/qalamly/deploy &amp;&amp; docker compose up -d api",
].join("\n");

export class AiKeyWatch {
  private lastAlarm = 0;
  /** Whether the last answer from Anthropic refused the key. */
  refused = false;

  constructor(private notify: KeyNotify | null = null, private readonly now: () => number = Date.now) {}

  /** Who is told (set once the Telegram bot and the team chat are known). */
  setNotify(notify: KeyNotify | null): void {
    this.notify = notify;
  }

  /** Anthropic refused the key. */
  rejected(): void {
    this.refused = true;
    const t = this.now();
    if (this.lastAlarm && t - this.lastAlarm < REMIND_MS) return;
    this.lastAlarm = t;
    this.notify?.(KEY_ALARM_TEXT);
  }

  /** A request went through: the key works (again). */
  accepted(): void {
    if (!this.refused) return;
    this.refused = false;
    this.lastAlarm = 0;
    this.notify?.("✅ <b>AI yana ishlayapti</b>: Anthropic API kaliti qabul qilindi.");
  }

  /** Whether an SDK error means the key itself is refused. */
  static isKeyError(err: unknown): boolean {
    return err instanceof Anthropic.AuthenticationError || err instanceof Anthropic.PermissionDeniedError;
  }

  /**
   * Ask Anthropic whether the key works (listing models costs nothing). Network trouble says
   * nothing about the key: only a 401/403 counts.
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
        this.accepted();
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
