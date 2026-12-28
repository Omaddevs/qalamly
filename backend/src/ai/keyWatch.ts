// The Anthropic API key, watched. When Anthropic refuses it (revoked, deleted, the workspace
// disabled), every AI request of every user fails, while /health still says the AI is on. On
// 2026-12-26 that went on for two days before anyone noticed. Now the team's Telegram chat (the
// payments chat) is told at once, and again every few hours while it lasts, and the server checks
// the key when it starts. The state is kept in the database, so the team hears "works again" also
// when the key was replaced by restarting the server.

import Anthropic from "@anthropic-ai/sdk";

/** How often the team is reminded while the key is still refused. */
const REMIND_MS = 3 * 3600_000;

export type KeyNotify = (text: string) => void;

/** Where the watch keeps its state, so a restart remembers a refused key (app_settings "ai_key"). */
export interface KeyStore {
  load(): KeyState | null;
  save(state: KeyState): void;
}
export interface KeyState {
  refused: boolean;
  /** When the team was last told the key is refused (ms), so a restart does not tell them again at once. */
  alarmedAt: number;
}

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

  private store: KeyStore | null = null;

  constructor(private notify: KeyNotify | null = null, private readonly now: () => number = Date.now) {}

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
        this.refused = saved.refused === true;
        this.lastAlarm = Number.isFinite(saved.alarmedAt) ? saved.alarmedAt : 0;
      }
    } catch {
      // unreadable state: start fresh
    }
  }

  private save(): void {
    try {
      this.store?.save({ refused: this.refused, alarmedAt: this.lastAlarm });
    } catch {
      // the alarm matters more than remembering it
    }
  }

  /** Anthropic refused the key. */
  rejected(): void {
    const was = this.refused;
    this.refused = true;
    const t = this.now();
    if (this.lastAlarm && t - this.lastAlarm < REMIND_MS) {
      if (!was) this.save();
      return;
    }
    this.lastAlarm = t;
    this.save();
    this.notify?.(KEY_ALARM_TEXT);
  }

  /** A request went through: the key works (again). */
  accepted(): void {
    if (!this.refused) return;
    this.refused = false;
    this.lastAlarm = 0;
    this.save();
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
