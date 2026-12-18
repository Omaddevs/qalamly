// Sends one thing to many chats within Telegram's limits (about 30 messages a second for a bot; this
// keeps to 20). A 429 waits as long as Telegram asks. 403 / "chat not found" means the person blocked
// the bot or is gone: they are marked, so later broadcasts skip them.

import { TelegramError } from "../auth/telegram.js";

const GAP_MS = 50;
const sleep = (ms: number) => new Promise<void>((r) => setTimeout(r, ms));

export interface Progress { total: number; done: number; sent: number; gone: number; failed: number; stopped: boolean }

export const isGone = (err: unknown) => err instanceof TelegramError
  && (err.status === 403 || (err.status === 400 && /chat not found|user is deactivated|PEER_ID_INVALID/i.test(err.message)));

export async function broadcast(
  chats: string[], sendOne: (chat: string) => Promise<unknown>,
  o: { signal: AbortSignal; onGone: (chat: string) => void; onProgress: (p: Progress) => void },
): Promise<Progress> {
  const p: Progress = { total: chats.length, done: 0, sent: 0, gone: 0, failed: 0, stopped: false };
  for (const chat of chats) {
    if (o.signal.aborted) {
      p.stopped = true;
      break;
    }
    const started = Date.now();
    for (let attempt = 0; ; attempt++) {
      try {
        await sendOne(chat);
        p.sent++;
      } catch (err) {
        if (err instanceof TelegramError && err.status === 429 && attempt < 3 && !o.signal.aborted) {
          await sleep(((err.retryAfter ?? 5) + 1) * 1000);
          continue;
        }
        if (isGone(err)) {
          p.gone++;
          o.onGone(chat);
        } else p.failed++;
      }
      break;
    }
    p.done++;
    o.onProgress(p);
    await sleep(Math.max(0, GAP_MS - (Date.now() - started)));
  }
  return p;
}
