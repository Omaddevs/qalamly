// Everything the routes need, built once. Tests build it with an in-memory database and a
// fake AI, so no route reaches the network.

import type { Config } from "./config.js";
import type { Db } from "./db.js";
import { Devices } from "./auth/devices.js";
import { Sessions } from "./auth/sessions.js";
import { Users } from "./auth/users.js";
import type { Ai } from "./ai/service.js";
import { Donations } from "./billing/donations.js";
import { Payments } from "./billing/payments.js";
import { PaymentCheck, type ReceiptReader } from "./billing/check.js";
import { Subscriptions } from "./billing/subscriptions.js";
import { Inbox } from "./inbox/inbox.js";
import { Quota } from "./me/quota.js";
import { AppSettings } from "./settings.js";
import type { TelegramApi } from "./auth/telegram.js";

export interface Services {
  config: Config;
  db: Db;
  users: Users;
  sessions: Sessions;
  /** One device per paid app (auth/devices.ts). */
  devices: Devices;
  quota: Quota;
  subs: Subscriptions;
  payments: Payments;
  /** The AI receipt check: reads each new receipt and approves the clean ones (billing/check.ts). */
  paymentCheck: PaymentCheck;
  donations: Donations;
  /** Notifications to users and support conversations (inbox/). */
  inbox: Inbox;
  settings: AppSettings;
  /** Null when ANTHROPIC_API_KEY is not set: AI routes answer AI_NOT_CONFIGURED. */
  ai: Ai | null;
  /** Null when the Telegram bot is not configured. */
  telegram: TelegramApi | null;
  /** Network access for Google sign-in (replaceable in tests). */
  fetch: typeof fetch;
}

export function makeServices(
  config: Config, db: Db,
  deps: Pick<Services, "ai" | "telegram"> & Partial<Pick<Services, "fetch">> & { receipts?: ReceiptReader | null },
): Services {
  const settings = new AppSettings(db, config);
  const subs = new Subscriptions(db);
  const payments = new Payments({ db, config, telegram: deps.telegram, settings }, subs);
  const sessions = new Sessions(db, config);
  return {
    config,
    db,
    users: new Users(db),
    sessions,
    devices: new Devices(db, sessions, subs, settings),
    quota: new Quota(db, settings, subs, config.ANTHROPIC_MODEL),
    subs,
    payments,
    paymentCheck: new PaymentCheck(payments, settings, deps.receipts ?? null),
    donations: new Donations({ db, config, telegram: deps.telegram, settings }),
    inbox: new Inbox({ db, telegram: deps.telegram, settings }),
    settings,
    ai: deps.ai,
    telegram: deps.telegram,
    fetch: deps.fetch ?? fetch,
  };
}
