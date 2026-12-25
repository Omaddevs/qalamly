// SQLite storage (Node's built-in node:sqlite): one file, no separate database server.
// WAL mode lets reads run while a write is in progress. Migrations run in order on open,
// tracked by PRAGMA user_version.

import { mkdirSync } from "node:fs";
import { dirname } from "node:path";
import { DatabaseSync } from "node:sqlite";

export type Db = DatabaseSync;

const MIGRATIONS: string[] = [
  `
  CREATE TABLE users (
    id              TEXT PRIMARY KEY,
    email           TEXT UNIQUE COLLATE NOCASE,
    phone           TEXT UNIQUE,
    name            TEXT,
    password_hash   TEXT,
    google_sub      TEXT UNIQUE,
    telegram_id     TEXT UNIQUE,
    avatar_url      TEXT,
    plan            TEXT NOT NULL DEFAULT 'free',
    plan_expires_at TEXT,
    created_at      TEXT NOT NULL,
    updated_at      TEXT NOT NULL
  );

  -- Refresh tokens. Only a hash is stored. Each use replaces the token (rotation); reusing
  -- an old one revokes the whole family, since only a thief would hold an old token.
  CREATE TABLE sessions (
    id          TEXT PRIMARY KEY,
    user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    family      TEXT NOT NULL,
    token_hash  TEXT NOT NULL UNIQUE,
    created_at  TEXT NOT NULL,
    expires_at  TEXT NOT NULL,
    revoked_at  TEXT,
    user_agent  TEXT,
    ip          TEXT
  );
  CREATE INDEX sessions_user ON sessions(user_id);
  CREATE INDEX sessions_family ON sessions(family);

  CREATE TABLE telegram_requests (
    id               TEXT PRIMARY KEY,
    phone            TEXT NOT NULL,
    mode             TEXT NOT NULL,
    status           TEXT NOT NULL,
    code             TEXT,
    attempts         INTEGER NOT NULL DEFAULT 0,
    chat_id          TEXT,
    telegram_user_id TEXT,
    created_at       TEXT NOT NULL,
    expires_at       TEXT NOT NULL
  );
  CREATE INDEX telegram_requests_phone ON telegram_requests(phone, created_at);
  CREATE INDEX telegram_requests_chat ON telegram_requests(chat_id);

  CREATE TABLE oauth_states (
    state         TEXT PRIMARY KEY,
    mode          TEXT NOT NULL,
    lang          TEXT NOT NULL,
    code_verifier TEXT NOT NULL,
    expires_at    TEXT NOT NULL
  );

  CREATE TABLE usage (
    user_id       TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    day           TEXT NOT NULL,
    requests      INTEGER NOT NULL DEFAULT 0,
    input_tokens  INTEGER NOT NULL DEFAULT 0,
    output_tokens INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (user_id, day)
  );
  `,
  // The add-in origin that opened the Google dialog, so the last page can answer it.
  `ALTER TABLE oauth_states ADD COLUMN parent_origin TEXT;`,
  // The daily allowance is counted in weighted units (see me/quota.ts); past days cost 1 a request.
  `ALTER TABLE usage ADD COLUMN units INTEGER NOT NULL DEFAULT 0;
   UPDATE usage SET units = requests;`,
  // The admin panel: blocking, a personal daily limit, a note, "sign out everywhere" for access
  // tokens too (tokens issued before tokens_after, in Unix seconds, are refused), last activity,
  // the panel's own settings and a log of what the admin changed.
  `ALTER TABLE users ADD COLUMN blocked_at TEXT;
   ALTER TABLE users ADD COLUMN blocked_reason TEXT;
   ALTER TABLE users ADD COLUMN daily_units INTEGER;
   ALTER TABLE users ADD COLUMN admin_note TEXT;
   ALTER TABLE users ADD COLUMN tokens_after INTEGER;
   ALTER TABLE users ADD COLUMN last_seen_at TEXT;
   UPDATE users SET last_seen_at = (SELECT MAX(created_at) FROM sessions WHERE sessions.user_id = users.id);
   CREATE INDEX users_created ON users(created_at);
   CREATE INDEX usage_day ON usage(day);

   CREATE TABLE app_settings (
     key        TEXT PRIMARY KEY,
     value      TEXT NOT NULL,
     updated_at TEXT NOT NULL
   );

   -- user_id is not a foreign key: the record of a deleted account stays.
   CREATE TABLE admin_audit (
     id      INTEGER PRIMARY KEY AUTOINCREMENT,
     at      TEXT NOT NULL,
     action  TEXT NOT NULL,
     user_id TEXT,
     detail  TEXT,
     ip      TEXT
   );
   CREATE INDEX admin_audit_user ON admin_audit(user_id, id);`,
  // Each app (Word, Excel) is paid for separately (billing/): a subscription per app holds an end
  // date and the AI units left for it; without one, a small free allowance a day per app.
  // Payments are card transfers with a receipt that the admin checks. The old single "pro" plan
  // becomes a subscription to every app with the same end (and no practical unit limit).
  `CREATE TABLE subscriptions (
     user_id    TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     product    TEXT NOT NULL,
     started_at TEXT NOT NULL,
     expires_at TEXT NOT NULL,
     units_left INTEGER NOT NULL,
     updated_at TEXT NOT NULL,
     PRIMARY KEY (user_id, product)
   );
   CREATE INDEX subscriptions_expires ON subscriptions(expires_at);

   CREATE TABLE product_usage (
     user_id  TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     day      TEXT NOT NULL,
     product  TEXT NOT NULL,
     requests INTEGER NOT NULL DEFAULT 0,
     units    INTEGER NOT NULL DEFAULT 0,
     PRIMARY KEY (user_id, day, product)
   );

   CREATE TABLE payments (
     id           TEXT PRIMARY KEY,
     user_id      TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     product      TEXT NOT NULL,
     amount       INTEGER NOT NULL,
     pay_amount   INTEGER NOT NULL,
     units        INTEGER NOT NULL,
     days         INTEGER NOT NULL,
     method       TEXT NOT NULL,
     card         TEXT NOT NULL,
     receipt_mime TEXT NOT NULL,
     receipt_size INTEGER NOT NULL,
     receipt_hash TEXT NOT NULL,
     note         TEXT,
     status       TEXT NOT NULL DEFAULT 'pending',
     reason       TEXT,
     created_at   TEXT NOT NULL,
     reviewed_at  TEXT
   );
   CREATE INDEX payments_user ON payments(user_id, created_at);
   CREATE INDEX payments_status ON payments(status, created_at);
   CREATE INDEX payments_hash ON payments(receipt_hash);

   CREATE TABLE payment_receipts (
     payment_id TEXT PRIMARY KEY REFERENCES payments(id) ON DELETE CASCADE,
     data       BLOB NOT NULL
   );

   INSERT INTO subscriptions (user_id, product, started_at, expires_at, units_left, updated_at)
     SELECT u.id, p.product, u.updated_at, COALESCE(u.plan_expires_at, '2099-12-31T00:00:00.000Z'), 1000000, u.updated_at
     FROM users u, (SELECT 'word' AS product UNION ALL SELECT 'excel') p
     WHERE u.plan <> 'free' AND (u.plan_expires_at IS NULL OR u.plan_expires_at > strftime('%Y-%m-%dT%H:%M:%fZ', 'now'));
   UPDATE users SET plan = 'free', plan_expires_at = NULL;
   DELETE FROM app_settings WHERE key = 'limits';`,
  // Each app is sold at three plans (billing/products.ts TIERS); a payment remembers which one.
  `ALTER TABLE payments ADD COLUMN tier TEXT NOT NULL DEFAULT 'basic';`,
  // The add-in's history (chats and tool results), kept for the user's other devices only when the
  // user turns it on (history_sync). Each item is the add-in's own JSON; rev is the add-in's
  // version of it (last write wins), seq the server's order of changes, which devices pull from.
  // A deleted item stays a while as a tombstone (data NULL) so other devices learn of it.
  `ALTER TABLE users ADD COLUMN history_sync INTEGER NOT NULL DEFAULT 0;
   ALTER TABLE users ADD COLUMN history_seq INTEGER NOT NULL DEFAULT 0;
   CREATE TABLE history_items (
     user_id    TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     id         TEXT NOT NULL,
     kind       TEXT NOT NULL,
     app        TEXT NOT NULL,
     rev        INTEGER NOT NULL,
     seq        INTEGER NOT NULL,
     data       TEXT,
     size       INTEGER NOT NULL DEFAULT 0,
     updated_at TEXT NOT NULL,
     PRIMARY KEY (user_id, id)
   );
   CREATE INDEX history_items_seq ON history_items(user_id, seq);`,
  // History sync is on for everyone unless the user turns it off: history_off replaces
  // history_sync (which stays, unused). Everyone starts on, also those who had not turned it on.
  `ALTER TABLE users ADD COLUMN history_off INTEGER NOT NULL DEFAULT 0;`,
  // Where each account comes from, for the admin panel: how it signed up, from which IP and OS
  // (the signup request), the first Office app and platform it used, and the latest of them.
  // Accounts that existed before get the method from their links and IP / OS from their oldest session.
  `ALTER TABLE users ADD COLUMN signup_method TEXT;
   ALTER TABLE users ADD COLUMN signup_ip TEXT;
   ALTER TABLE users ADD COLUMN signup_os TEXT;
   ALTER TABLE users ADD COLUMN signup_browser TEXT;
   ALTER TABLE users ADD COLUMN first_app TEXT;
   ALTER TABLE users ADD COLUMN first_platform TEXT;
   ALTER TABLE users ADD COLUMN last_app TEXT;
   ALTER TABLE users ADD COLUMN last_platform TEXT;
   ALTER TABLE users ADD COLUMN office_version TEXT;
   ALTER TABLE users ADD COLUMN timezone TEXT;
   ALTER TABLE users ADD COLUMN lang TEXT;
   ALTER TABLE users ADD COLUMN country TEXT;
   UPDATE users SET signup_method = CASE
     WHEN google_sub IS NOT NULL THEN 'google' WHEN telegram_id IS NOT NULL THEN 'telegram' ELSE 'password' END;
   UPDATE users SET
     signup_ip = (SELECT ip FROM sessions s WHERE s.user_id = users.id ORDER BY created_at LIMIT 1),
     signup_os = (SELECT CASE
       WHEN user_agent LIKE '%Windows%' THEN 'Windows'
       WHEN user_agent LIKE '%iPhone%' OR user_agent LIKE '%iPad%' THEN 'iOS'
       WHEN user_agent LIKE '%Android%' THEN 'Android'
       WHEN user_agent LIKE '%Mac OS X%' OR user_agent LIKE '%Macintosh%' THEN 'macOS'
       WHEN user_agent LIKE '%Linux%' THEN 'Linux' END
       FROM sessions s WHERE s.user_id = users.id ORDER BY created_at LIMIT 1);
   UPDATE users SET first_app = (SELECT product FROM product_usage p WHERE p.user_id = users.id ORDER BY day LIMIT 1);
   UPDATE users SET last_app = (SELECT product FROM product_usage p WHERE p.user_id = users.id ORDER BY day DESC LIMIT 1);`,
  // Donations («Qoʻllab-quvvatlash», billing/donations.ts): a gift to the project by card transfer,
  // with a receipt the admin checks. Nothing is bought. An approved one counts toward the month's
  // goal and shows on the supporters' wall when the donor allowed it. The donation outlives the
  // account (user_id becomes NULL), so the totals stay right.
  `CREATE TABLE donations (
     id           TEXT PRIMARY KEY,
     user_id      TEXT REFERENCES users(id) ON DELETE SET NULL,
     name         TEXT,
     message      TEXT,
     public       INTEGER NOT NULL DEFAULT 1,
     amount       INTEGER NOT NULL,
     method       TEXT NOT NULL,
     card         TEXT NOT NULL,
     receipt_mime TEXT NOT NULL,
     receipt_size INTEGER NOT NULL,
     receipt_hash TEXT NOT NULL,
     status       TEXT NOT NULL DEFAULT 'pending',
     reason       TEXT,
     reply        TEXT,
     replied_at   TEXT,
     created_at   TEXT NOT NULL,
     reviewed_at  TEXT
   );
   CREATE INDEX donations_status ON donations(status, created_at);
   CREATE INDEX donations_user ON donations(user_id, created_at);
   CREATE INDEX donations_hash ON donations(receipt_hash);
   CREATE INDEX donations_reviewed ON donations(status, reviewed_at);

   CREATE TABLE donation_receipts (
     donation_id TEXT PRIMARY KEY REFERENCES donations(id) ON DELETE CASCADE,
     data        BLOB NOT NULL
   );`,
  // The AI receipt check (billing/check.ts): its result, the transaction number the receipt
  // shows (one transfer pays once), and who approved the payment (an admin, or the check itself).
  `ALTER TABLE payments ADD COLUMN check_result TEXT;
   ALTER TABLE payments ADD COLUMN receipt_tx TEXT;
   ALTER TABLE payments ADD COLUMN decided_by TEXT;
   CREATE INDEX payments_tx ON payments(receipt_tx);
   CREATE INDEX payments_decided ON payments(decided_by, status, reviewed_at);`,
  // The reminder before a subscription ends (billing/reminders.ts): "<expires_at>|<stage>" of the
  // last one sent, so each end date is reminded once a stage.
  `ALTER TABLE subscriptions ADD COLUMN remind_key TEXT;`,
  // The inbox (inbox/): notifications the team sends to the add-in (to everyone, a group, or one
  // account) and support, one conversation per account between the user and the team.
  // A notification for a group is matched when the add-in asks (audience, app), so accounts made
  // later see it too. Reads are kept per account, so the panel shows how many saw it.
  `CREATE TABLE notifications (
     id          TEXT PRIMARY KEY,
     audience    TEXT NOT NULL,
     user_id     TEXT REFERENCES users(id) ON DELETE CASCADE,
     app         TEXT,
     kind        TEXT NOT NULL,
     title       TEXT NOT NULL,
     body        TEXT NOT NULL,
     link_url    TEXT,
     link_label  TEXT,
     created_at  TEXT NOT NULL,
     expires_at  TEXT,
     deleted_at  TEXT
   );
   CREATE INDEX notifications_created ON notifications(created_at);
   CREATE INDEX notifications_user ON notifications(user_id, created_at);

   CREATE TABLE notification_reads (
     notification_id TEXT NOT NULL REFERENCES notifications(id) ON DELETE CASCADE,
     user_id         TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     read_at         TEXT NOT NULL,
     PRIMARY KEY (notification_id, user_id)
   );
   CREATE INDEX notification_reads_user ON notification_reads(user_id);

   CREATE TABLE support_threads (
     user_id       TEXT PRIMARY KEY REFERENCES users(id) ON DELETE CASCADE,
     status        TEXT NOT NULL DEFAULT 'open',
     last_author   TEXT NOT NULL,
     last_text     TEXT NOT NULL,
     admin_unread  INTEGER NOT NULL DEFAULT 0,
     user_unread   INTEGER NOT NULL DEFAULT 0,
     admin_read_at TEXT,
     user_read_at  TEXT,
     created_at    TEXT NOT NULL,
     updated_at    TEXT NOT NULL
   );
   CREATE INDEX support_threads_updated ON support_threads(status, updated_at);

   CREATE TABLE support_messages (
     id         INTEGER PRIMARY KEY AUTOINCREMENT,
     user_id    TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     author     TEXT NOT NULL,
     body       TEXT NOT NULL,
     app        TEXT,
     platform   TEXT,
     version    TEXT,
     created_at TEXT NOT NULL
   );
   CREATE INDEX support_messages_user ON support_messages(user_id, id);`,
  // A picture on a support message (a screenshot of the problem, or one the team sends back): its
  // type, size and dimensions on the message, the bytes in their own table (gone with the message).
  `ALTER TABLE support_messages ADD COLUMN image_mime TEXT;
   ALTER TABLE support_messages ADD COLUMN image_size INTEGER;
   ALTER TABLE support_messages ADD COLUMN image_w INTEGER;
   ALTER TABLE support_messages ADD COLUMN image_h INTEGER;
   CREATE TABLE support_images (
     message_id INTEGER PRIMARY KEY REFERENCES support_messages(id) ON DELETE CASCADE,
     data       BLOB NOT NULL
   );`,
  // One device per paid app. A session remembers the device it runs on (a random id the add-in keeps,
  // with its Office platform), the app, and when it was last used; an ended one says why. A sign-in
  // past the limit waits in device_holds until the person removes a device; device_swaps counts those
  // removals, so a shared account can't be passed back and forth for ever.
  `ALTER TABLE sessions ADD COLUMN device_id TEXT;
   ALTER TABLE sessions ADD COLUMN app TEXT;
   ALTER TABLE sessions ADD COLUMN platform TEXT;
   ALTER TABLE sessions ADD COLUMN last_used_at TEXT;
   ALTER TABLE sessions ADD COLUMN revoked_reason TEXT;
   CREATE INDEX sessions_live ON sessions(user_id, app, revoked_at);
   ALTER TABLE users ADD COLUMN device_limit INTEGER;
   ALTER TABLE oauth_states ADD COLUMN app TEXT;
   ALTER TABLE oauth_states ADD COLUMN device_id TEXT;
   ALTER TABLE oauth_states ADD COLUMN platform TEXT;
   CREATE TABLE device_holds (
     token_hash TEXT PRIMARY KEY,
     user_id    TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     app        TEXT NOT NULL,
     family     TEXT,
     device_id  TEXT,
     platform   TEXT,
     created_at TEXT NOT NULL,
     expires_at TEXT NOT NULL
   );
   CREATE TABLE device_swaps (
     id      INTEGER PRIMARY KEY AUTOINCREMENT,
     user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     app     TEXT NOT NULL,
     at      TEXT NOT NULL,
     removed TEXT,
     added   TEXT,
     ip      TEXT
   );
   CREATE INDEX device_swaps_user ON device_swaps(user_id, at);`,
  // Files downloaded from the landing (downloads/downloads.ts): one row a download, no IP kept.
  `CREATE TABLE downloads (
     id      INTEGER PRIMARY KEY AUTOINCREMENT,
     at      TEXT NOT NULL,
     day     TEXT NOT NULL,
     file    TEXT NOT NULL,
     device  TEXT NOT NULL,
     browser TEXT,
     visitor TEXT NOT NULL
   );
   CREATE INDEX downloads_day ON downloads(day);`,
  // What the AI really cost (ai/pricing.ts), in millionths of a dollar, by day, app and who paid for
  // it: a subscription or the free allowance, which has a budget (me/quota.ts). And the plans' new
  // units (billing/products.ts), where the admin had saved the old defaults unchanged.
  `CREATE TABLE ai_spend (
     day      TEXT NOT NULL,
     product  TEXT NOT NULL,
     source   TEXT NOT NULL,
     requests INTEGER NOT NULL DEFAULT 0,
     units    INTEGER NOT NULL DEFAULT 0,
     micros   INTEGER NOT NULL DEFAULT 0,
     PRIMARY KEY (day, product, source)
   );
   UPDATE app_settings SET value = json_set(value, '$.word.tiers.basic.monthlyUnits', 90, '$.word.tiers.standard.monthlyUnits', 185, '$.word.tiers.pro.monthlyUnits', 380)
     WHERE key = 'plans' AND json_extract(value, '$.word.tiers.basic.price') = 49000 AND json_extract(value, '$.word.tiers.basic.monthlyUnits') = 80 AND json_extract(value, '$.word.tiers.standard.price') = 99000 AND json_extract(value, '$.word.tiers.standard.monthlyUnits') = 170 AND json_extract(value, '$.word.tiers.pro.price') = 199000 AND json_extract(value, '$.word.tiers.pro.monthlyUnits') = 360;
   UPDATE app_settings SET value = json_set(value, '$.excel.tiers.basic.monthlyUnits', 90, '$.excel.tiers.standard.monthlyUnits', 185, '$.excel.tiers.pro.monthlyUnits', 380)
     WHERE key = 'plans' AND json_extract(value, '$.excel.tiers.basic.price') = 49000 AND json_extract(value, '$.excel.tiers.basic.monthlyUnits') = 80 AND json_extract(value, '$.excel.tiers.standard.price') = 99000 AND json_extract(value, '$.excel.tiers.standard.monthlyUnits') = 170 AND json_extract(value, '$.excel.tiers.pro.price') = 199000 AND json_extract(value, '$.excel.tiers.pro.monthlyUnits') = 360;`,
  // The Telegram bot (bot/): who has used it, in which language, whether they blocked it, and bot
  // admins (admin_version: the panel password's version they signed in with). Accounts already
  // linked to Telegram have started the bot. And the messages that told the team about a payment,
  // updated when it is decided.
  `CREATE TABLE bot_users (
     telegram_id   TEXT PRIMARY KEY,
     name          TEXT,
     username      TEXT,
     lang          TEXT,
     admin_version INTEGER,
     blocked_at    TEXT,
     created_at    TEXT NOT NULL,
     last_seen_at  TEXT
   );
   INSERT INTO bot_users (telegram_id, name, created_at, last_seen_at)
     SELECT telegram_id, name, created_at, created_at FROM users WHERE telegram_id IS NOT NULL;
   ALTER TABLE payments ADD COLUMN bot_messages TEXT;`,
  // Characters a subscriber translated and spell-checked each day without units (products.ts DAILY_CHARS).
  `CREATE TABLE daily_chars (
     user_id TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     day     TEXT NOT NULL,
     product TEXT NOT NULL,
     kind    TEXT NOT NULL,
     chars   INTEGER NOT NULL DEFAULT 0,
     PRIMARY KEY (user_id, day, product, kind)
   );
   -- Saved plans still at the old defaults (90/185/380) take the new ones; changed ones stay.
   UPDATE app_settings SET value = json_set(value, '$.word.tiers.basic.monthlyUnits', 65, '$.word.tiers.standard.monthlyUnits', 160, '$.word.tiers.pro.monthlyUnits', 355)
     WHERE key = 'plans' AND json_extract(value, '$.word.tiers.basic.price') = 49000 AND json_extract(value, '$.word.tiers.basic.monthlyUnits') = 90 AND json_extract(value, '$.word.tiers.standard.price') = 99000 AND json_extract(value, '$.word.tiers.standard.monthlyUnits') = 185 AND json_extract(value, '$.word.tiers.pro.price') = 199000 AND json_extract(value, '$.word.tiers.pro.monthlyUnits') = 380;
   UPDATE app_settings SET value = json_set(value, '$.excel.tiers.basic.monthlyUnits', 65, '$.excel.tiers.standard.monthlyUnits', 160, '$.excel.tiers.pro.monthlyUnits', 355)
     WHERE key = 'plans' AND json_extract(value, '$.excel.tiers.basic.price') = 49000 AND json_extract(value, '$.excel.tiers.basic.monthlyUnits') = 90 AND json_extract(value, '$.excel.tiers.standard.price') = 99000 AND json_extract(value, '$.excel.tiers.standard.monthlyUnits') = 185 AND json_extract(value, '$.excel.tiers.pro.price') = 199000 AND json_extract(value, '$.excel.tiers.pro.monthlyUnits') = 380;`,
  // The user's glossary: term pairs translations must use (me/glossary.ts).
  `CREATE TABLE glossary (
     id          TEXT PRIMARY KEY,
     user_id     TEXT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
     source      TEXT NOT NULL,
     source_lang TEXT NOT NULL,
     target      TEXT NOT NULL,
     target_lang TEXT NOT NULL,
     updated_at  TEXT NOT NULL
   );
   CREATE INDEX glossary_user ON glossary(user_id, updated_at);`,
  // Google sign-in in the user's own browser (auth/browser.ts): the pane polls the request.
  `CREATE TABLE browser_requests (
     id          TEXT PRIMARY KEY,
     secret_hash TEXT NOT NULL,
     code        TEXT NOT NULL,
     lang        TEXT NOT NULL,
     status      TEXT NOT NULL,
     user_id     TEXT REFERENCES users(id) ON DELETE CASCADE,
     error_code  TEXT,
     created_at  TEXT NOT NULL,
     expires_at  TEXT NOT NULL
   );
   CREATE INDEX browser_requests_created ON browser_requests(created_at);
   ALTER TABLE oauth_states ADD COLUMN browser_id TEXT;`,
];

export function migrate(db: Db): void {
  const row = db.prepare("PRAGMA user_version").get() as { user_version: number };
  for (let v = row.user_version; v < MIGRATIONS.length; v++) {
    db.exec("BEGIN");
    try {
      db.exec(MIGRATIONS[v] as string);
      db.exec(`PRAGMA user_version = ${v + 1}`);
      db.exec("COMMIT");
    } catch (err) {
      db.exec("ROLLBACK");
      throw err;
    }
  }
}

export function openDb(path: string): Db {
  if (path !== ":memory:") mkdirSync(dirname(path), { recursive: true });
  const db = new DatabaseSync(path);
  db.exec("PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON; PRAGMA busy_timeout = 5000; PRAGMA synchronous = NORMAL;");
  migrate(db);
  return db;
}

/** Run `fn` in one transaction. */
export function tx<T>(db: Db, fn: () => T): T {
  db.exec("BEGIN IMMEDIATE");
  try {
    const out = fn();
    db.exec("COMMIT");
    return out;
  } catch (err) {
    db.exec("ROLLBACK");
    throw err;
  }
}

export const nowIso = () => new Date().toISOString();
export const isoIn = (ms: number) => new Date(Date.now() + ms).toISOString();

/** Delete expired rows; run periodically. */
export function sweep(db: Db): void {
  const now = nowIso();
  db.prepare("DELETE FROM sessions WHERE expires_at < ?").run(now);
  db.prepare("DELETE FROM oauth_states WHERE expires_at < ?").run(now);
  db.prepare("DELETE FROM device_holds WHERE expires_at < ?").run(now);
  db.prepare("DELETE FROM device_swaps WHERE at < ?").run(isoIn(-90 * 24 * 3600_000));
  db.prepare("DELETE FROM telegram_requests WHERE expires_at < ?").run(isoIn(-24 * 3600_000));
  db.prepare("DELETE FROM browser_requests WHERE expires_at < ?").run(isoIn(-24 * 3600_000));
  db.prepare("DELETE FROM daily_chars WHERE day < ?").run(isoIn(-7 * 24 * 3600_000).slice(0, 10));
  // Receipt files are kept for a year (privacy policy, section 6); the payment or donation row, with
  // its sum, date and receipt hash (one receipt pays once), stays.
  const receiptCutoff = isoIn(-RECEIPT_KEEP_DAYS * 24 * 3600_000);
  db.prepare("DELETE FROM payment_receipts WHERE payment_id IN (SELECT id FROM payments WHERE created_at < ?)").run(receiptCutoff);
  db.prepare("DELETE FROM donation_receipts WHERE donation_id IN (SELECT id FROM donations WHERE created_at < ?)").run(receiptCutoff);
}

/** How long payment and donation receipt files are kept. */
export const RECEIPT_KEEP_DAYS = 365;
