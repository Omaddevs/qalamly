# qalamly backend

The server behind the qalamly Word add-in: accounts (password, Telegram, Google), the AI
features (Claude), translation, and daily usage limits. It is the **only** place that holds
provider keys: the add-in talks to it over HTTPS via `VITE_API_BASE_URL`.

Node.js 22.13+ (tested on 24) · TypeScript · Fastify 5 · SQLite (`node:sqlite`, built into
Node, no database server) · Anthropic SDK.

## Running it

```bash
cd backend
npm install
cp .env.example .env        # then set JWT_SECRET and ANTHROPIC_API_KEY
npm run dev                 # watches and restarts; https://localhost:8787
```

In development the server uses the Office add-in dev certificate
(`~/.office-addin-dev-certs`, created by `npm run certs:install` in the add-in), so Word can
call it over HTTPS. Point the add-in at it in the project root's `.env`:

```bash
VITE_API_BASE_URL=https://localhost:8787
```

…and add `https://localhost:8787` to `<AppDomains>` in `manifest.xml` (needed for the Google
sign-in dialog).

| Command | |
|---|---|
| `npm run dev` | Development server with reload |
| `npm test` | Tests (in memory, no network, fake AI) |
| `npm run typecheck` | TypeScript |
| `npm run build` then `npm start` | Production build and start |

### Production

- `NODE_ENV=production`, a long random `JWT_SECRET`, `PUBLIC_URL` set to the public HTTPS
  address, `CORS_ORIGINS` set to the add-in's host.
- HTTPS: either `TLS_CERT_FILE` / `TLS_KEY_FILE`, or a reverse proxy in front with
  `TRUST_PROXY=1`.
- Keep `DATABASE_PATH` on persistent storage and back the file up (SQLite: copy it while
  the server runs with `sqlite3 qalam.db ".backup backup.db"`).
- Stop with SIGTERM: the server finishes open requests, stops the Telegram bot and closes
  the database.

## Configuration

All settings are environment variables, validated at startup (`src/config.ts`); a wrong
value stops the server with a message naming it. See `.env.example` for the full list.
Features turn on when their settings are present: no `ANTHROPIC_API_KEY` → AI endpoints
answer `AI_NOT_CONFIGURED`; no Telegram bot → `TG_NOT_CONFIGURED`; no Google client →
`GOOGLE_NOT_CONFIGURED`. `GET /health` reports which are on.

## API

JSON over HTTPS. Protected routes take `Authorization: Bearer <accessToken>`. Requests may
send `X-Lang: uz|en|ru`; error messages come back in that language. Every error is
`{ "error": { "code", "message" } }`.

### Accounts (same contract the add-in's Account screen uses)

| Method | Path | Body | Answer |
| --- | --- | --- | --- |
| POST | `/auth/register` | `{ login, password, name? }` | `{ accessToken, user }` |
| POST | `/auth/login` | `{ login, password }` | `{ accessToken, user }` |
| POST | `/auth/refresh` | — (httpOnly refresh cookie) | `{ accessToken, user }` |
| POST | `/auth/logout` | — | 204 |
| POST | `/auth/telegram/start` | `{ phone, mode }` | `{ id, botUrl, botUsername, phone }` |
| GET | `/auth/telegram/{id}` | — | `{ status: pending\|opened\|verified\|expired, code? }` |
| POST | `/auth/telegram/{id}/verify` | `{ code, mode, name? }` | `{ accessToken, user }` |
| GET | `/auth/google?mode=&lang=&client=office` | — | Office dialog flow (below) |
| POST | `/auth/browser/start` | `{ lang? }` | `{ id, secret, code, url, expiresAt }` |
| GET | `/auth/browser/{id}` | — | browser page: the code and a Google button |
| POST | `/auth/browser/{id}/status` | `{ secret }` | `{ status: pending\|done\|failed\|expired, error? }` |
| POST | `/auth/browser/{id}/finish` | `{ secret }` | `{ accessToken, user }` |
| GET | `/me` | — | `{ user }` |
| GET | `/me/subscription` | — | `{ plan, planExpiresAt, usage: { day, used, limit, remaining, resetsAt } }` |

`login` is an e-mail or a `+998XXXXXXXXX` number (any spelling of it). Codes the add-in reacts
to: `ACCOUNT_EXISTS`, `ACCOUNT_NOT_FOUND`, `TG_EXPIRED`, `TG_TOO_MANY`.

**Telegram:** the user opens `botUrl`, the bot asks them to share their contact, accepts only
their *own* contact with the same number, then sends a 6-digit code. The status endpoint
returns the code once verified, so the add-in can fill it in. A request lives 10 minutes,
allows 5 code attempts and works once; at most 5 requests per number per hour. The bot uses
long polling, so it needs no public webhook URL.

**Google:** authorization code flow with PKCE and a one-time `state`. The last page calls
`Office.context.ui.messageParent` with `{ accessToken, user }` or `{ error: { code, message } }`.
Sign-in finds the account by Google id, then by verified e-mail (and links Google to it); with
`mode=signup` it creates one. Google console: OAuth client "Web application", redirect URI
`<PUBLIC_URL>/auth/google/callback`.

**Google in the browser:** Office on a computer opens its dialog in its own window, without the
Google accounts saved in Chrome or Safari (and Office 2016/2019 opens it in Internet Explorer). There
the pane starts `/auth/browser/start`, opens `url` in the user's browser and shows `code`; the page
shows the same code and runs the Google flow above with `?browser=<id>`. Its callback only marks the
request done for that account (no session, no cookie in the browser). The pane polls `status` with
its `secret` (never in a URL) and calls `finish`, which starts the session in the pane, once. A
request lives 10 minutes; an unknown id or a wrong secret answers `SIGNIN_EXPIRED`.

### AI

Each call needs sign-in and takes units from the allowance of the app it comes from (the
`X-Qalam-App: word|excel` header; an Excel workbook or a formula is always Excel): first the units
left of that app's monthly subscription, else the app's free units this week (`FREE_WEEKLY_UNITS`, from Monday 00:00 UTC,
default 5, or the admin's value). See **Subscriptions and payments** below. A request costs by kind: write 1, template plan 1, template
section 3. Chat and translation are priced by size: chat is 2, +1 for each full 10 000
characters (messages, text files, document), +1 per image, +1 per started ~750 KB of PDF;
translation is 1 per started 2 000 characters. No request costs more than 30 (`COST` and
`SIZE` in `src/me/quota.ts`). A request that fails on the
AI side is given back. `GET /me/subscription` reports, for the app in the header, `usage.used`,
`limit`, `remaining` (free units today), `requests`, the `cost` table, and `usage.products`: each
app's free units, subscription and units available now.

### Subscriptions and payments

Word and Excel (PowerPoint later) are sold separately, by the month (`src/billing/`). A
subscription per user and app holds an end date and the AI units left. Paying is a card transfer,
as in QalamAI: the add-in shows the team's cards and the sum (the app's price + the buyer's own
last söm, 1–999, so a receipt points to its account); the buyer uploads the receipt; the team is
told in Telegram (`PAYMENTS_CHAT_ID`); an admin approves it in the panel (Toʻlovlar) and the app
gets 30 days and its monthly units, added on top of a running subscription (so a user whose units
ran out can pay for the next month at once). Prices, monthly units, free units a week and the
cards are set in the panel (Sozlamalar); defaults and the cost reasoning are in
`src/billing/products.ts`.

| Method | Path | Body | Answer |
| --- | --- | --- | --- |
| GET | `/billing` | — | `{ products, cards, tail, receiptMaxMb, usage, payments }` |
| POST | `/billing/payments` | `{ product, method: humo\|uzcard\|visa, receipt: { data: base64 }, note? }` | `{ payment }` (201) |

Admin: `GET /admin/payments?status=`, `GET /admin/payments/:id/receipt`,
`POST /admin/payments/:id/approve`, `POST /admin/payments/:id/reject { reason }`,
`POST /admin/users/:id/subscription { action: add\|set\|end, product, … }`,
`PUT /admin/settings/plans`, `PUT /admin/settings/cards`.

| Method | Path | Body | Answer |
| --- | --- | --- | --- |
| POST | `/ai/chat` | `{ messages: [{ role: "user"\|"assistant", text }], document? }` | `{ message: { role, text }, truncated }` |
| POST | `/ai/chat/stream` | same | `text/event-stream`: `delta {text}`… then `done {message, truncated}` or `error {error}` |
| POST | `/ai/write` | `{ operation, text?, instructions? }` | `{ text, truncated }` |
| POST | `/translate` | `{ texts: string[], source: "auto"\|lang, target: lang }` | `{ translations: string[] }` |
| POST | `/ai/template/plan` | `{ template, topic, details?, lang: "uz"\|"ru"\|"en" }` (long works only) | `{ plan: { title, sections[] } }` |
| POST | `/ai/slides/stream` | `{ topic, details?, lang, level?, slides: 5–30, images?, author?, template, sources? }` (PowerPoint; always charged to PowerPoint) | SSE: `delta*` (the deck's JSON as it is written) then `done { deck }` or `error` |
| GET | `/media/images?q=` | — (signed in) | `{ images: [{ id, title, url, preview, width, height, author, license, page }] }` from Wikimedia Commons (Wikipedia lead pictures when Commons search is busy) |
| GET | `/media/image?url=` | — (signed in; Wikimedia file hosts only) | the picture's bytes |
| POST | `/ai/template/write/stream` | `{ template, topic, details?, lang, plan?, section? }` (long works: plan + section index; short documents: neither) | SSE: `delta*` then `done { text, truncated }` or `error` |

- `operation`: `generate` (needs `instructions`), `continue`, `expand`, `summarize`,
  `rewrite`, `academic`, `spelling`, `grammar`, `intro`, `conclusion`, `annotation`, `titles`
  (need `text`) — the same ids as `src/modules/writer/operations.ts`.
- Languages: `uz ru en tr de it fr` (as `src/modules/translation/languages.ts`).
- Limits: 40 chat messages of ≤ 8,000 characters, document ≤ 60,000, writer text ≤ 30,000,
  translation ≤ 5,000 characters in ≤ 100 items.
- AI errors: `AI_NOT_CONFIGURED`, `AI_BUSY` (rate limit or overload; try again),
  `AI_UNAVAILABLE`, `AI_REFUSED`, `AI_BAD_OUTPUT`; 429: `QUOTA_EXCEEDED` (free units today),
  `FREE_MONTH_EXCEEDED`, `FREE_PAUSED` (the budget for all free use), `SUB_UNITS_EXCEEDED`.

Model: Claude Sonnet 5.5 (`ANTHROPIC_MODEL`), streamed, with server-side refusal fallbacks
(beta `server-side-fallback-2026-07-01`, `fallbacks: "default"`): if the model declines a
request on safety grounds, the API reruns it on a fallback model in the same call. Document
text is passed inside `<document>` tags and the prompts tell the model to treat it as data,
not instructions.

### Admin panel (`/admin`)

The panel itself is a small site of its own (`src/admin`, `vite.admin.config.ts`), served by the
landing at `qalamly.uz/admin/` (`npm run admin:dev` → `https://localhost:3002/admin/` in
development; its origin must be in `CORS_ORIGINS`). Sign-in is one password: the first one
is `ADMIN_PASSWORD`, then it is changed in the panel (stored as a scrypt hash in `app_settings`;
changing it ends every other admin session). The session is a 12-hour JWT in an httpOnly,
SameSite=Strict cookie on `/admin`, signed with its own key; 10 wrong passwords in 15 minutes
lock sign-in. Changes must come from an allowed origin, and each one is written to `admin_audit`.

| Endpoint | What it does |
|---|---|
| `POST /admin/login`, `/logout`, `GET /admin/me`, `POST /admin/password` | admin session |
| `GET /admin/overview?days=` | dashboard: totals, daily series, sign-in methods, top users |
| `GET /admin/users?q&filter&method&sort&page&limit`, `GET /admin/users.csv` | list, search, export |
| `POST /admin/users` | create an account (login, password, plan) |
| `GET /admin/users/:id` | account, today's quota, 60 days of usage, sessions, its log |
| `PATCH /admin/users/:id` | name, email, phone, note, personal daily limit (`dailyUnits`, null = plan's) |
| `POST /admin/users/:id/plan` | `{ plan, days }` adds days, or `{ plan, expiresAt }` |
| `POST /admin/users/:id/password`, `/unlink` | set a password; remove Google / Telegram / password (never the last one) |
| `POST/DELETE /admin/users/:id/block` | block (ends every session at once) / unblock |
| `POST /admin/users/:id/logout`, `DELETE /admin/users/:id/sessions/:family` | sign out everywhere / one device |
| `POST /admin/users/:id/reset-usage` | today's units back to 0 |
| `DELETE /admin/users/:id` | delete, body `{ confirm: id }` |
| `GET /admin/audit`, `GET /admin/settings`, `PUT /admin/settings/limits` | log, settings, plan limits |

A blocked account gets `403 ACCOUNT_BLOCKED` on sign-in, refresh and every request.

### Telegram bot (`src/bot`)

Besides sign-in (`src/auth/telegram.ts`) the bot does part of what the QalamAI bot does, in Uzbek,
Russian and English: how to install, **Obunam** (each app's subscription and units; the account is
linked by sharing the phone number once), Kirill ↔ Lotin (offline), prices, and **Yordam**: text and
pictures join the add-in's support conversation, and the team's answers come back to the bot.

`/admin` in a private chat asks for the panel's password, then: statistics, waiting payments, a
message to everyone (copied or forwarded, confirmed first, can be stopped) and the list of bot
admins. Changing the panel password ends bot admins too. New payments go to the payments chat and to
every bot admin with **Tasdiqlash / Rad etish** buttons (**Bekor qilish** on one the AI check
approved); only bot admins may press them, and every copy shows the decision wherever it was made.
The receipt picture is never sent to Telegram, as the privacy policy says: a button opens the panel.

`src/bot/alifbo.ts` is a copy of the add-in's converter; a test fails when the two differ.

## Security

- **Passwords:** scrypt (N=2¹⁵, r=8, p=1, 16-byte salt), parameters stored with each hash.
- **Tokens:** access token = HS256 JWT, 15 minutes, kept only in the add-in's memory.
  Refresh token = 256-bit random, httpOnly + Secure + SameSite=None cookie scoped to
  `/auth`, stored only as a SHA-256 hash, **rotated on every use**; reusing an old one
  revokes the whole session chain.
- **CORS:** only `CORS_ORIGINS`, with credentials.
- **Rate limits:** 300 requests/min per IP overall, 10/min on password and code endpoints,
  30/min on AI endpoints.
- **Headers:** helmet (CSP `default-src 'none'`, nosniff, HSTS, …). The Google dialog page
  has its own nonce-based CSP.
- **Logs:** `Authorization`, cookies and `Set-Cookie` are redacted. Request bodies (passwords,
  document text) are never logged.
- **Input:** every body is validated with zod; sizes are capped; one error format.

## Layout

```
src/
  index.ts          start, graceful shutdown, hourly cleanup of expired rows
  app.ts            Fastify app: plugins, error handler, routes
  config.ts         environment → typed, validated config
  db.ts             SQLite, migrations (PRAGMA user_version)
  errors.ts         error codes and their uz/en/ru messages
  services.ts       wiring (replaced by fakes in tests)
  auth/             users, sessions/tokens, password routes, Telegram, Google, guard
  ai/               prompts, Claude client, AI routes
  me/               profile, plan and daily quota
  admin/            admin panel API: sign-in, accounts, statistics, log
  settings.ts       settings changed from the admin panel (app_settings)
test/               API tests through app.inject (no network)
```
