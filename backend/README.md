# qalam ai backend (placeholder)

Reserved for the future **FastAPI** service (Python 3.11+, PostgreSQL, Redis).
Nothing is implemented yet; see `docs/ARCHITECTURE.md` §6 for the planned API.

The backend is the **only** place where AI and translation provider API keys
will live (in `backend/.env`, never committed). The Word add-in talks to it
over HTTPS via `VITE_API_BASE_URL`.

## Sign-in contract (already used by the add-in)

The add-in's Account screen (`src/modules/account`) speaks the same auth API as
the qalam-ai web app, so one account works in both. Paths are relative to
`VITE_API_BASE_URL` (e.g. `https://api.qalam.ai/api/v1`). Requests send
`X-Lang: uz|en|ru`; errors are `{ "error": { "code", "message" } }`.

| Method | Path | Body | Answer |
| --- | --- | --- | --- |
| POST | `/auth/login` | `{ login, password }` | `{ accessToken, user }` |
| POST | `/auth/register` | `{ login, password, name? }` | `{ accessToken, user }` |
| POST | `/auth/refresh` | — (httpOnly refresh cookie) | `{ accessToken, user }` |
| POST | `/auth/logout` | — | — |
| POST | `/auth/telegram/start` | `{ phone, mode }` | `{ id, botUrl, phone }` |
| GET | `/auth/telegram/{id}` | — | `{ status: pending\|opened\|verified\|expired, code? }` |
| POST | `/auth/telegram/{id}/verify` | `{ code, mode, name? }` | `{ accessToken, user }` |
| GET | `/auth/google?mode=&lang=&client=office` | — | opens in an Office dialog (see below) |

`login` is an e-mail or `+998XXXXXXXXX`. Error codes the UI reacts to:
`ACCOUNT_EXISTS`, `ALREADY_SIGNED_IN` (offers «Kiriş»), `ACCOUNT_NOT_FOUND`
(offers «Hisob yaratiş»), `TG_EXPIRED`, `TG_TOO_MANY`.

What the server must still do for the add-in (not needed by the web app):

- **CORS with credentials** for the add-in's origin (`https://localhost:3000`
  in development, the production add-in host later), and the refresh cookie as
  `SameSite=None; Secure`, because the task pane is a different origin.
- **Google with `client=office`:** finish the OAuth trip on a page served from
  the API's origin that calls `Office.context.ui.messageParent(JSON.stringify({ accessToken, user }))`
  (or `{ error: { code, message } }`). The add-in ignores messages from any other
  origin and validates the shape. The API's domain must be listed in the
  manifest's `<AppDomains>`.

The access token is kept only in memory in the add-in; nothing auth-related is
written to localStorage (only the "fill the Telegram code automatically" preference).
