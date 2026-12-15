# qalam ai backend (placeholder)

Reserved for the future **FastAPI** service (Python 3.11+, PostgreSQL, Redis).
Nothing is implemented yet; see `docs/ARCHITECTURE.md` §6 for the planned API.

The backend is the **only** place where AI and translation provider API keys
will live (in `backend/.env`, never committed). The Word add-in talks to it
over HTTPS via `VITE_API_BASE_URL`.
