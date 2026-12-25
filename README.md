# qalamly for Microsoft Word

**qalamly: Your Intelligent Office Assistant.** A Microsoft Word add-in for
translation, Uzbek Cyrillic ↔ Latin transliteration, AI writing, templates and
document formatting. Interface language: Uzbek (English and Russian prepared).

> **Status: Stage 2 (interface).** The task pane has the full qalamly interface:
> header with account and settings, navigation, and screens for AI Chat, Translation,
> Cyrillic ↔ Latin, Templates (19 templates, searchable), AI Writer and Formatting
> (configurable academic preset), plus Settings (interface language uz/en/ru,
> Word connection status) and Account/Subscription.
>
> **What works today:** navigation, language switching (remembered), template search
> and filtering, formatting settings editor, Word host detection, and the
> Cyrillic ↔ Latin converter on typed or pasted text (current Latin, new Latin
> Ö/Ğ/Ş/Ç and Cyrillic; offline, rule-based, ported from qalam-ai's `shared/alifbo.js`,
> covered by unit tests). In Word it also works on the document: take the selected
> text, replace the selection in place, convert the whole document (after a
> confirmation), or insert the result after the selection. Replacement goes word by
> word, so bold/italic/fonts are kept, and Word's undo reverts it.
> **Account:** sign in / sign up as on qalam-ai (e-mail or phone + password,
> Google via an Office dialog, Telegram bot code). Validation runs locally; the
> requests need a configured server (`VITE_API_BASE_URL`), see `backend/README.md`
> for the contract. Not yet tested against a live server.
> **Not yet functional (clearly labelled in the UI):** anything that changes the
> document (stages 3–8) and anything that needs the backend (AI, translation,
> sign-in, subscription). Those buttons are disabled and the screen says why;
> nothing is simulated. See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

## Requirements

- Node.js 20.19+ (tested with Node 24) and npm
- Microsoft Word: Windows (Microsoft 365 / 2016+), Mac (16.x+), or Word on the web
- macOS/Windows: permission to trust a local development certificate

## Quick start (Word for Mac)

```bash
npm install
npm run certs:install   # once: creates + trusts the localhost HTTPS certificate
npm run start:mac       # starts the HTTPS dev server and sideloads into Word
```

`certs:install` triggers a macOS password dialog to trust the
"Developer CA for Microsoft Office Add-ins" certificate. **Run it in your own
Terminal** so you can approve the dialog. Without that trust, Word's task pane
cannot load `https://localhost:3000`.

Word opens a document with qalamly already loaded. Later, open it via
**Home → qalamly**. Stop with `npm run stop`.

### Manual sideload (alternative)

```bash
npm run dev    # https://localhost:3000
cp manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/
```

Restart Word, then **Insert → Add-ins → My Add-ins → Developer Add-ins → qalamly**.

### Word on the web

`npm run start:web` (you'll be asked for a document URL), or upload `manifest.xml` via
**Insert → Add-ins → My Add-ins → Upload My Add-in** while `npm run dev` is running.

### Windows

`npx office-addin-debugging start manifest.xml desktop --app word --dev-server "npm run dev" --dev-server-port 3000`

### Excel

The same task pane runs in Excel: it sees the host and shows the Excel assistant (chat that
changes the workbook, and cell review). Excel has its own manifest, `manifest.excel.xml`.

- Mac: `npm run start:excel:mac`, or `npm run dev` and
  `cp manifest.excel.xml ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`, restart Excel,
  then **Insert → Add-ins → My Add-ins → Developer Add-ins → qalamly**.
- Web: `npm run start:excel:web`, or upload `manifest.excel.xml` via **Insert → Add-ins → Upload My Add-in**.
- Needs ExcelApi 1.7 (Excel 2019 or Microsoft 365). Actions that need newer API sets say so in the chat.

### PowerPoint

In PowerPoint the pane opens on the presentation builder: the open presentation is the template.
It reads the layouts and any designed sample slides, the AI writes an academic deck for them
(title, outline, introduction, sections, tables, pictures, conclusion, references, speaker notes),
and the slides are built from the template itself, so fonts, colours and layouts never change.
Pictures come from Wikimedia Commons with their credits, or from the user's own files. A copy of
the file taken before building puts everything back with one button. Manifest: `manifest.powerpoint.xml`.

- Mac: `npm run start:ppt:mac`, or `npm run dev` and
  `cp manifest.powerpoint.xml ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/`,
  restart PowerPoint, then **Insert → Add-ins → My Add-ins → Developer Add-ins → qalamly**.
- Web: `npm run start:ppt:web`, or upload `manifest.powerpoint.xml` via **Insert → Add-ins → Upload My Add-in**.
- Needs PowerPointApi 1.4 (PowerPoint 2021, Microsoft 365 or the web). Tables and pictures inside
  drawn frames use 1.8, sub-bullet levels and picture credits in alt text 1.10, where present.
  PowerPoint 2016/2019 (Internet Explorer pane) show where the builder works instead.

## Scripts

| Command | What it does |
|---|---|
| `npm run dev` | Vite dev server on `https://localhost:3000` |
| `npm run build` | Type-check, then production build to `dist/` |
| `npm run typecheck` | `tsc --noEmit` |
| `npm test` | Unit tests (Vitest) |
| `npm run validate` | Validate `manifest.xml` (uses Microsoft's online validation service) |
| `npm run certs:install` / `certs:verify` | Install / check dev HTTPS certificates |
| `npm run start:mac` / `start:web` | Dev server + sideload into Word |
| `npm run start:excel:mac` / `start:excel:web` | Dev server + sideload into Excel |
| `npm run validate:excel` | Validate `manifest.excel.xml` |
| `npm run validate:store` | Make and validate `docs/store/qalamly-store.xml`, the Word + Excel package for Microsoft's store (kit: `docs/store/listing.md`) |
| `npm run stop` | Stop debugging and remove the sideloaded add-in |

Debugging aid: `OFFICEAI_LOG_REQUESTS=1 npm run dev` logs every request, to
confirm Word's web view is loading the task pane.

## Configuration

Copy `.env.example` to `.env`:

| Variable | Meaning |
|---|---|
| `VITE_API_BASE_URL` | HTTPS URL of the qalamly backend (empty = not connected) |

**Never put API keys in `.env` for the frontend.** Every `VITE_*` value is
compiled into the JavaScript that runs in Word. Provider keys belong only in the backend.

## Project structure

```
manifest.xml        Office add-in manifest (XML, dev URLs → localhost:3000)
taskpane.html       Task pane entry      commands.html   Ribbon function file
src/
  taskpane/         App entry + shell
  components/       Shared UI (Header, NavBar, ViewLayout, ScopeSelector, PreviewBox, FeatureNotice, …)
  modules/          chat, translation, transliteration, templates, writer, formatting, settings, account
                    (each: View component + pure logic such as catalog.ts, presets.ts, languages.ts)
  services/office   Office.js access (host detection; Word operations from Stage 3)
  services/api      Backend config + HTTP client
  services/ai, services/translation
  hooks/  i18n/  styles/  types/  utils/
public/assets/      Ribbon icons (rebuild: node scripts/render-icons.mjs assets-src/brand/qalam-favicon.svg public/assets 16 32 64 80 128)
backend/            Node.js API server (accounts, AI, translation): see backend/README.md
docs/ARCHITECTURE.md
```

## Production deployment

1. `npm run build` and host `dist/` on an HTTPS origin.
2. In `manifest.xml`, replace every `https://localhost:3000` with that origin.
3. Bump `<Version>` (must be ≥ 1.0), run `npm run validate`, then distribute via
   Microsoft 365 admin center (centralized deployment) or AppSource.

## Troubleshooting

- **Task pane blank / "can't open add-in"**: the certificate isn't trusted. Check
  `security dump-trust-settings` lists "Developer CA for Microsoft Office Add-ins";
  if not, run `npm run certs:install` in Terminal and approve the dialog.
  (`certs:verify` only checks the certificate is in the keychain, not that it is trusted.)
  If the dialog never appears, trust it manually: **Keychain Access → login →
  "Developer CA for Microsoft Office Add-ins" → Trust → When using this certificate:
  Always Trust**, close and enter your password. Then quit Word (⌘Q) and reopen it.
- **Port 3000 in use**: stop the other process; the manifest expects port 3000.
- **Add-in doesn't appear in Mac Word**: confirm the manifest is in
  `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` and restart Word.
- **Stale UI**: clear Office's cache: `rm -rf ~/Library/Containers/com.microsoft.Word/Data/Library/Caches/*`
  (with Word closed).
