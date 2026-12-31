# qalamly — landing

Static site for the Word and Excel add-ins, no third-party requests (fonts are self-hosted).
The Uzbek pages are written here; `npm run site:build` writes the whole site to `dist-site/`, with one
folder per language: `/kaa/` (Karakalpak), `/kk/`, `/ky/`, `/tg/`, `/ru/`, `/en/`. To see it: `npx serve dist-site` or
`python3 -m http.server -d dist-site`.

| File | What |
|---|---|
| `index.html` | Landing page |
| `privacy.html` | Privacy policy (AppSource requires one) |
| `install.html` | Install guide with video, opened from the menu (`?app=excel`, `?app=ppt`, `&os=win`, `mac` or `web`). Its texts are the `in.*` keys |
| `support.html` | Install guide, beta manifest instructions, troubleshooting (AppSource requires a support URL) |
| `assets/site.js` | Language menu, product mock, tabs, install buttons, prices |
| `texts.mjs` | Russian and English texts (build only, not published) |
| `texts/*.mjs` | Karakalpak, Kazakh, Kyrgyz and Tajik: titles, texts and the support, privacy and terms documents, one file per language (build only) |
| `assets/site.css` | Styles (same design language as the add-in and the qalamly web app) |
| `assets/doc.js`, `assets/doc.css` | The landing page: it is a document that qalamly edits. The first sheet turns into Word, Excel and PowerPoint; the pane's buttons change the page itself. Texts the script says are at its top (`SAYS`) |
| `assets/install.js`, `assets/install.css` | The guide's choices and its Windows and browser videos, played by `assets/guide.js`. `WORDS` holds what Office and Windows call each button in Russian and Uzbek; a `data-u` in a text is a button's English name and is shown in the visitor's Office language |
| `assets/snow.js`, `assets/snow.css` | New Year on every page (on support, privacy, terms, install and 404 about half the snow, no ornaments), only from 15 December to 14 January (`?snow=1` / `?snow=0` to force): falling snow, snow on the first sheet, the pane and the button, ornaments under the tabs, a hat on the pen. The header button turns the snow off. snow.css is loaded by the script only in season |
| `assets/get.css` | The install section (`#ornatis`): three drawn steps for Windows, Mac and the browser |
| `assets/page.js`, `assets/page.css` | Support, privacy, terms and 404 in the landing's look: a Word sheet on the desk, the dark pane holds the contents and its pen sits on the section being read. The script cuts each article into sections at its `h3`s, so the per-language documents in `texts/` need no special markup. New texts are the `pg.*` keys |

The Uzbek text is in the HTML. Russian and English are in `texts.mjs` (`T.ru`, `T.en`), keyed by each
element's `data-i18n`; `data-i18n-attr="name:key"` does the same for an attribute (`aria-label`, `data-tell`).
The other languages are in `texts/<code>.mjs`. When a text changes, change it in all of them: a missing key
stops the build, an outdated one does not.

To add a language: a file in `texts/`, its lines at the top of `scripts/build-site.mjs`, `LANGS` in `assets/site.js`,
`SAYS` in `assets/doc.js`, `TX` and `MX` in `assets/guide.js`, the menu in the five pages, `assets/og-<code>.png`,
and the redirect in `deploy/nginx.conf`.

## Search engines

`scripts/build-site.mjs` adds to every page its canonical address, hreflang links, social preview
(`assets/og-*.png`, drawn from `assets-src/og.html`) and structured data, and writes `robots.txt` and
`sitemap.xml` (with each page's last change from git).

For answer engines (Google AI answers, ChatGPT, Perplexity, Claude, Yandex) the structured data of the landing
page carries what the page says: the questions of `#savollar` as FAQPage, the rows of `#imkoniyatlar` as
features, and the plans of `#narxlar` with the default prices in the HTML. The same goes into `/llms.txt` (a
map of the site) and `/llms-full.txt` (features, prices, questions and the install guide in English, Uzbek and
Russian). Nothing is written twice: change the page and they follow. `robots.txt` names the AI crawlers it lets in.
After a deploy, `npm run site:indexnow` tells Bing and Yandex which pages changed (the key file is in the build).

Russian and English titles and descriptions are at the top of that script; the Uzbek
ones are in the pages. The site's Uzbek is in the common spelling (oʻ, gʻ, sh, ch), because that is what people
type into Google; the add-in itself keeps the new Latin (ö, ğ, ş, ç).
Never choose the language from the browser's language: Googlebot's browser is English.

## Before publishing

1. **Manifest for the beta download.** From the repository root:

   ```sh
   npm run manifest:prod -- --addin https://addin.example.uz --api https://api.example.uz --out landing/manifest.xml
   ```

   `landing/manifest.xml` is generated, not committed.
2. **Store link.** Once the add-in is approved in AppSource, set `STORE_URL` at the top of
   `assets/site.js`: every install button then opens the store, and the download steps (`data-beta`,
   `data-dev`) give way to the store texts (`data-store`). Rewrite the
   question about the downloaded file (`d.q2`, `d.a2`) then.
3. **Contacts.** Telegram links point to `t.me/omadbek_egamberdiyev` (support) and `t.me/qalamai_uz`
   (channel). Change them in the three HTML files if needed.
4. **Privacy policy.** Written from what the backend actually stores. Have it checked against
   Uzbekistan's personal data law and add the operator's legal name before going public.

## Serving

Any static host works. With nginx, on the same server as the add-in and the API:

```nginx
server {
  server_name example.uz;
  root /var/www/qalam-landing;   # contents of this folder
  index index.html;
  location /assets/ { expires 30d; add_header Cache-Control "public"; }
  location = /manifest.xml { types { } default_type application/xml; add_header Content-Disposition 'attachment; filename="qalamly.xml"'; }
}
```

Local preview: `python3 -m http.server 8765` in this folder, then open http://localhost:8765.
