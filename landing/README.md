# qalamly — landing

Static site for the Word and Excel add-ins: no build step, no third-party requests
(fonts are self-hosted). Three pages, each in Uzbek, Russian and English:

| File | What |
|---|---|
| `index.html` | Landing page |
| `privacy.html` | Privacy policy (AppSource requires one) |
| `support.html` | Install guide, beta manifest instructions, troubleshooting (AppSource requires a support URL) |
| `assets/site.js` | Russian and English texts, language switch, product mock, tabs, menu |
| `assets/site.css` | Styles (same design language as the add-in and the qalamly web app) |
| `assets/hero.js`, `assets/hero.css` | The hero: one window that turns into Word, Excel and PowerPoint |
| `assets/excel.css` | The app stage (`.xl`, colours as `--st-*` variables) and the Excel section (`#excel`) |
| `assets/stage.css` | The Word (`#word`) and PowerPoint (`#powerpoint`) stages: their colours and canvases |
| `assets/stage.js` | Plays the live chat demo of every stage; the tool cards light up under the pointer |

The Uzbek text is in the HTML. Russian and English are in `assets/site.js` (`T.ru`, `T.en`),
keyed by each element's `data-i18n`. `?lang=ru` opens a page in a given language.

## Before publishing

1. **Manifest for the beta download.** From the repository root:

   ```sh
   npm run manifest:prod -- --addin https://addin.example.uz --api https://api.example.uz --out landing/manifest.xml
   ```

   `landing/manifest.xml` is generated, not committed.
2. **Store link.** Once the add-in is approved in AppSource, set `STORE_URL` at the top of
   `assets/site.js`: every “Add to Word” button then opens the store and the beta box disappears.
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
