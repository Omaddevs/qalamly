# Notes for certification (paste into Partner Center → "Notes for certification")

The account below is a real production account. It has Word and Excel subscriptions until 2099
(rows in the `subscriptions` table, `product` = 'word' / 'excel') and no device limit
(`users.device_limit = 0`, "Cheklanmagan" in the admin panel). Keep it that way: reviewers test on
several machines, and the one-device rule would block them.
Its password is NOT kept in this repository: the owner has it and pastes it into Partner Center.
The Excel add-in's notes are in `docs/store/excel/certification-notes.md`.

---

Thank you for reviewing qalamly.

TEST ACCOUNT
Email: appsource-review@qalamly.uz
Password: <paste the password here>
The account has an active Word subscription, so the AI limit will not get in the way of testing. It can be used on any number of devices.

LANGUAGE
The add-in opens in English when Office runs in English. To change it: gear icon (top right of the pane) → Interface language → English / Русский / Özbekça.

HOW TO TEST
1. Open any Word document and click Home → qalamly. The pane opens on "AI Chat".
2. Sign in: click the person icon (top right of the pane) → "Log in" → enter the email and password above → "Log in".
3. AI Chat: select a paragraph, type "Make the selected paragraph formal" and send. qalamly shows the change and applies it to the document. Word's Undo (Ctrl+Z) reverts it.
4. Translate: select text in the document → "Translate" tab → "Take from Word" → choose a target language → "Translate" → "Replace original" (or "Insert into document").
5. Cyrillic ↔ Latin (works without signing in, offline): type or paste Uzbek Cyrillic text, e.g. "Ўзбекистон Республикаси", or select it in the document → "Cyrillic ↔ Latin" tab → the Latin text appears below → "Replace the selected text".
6. Templates: "Templates" tab → pick any template (e.g. a business letter) → enter a topic → qalamly writes the document → "Insert into this document".
7. AI Writer: "AI Writer" tab → "Generate text" → enter a topic → see the result → "Insert into document".
8. Review: "Review" tab → "Spelling" → "Check the document"; "Compare" compares two versions of a document.
9. Format: "Format" tab → review the page, font and paragraph settings → "Apply".

NOTES
- Signing in is needed only for the AI features (steps 3, 4, 6, 7 and 8). Cyrillic ↔ Latin and Format work without an account.
- Sign-up is free at the same screen ("Create account"); every account gets a free daily number of AI requests. More requests are available through a monthly subscription, bought in the add-in ("Upgrade" button at the top of the pane). The test account already has one, so you do not need to buy anything.
- Supported: Microsoft 365 and Word 2021 or later on Windows and Mac, and Word on the web. Word 2016 and 2019 open add-ins in Internet Explorer 11, where the main app cannot run; there the pane loads a lite version (sign-in, AI chat on the selection, translation, Cyrillic ↔ Latin) built for that engine with Office's Common API, and says that the full version is in Microsoft 365, Word 2021+ or Word on the web.
- The add-in sends document text to our server only when the user runs an AI action, and only the part they chose. Privacy policy: https://qalamly.uz/privacy.html
- Support: https://qalamly.uz/support.html · Contact: https://t.me/omadbek_egamberdiyev
