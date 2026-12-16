# Notes for certification (paste into Partner Center → "Notes for certification")

The account below is a real production account on the Pro plan with no expiry (600 units a day).
Its password is NOT kept in this repository: the owner has it and pastes it into Partner Center.
To reset it, register a new reviewer account and set `plan = 'pro'`, `plan_expires_at = NULL`
for it in the `users` table (see `backend/src/auth/users.ts`, `currentPlan`).

---

Thank you for reviewing qalamly.

TEST ACCOUNT
Email: appsource-review@qalamly.uz
Password: <paste the password here>
The account is on the Pro plan, so the daily AI limit will not get in the way of testing.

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
- Sign-up is free at the same screen ("Create account"); new accounts get a free daily limit.
- Supported: Microsoft 365 and Word 2021 or later on Windows and Mac, and Word on the web. Word 2016 and 2019 open add-ins in Internet Explorer / legacy Edge, which the add-in cannot run in; there the pane shows a message explaining this and pointing to Word on the web instead of staying blank.
- The add-in sends document text to our server only when the user runs an AI action, and only the part they chose. Privacy policy: https://qalamly.uz/privacy.html
- Support: https://qalamly.uz/support.html · Contact: https://t.me/omadbek_egamberdiyev
