# Notes for certification (paste into Partner Center → "Notes for certification")

The account below is a real production account. It has Word, Excel and PowerPoint subscriptions until 2099
(rows in the `subscriptions` table, `product` = 'word' / 'excel' / 'powerpoint'; the powerpoint row
was added 2026-12-28) and no device limit
(`users.device_limit = 0`, "Cheklanmagan" in the admin panel). Keep it that way: reviewers test on
several machines, and the one-device rule would block them.
Its password is NOT kept in this repository: the owner has it and pastes it into Partner Center.
Paste only what is below the line.

---

Thank you for reviewing qalamly. It is one add-in for Word, Excel and PowerPoint: the same pane shows the tools of the app it is opened in.

TEST ACCOUNT
Email: appsource-review@qalamly.uz
Password: <paste the password here>
The account has active Word, Excel and PowerPoint subscriptions, so you do not need to buy anything. It can be used on any number of devices.

LANGUAGE
The add-in opens in English when Office runs in English. To change it: gear icon (top right of the pane) → Interface language → English / Русский / Özbekça.

HOW TO TEST IN WORD
1. Open any Word document and click Home → qalamly. The pane opens on "AI Chat".
2. Sign in: click the person icon (top right of the pane) → "Log in" → enter the email and password above → "Log in".
3. AI Chat: select a paragraph, type "Make the selected paragraph formal" and send. qalamly shows the change and applies it to the document. Word's Undo (Ctrl+Z) reverts it.
4. Translate: select text in the document → "Translate" tab → "Take from Word" → choose a target language → "Translate" → "Replace original" (or "Insert into document").
5. Cyrillic ↔ Latin (works without signing in, offline): type or paste Uzbek Cyrillic text, e.g. "Ўзбекистон Республикаси", or select it in the document → "Cyrillic ↔ Latin" tab → the Latin text appears below → "Replace the selected text".
6. Templates: "Templates" tab → pick any template (e.g. a business letter) → enter a topic → qalamly writes the document → "Insert into this document".
7. AI Writer: "AI Writer" tab → "Generate text" → enter a topic → see the result → "Insert into document".
8. Review: "Review" tab → "Spelling" → "Check the document"; "Compare" compares two versions of a document.
9. Format: "Format" tab → review the page, font and paragraph settings → "Apply".

HOW TO TEST IN EXCEL
Type a small table into a sheet, for example:
Region | Q1 | Q2 / Tashkent | 120 | 140 / Samarkand | 90 | 95 / Bukhara | 70 | 82
Click Home → qalamly and sign in with the same account (as in step 2).
10. AI Chat: select the table, type "Add a total row with formulas and make a column chart" and send. qalamly makes the changes in the sheet. The "Undo" button under the answer reverts them (Excel's Ctrl+Z does not undo changes made by add-ins).
11. Formulas: select an empty cell under the table → "Formulas" tab → "Describe the formula in words" → type "Sum of Q1" → "Write the formula". The formula is written into the cell. Below it, the function library: pick a function (e.g. SUM), fill in the fields, and the formula goes into the cell.
12. Format: select the table → "Format" tab → "Smart table" or "Report style"; select the numbers → "Thousands". Each change has its own Undo.
13. Templates (no sign-in needed): "Templates" tab → "Monthly budget". A new sheet is added with formulas, formats and a chart; your data is not touched.
14. Translate: select the region names → "Translate" tab → To: Russian → "Translate". Text cells are translated; numbers and formulas stay.
15. Review: "Review" tab → "Spelling" → "Check"; "Compare" compares two sheets; "Cyrillic ↔ Latin" converts Uzbek text cells (works without signing in).

HOW TO TEST IN POWERPOINT
Open PowerPoint with any design (a template, or Design → pick a theme on a blank presentation). Click Home → qalamly and sign in with the same account. The pane opens on "Presentation".
16. The "Template" card at the top shows what qalamly found in the open template (layouts, sample slides).
17. Enter a topic, e.g. "The water cycle", leave the level and 8–12 slides, keep "Add pictures" on, and click "Write the presentation". The slide titles appear while it writes (about a minute).
18. Review: each slide shows its text, table or picture. Use "Another picture" or "No picture" on a picture if you like, then click "Put it into PowerPoint". The slides are added in the template's own layouts; fonts and design are not changed. Speaker notes can be copied from each slide.
19. "Put it back as it was" on the last screen returns the presentation to how it was before.

NOTES
- Signing in is needed only for the AI features. Cyrillic ↔ Latin, Format, the Excel templates and the function library work without an account.
- Sign-up is free at the same screen ("Create account"); every account gets a limited number of free AI requests a week in each app. More requests are available through a monthly subscription per app, bought in the add-in ("Upgrade" button at the top of the pane) by card transfer.
- AI answers are generated by Claude (Anthropic). Users can report a wrong or inappropriate answer to us in the pane: bell icon → Support.
- Supported: Word and Excel 2016 or later on Windows and Mac, and on the web. PowerPoint: Microsoft 365 or Office 2024 on Windows and Mac, and PowerPoint on the web (PowerPointApi 1.4); older PowerPoint versions show a note saying what to update. Where Office opens add-ins in Internet Explorer 11 (2016, 2019), the pane loads a build of the same app made for that engine.
- The add-in sends document text or cell contents to our server only when the user runs an AI action, and only the part they chose. Privacy policy: https://qalamly.uz/privacy.html
- Support: https://qalamly.uz/support.html · Contact: https://t.me/omadbek_egamberdiyev
