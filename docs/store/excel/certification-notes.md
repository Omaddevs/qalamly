# Notes for certification, Excel add-in (paste into Partner Center → "Notes for certification")

The reviewer account is the same as for the Word add-in: appsource-review@qalamly.uz. On production
it has Word and Excel subscriptions until 2099 and no device limit (`device_limit = 0`, "Cheklanmagan"
in the admin panel). Keep it that way: reviewers test on several machines, and the one-device rule
would block them. The password is NOT kept in this repository: the owner pastes it into Partner Center.

---

Thank you for reviewing qalamly for Excel.

TEST ACCOUNT
Email: appsource-review@qalamly.uz
Password: <paste the password here>
The account has an active Excel subscription, so the AI limit will not get in the way of testing. It can be used on any number of devices.

LANGUAGE
The add-in opens in English when Office runs in English. To change it: gear icon (top right of the pane) → Interface language → English / Русский / Özbekça.

HOW TO TEST
Before you start, type a small table into a sheet, for example:
Region | Q1 | Q2 / Tashkent | 120 | 140 / Samarkand | 90 | 95 / Bukhara | 70 | 82

1. Click Home → qalamly. The pane opens on "AI Chat".
2. Sign in: click the person icon (top right of the pane) → "Log in" → enter the email and password above → "Log in".
3. AI Chat: select the table, type "Add a total row with formulas and make a column chart" and send. qalamly makes the changes in the sheet. The "Undo" button under the answer reverts them (Excel's Ctrl+Z does not undo changes made by add-ins).
4. Formulas: select an empty cell under the table → "Formulas" tab → "Describe the formula in words" → type "Sum of Q1" → "Write the formula". The formula is written into the cell. Below it, the function library: pick a function (e.g. SUM), fill in the fields, and the formula goes into the cell.
5. Format: select the table → "Format" tab → "Smart table" or "Report style"; select the numbers → "Thousands". Each change has its own Undo.
6. Templates (no sign-in needed): "Templates" tab → "Monthly budget". A new sheet is added with formulas, formats and a chart; your data is not touched.
7. Translate: select the region names → "Translate" tab → To: Russian → "Translate". Text cells are translated; numbers and formulas stay.
8. Review: "Review" tab → "Spelling" → "Check"; "Compare" compares two sheets; "Cyrillic ↔ Latin" converts Uzbek text cells (works without signing in).

NOTES
- Signing in is needed only for the AI features (steps 3, 4 "with AI", 7 and the spelling check). Templates, Format, the function library and Cyrillic ↔ Latin work without an account.
- Sign-up is free on the same screen ("Create account"); every account gets a free daily number of AI requests. More requests are available through a monthly subscription, bought in the add-in ("Upgrade" button at the top of the pane). The test account already has one, so you do not need to buy anything.
- Supported: Microsoft 365 and Excel 2021 or later on Windows and Mac, and Excel on the web. Excel 2016 and 2019 open add-ins in Internet Explorer 11, where the main app cannot run; there the pane loads a lite version (sign-in, AI chat, translation, Cyrillic ↔ Latin and formulas on the selected cells) built for that engine with Office's Common API.
- The add-in sends cell contents to our server only when the user runs an AI action, and only the range they chose. Privacy policy: https://qalamly.uz/privacy.html
- Support: https://qalamly.uz/support.html · Contact: https://t.me/omadbek_egamberdiyev
