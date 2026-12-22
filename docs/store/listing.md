# qalamly: Microsoft store (AppSource) listing

Everything to paste into Partner Center → Marketplace offers → New offer → Office add-in.

**One offer for Word and Excel.** Store policy 100.2.4 wants related versions of a product under one
listing, so the earlier plan of two offers (Word, Excel) is dropped. PowerPoint joins the same offer
as an update once the pane supports it.

Policies: https://learn.microsoft.com/en-us/legal/marketplace/certification-policies
Checklist: https://learn.microsoft.com/en-us/partner-center/marketplace-offers/checklist
(both read 2026-12-19)

## Before submitting

1. **Partner Center account** in the Microsoft 365 and Copilot program. Microsoft asks for a company
   account and a work (Microsoft Entra ID) sign-in; a personal email does not work. The legal name and
   address must match the state business register.
2. **Publisher name.** `<ProviderName>` in `manifest.store.xml` is `qalamly` and must match the
   Publisher name in Partner Center. If the account gets another name, change the manifest to it.
3. **Reviewer account**: sign in with it once in Word and in Excel (see `certification-notes.md`).
4. Do not tick the iOS/Android option: the pane sells subscriptions, and the store's mobile rules
   do not allow that.

## Package

- Upload `docs/store/qalamly-store.xml`. `npm run validate:store` makes it from `manifest.store.xml`
  and checks it with Microsoft's validator. Do not upload `manifest.store.xml`: it points to localhost.
- Raise `<Version>` in `manifest.store.xml` before every resubmission; never change its `<Id>`.
- Changes to the web app need no resubmission.

## Properties

- Categories (2 at most): Productivity · Document Review
- Privacy policy: https://qalamly.uz/privacy.html
- Terms of use (own EULA): https://qalamly.uz/terms.html
- Support / help: https://qalamly.uz/support.html
- Pricing: free to install. Monthly subscriptions for more AI requests are sold in the add-in (card
  transfer, approved by the qalamly team; one subscription per app). Tick the **additional purchase**
  box in Product setup, so the listing says so.
- Listing languages: English is required. Add Russian if Partner Center offers it; Uzbek probably is
  not in its list. The add-in itself opens in Uzbek, Russian or English.

## Images

- Logo: `docs/store/logo-300.png` (300 × 300 PNG; 216 to 350 allowed)
- Screenshots (1280 × 720 PNG, the size the policy asks for), in this order:
  1. `screenshots/1-chat.png`: AI Chat in Word
  2. `excel/screenshots/1-chat.png`: AI Chat in Excel
  3. `screenshots/2-cyrillic-latin.png`: Cyrillic ↔ Latin
  4. `excel/screenshots/2-formulas.png`: Formulas
  5. `screenshots/4-templates.png`: Templates

---

## English

**Name:** qalamly

**Summary** (100 characters max):
AI assistant for documents and spreadsheets in Uzbek, Russian and English: write, translate, format.

**Description:**

qalamly is an AI assistant that works inside Word and Excel, made for people who write in Uzbek, Russian and English. Ask in plain words, and it makes the change in your file.

In Word:
• AI Chat: ask for a change in plain words ("make this paragraph formal", "add a table of contents") and qalamly applies it to your document.
• Translate: translate the selected text or the whole document between Uzbek, Russian, English, Turkish, German, Italian and French, keeping the formatting.
• Cyrillic ↔ Latin: convert Uzbek text between Cyrillic and Latin script, the current Latin and the new Latin alphabet (Ö, Ğ, Ş, Ç). Bold, italics and fonts are kept, and Word's Undo reverts it. Works offline, without an account.
• AI Writer: draft new text, continue, expand, summarise or reword it, or make it formal or simpler. You see the result before anything changes in the document.
• Templates: start official papers, business documents and personal letters from ready templates, filled in by AI.
• Review: check spelling, and compare two versions of a document.
• Document from a picture or PDF: turn a photo or a scanned page into an editable Word document.
• A document for everyone on a list: fill a Word template from each row of an Excel or CSV list.
• Format: apply consistent page, font and paragraph settings in one click.

In Excel:
• AI Chat: ask for what you need ("add a total row", "make a chart of sales by region", "build a pivot table", "remove duplicate rows") and qalamly does it in the workbook. Every change can be undone in one click.
• Formulas: describe a formula in words and qalamly writes it into the cell, or ask it to explain an existing one. A library of 102 functions with descriptions: fill in the fields and a working formula goes into the cell. Quick totals in one click.
• Format and clean: number formats (so'm, dollar, percent, date, thousands), a neat table or report style, borders, autofit, frozen header, data bars and colour scales; remove extra spaces, duplicates and numbers stored as text.
• Templates: a new sheet in one click with formulas, formats and charts ready: monthly budget, invoice, payroll, inventory, attendance sheet, loan calculator, task tracker and sales report.
• Translate: translate text cells between Uzbek, Russian, English, Turkish, German, Italian and French. Formulas, numbers and dates are left alone.
• Review: check the spelling of text cells, compare two sheets, and convert Uzbek cells between Cyrillic and Latin script.

Pricing: installing qalamly is free. Cyrillic ↔ Latin, formatting, Excel templates and the function library need no account. The AI features need a free qalamly account, which gets a limited number of free AI requests a day and a month in each app. For more AI requests you can buy a monthly subscription in the add-in, separately for Word and for Excel.

AI: answers are generated by an AI model (Claude by Anthropic) and can contain mistakes, so check them before you use them. To report a wrong or inappropriate answer, write to us in the add-in: bell icon → Support.

Privacy: text leaves your file only when you run an AI action, and only the part you chose. It is used to answer your request; the file itself is not stored. Your chat history is kept in your account so it shows on all your devices, and you can delete it or turn sync off in History. Details: https://qalamly.uz/privacy.html

Requirements: Word or Excel 2016 or later on Windows and Mac (2016, 2019, 2021, 2024, Microsoft 365), or on the web.

This add-in is available in English, Russian and Uzbek.

**Search keywords** (not the name or a category): Uzbek · Transliteration · Translation

---

## Русский

**Название:** qalamly

**Краткое описание** (до 100 символов):
AI-помощник для документов и таблиц: тексты, перевод, формулы, шаблоны, кириллица ↔ латиница.

**Описание:**

qalamly — AI-помощник, который работает прямо в Word и Excel. Он создан для тех, кто пишет на узбекском, русском и английском. Опишите задачу простыми словами, и он сам внесёт изменения в файл.

В Word:
• AI-чат: попросите изменить документ простыми словами («сделай абзац официальнее», «добавь оглавление») — qalamly внесёт правку сам.
• Перевод: выделенный текст или весь документ между узбекским, русским, английским, турецким, немецким, итальянским и французским с сохранением форматирования.
• Кириллица ↔ латиница: узбекский текст между кириллицей, текущей латиницей и новой латиницей (Ö, Ğ, Ş, Ç). Жирный, курсив и шрифты сохраняются, отмена — через «Отменить» в Word. Работает без интернета и без учётной записи.
• AI-автор: новый текст, продолжение, расширение, краткое изложение, перефразирование, официальный или простой стиль. Вы видите результат до того, как документ изменится.
• Шаблоны: официальные бумаги, деловые документы и личные письма из готовых шаблонов, которые заполняет AI.
• Проверка: орфография и сравнение двух версий документа.
• Документ из фото или PDF: превращает фотографию или скан в редактируемый документ Word.
• Документ для каждого из списка: заполняет шаблон Word по каждой строке списка Excel или CSV.
• Форматирование: единые настройки страницы, шрифта и абзацев в один клик.

В Excel:
• AI-чат: попросите то, что нужно («добавь строку итогов», «построй диаграмму продаж по регионам», «сделай сводную таблицу», «удали повторяющиеся строки»), и qalamly сделает это в книге. Любое изменение отменяется одной кнопкой.
• Формулы: опишите формулу словами, и qalamly запишет её в ячейку, или попросите объяснить готовую. Библиотека из 102 функций с описаниями: заполните поля, и рабочая формула попадёт в ячейку. Быстрые итоги в один клик.
• Оформление и очистка: числовые форматы (сум, доллар, проценты, даты, тысячи), аккуратная таблица или стиль отчёта, границы, автоширина, закреплённая шапка, гистограммы и цветовые шкалы; удаление лишних пробелов, дубликатов и чисел, сохранённых как текст.
• Шаблоны: новый лист в один клик с готовыми формулами, форматами и диаграммами: месячный бюджет, счёт-фактура, ведомость зарплаты, складской учёт, табель, кредитный калькулятор, контроль задач и отчёт о продажах.
• Перевод: текстовые ячейки между узбекским, русским, английским, турецким, немецким, итальянским и французским. Формулы, числа и даты не меняются.
• Проверка: орфография текстовых ячеек, сравнение двух листов и перевод узбекских ячеек между кириллицей и латиницей.

Цена: установка qalamly бесплатна. Кириллица ↔ латиница, оформление, шаблоны Excel и библиотека функций работают без учётной записи. Для функций AI нужна бесплатная учётная запись qalamly: она получает ограниченное число бесплатных запросов AI в день и в месяц в каждом приложении. Для большего числа запросов можно купить месячную подписку в надстройке, отдельно для Word и для Excel.

AI: ответы создаёт модель искусственного интеллекта (Claude от Anthropic), в них возможны ошибки, поэтому проверяйте их. Сообщить о неверном или неприемлемом ответе можно в надстройке: значок колокольчика → «Поддержка».

Конфиденциальность: текст покидает файл только когда вы запускаете действие AI, и только выбранная вами часть. Он используется для ответа; сам файл не сохраняется. История чата хранится в вашей учётной записи, чтобы быть на всех ваших устройствах; её можно удалить или выключить синхронизацию в «Истории». Подробнее: https://qalamly.uz/privacy.html

Требования: Word или Excel 2016 и новее для Windows и Mac (2016, 2019, 2021, 2024, Microsoft 365), либо в браузере.

This add-in is available in English, Russian and Uzbek.

**Ключевые слова**: Uzbek · Транслитерация · Перевод
