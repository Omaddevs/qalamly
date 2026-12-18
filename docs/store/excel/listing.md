# qalamly: AppSource listing (Excel add-in)

Everything to paste into Partner Center for the **Excel** add-in. It is a separate offer from the
Word add-in (`docs/store/listing.md`): its own manifest, its own Id (`f55c6985-…`), its own review.
Uzbek is not one of AppSource's listing languages, so the listing is in English and Russian;
the add-in itself opens in Uzbek, Russian or English.

## Package

- Manifest: the production manifest served at https://qalamly.uz/manifest-excel.xml
  (generated in `deploy/web.Dockerfile` by `scripts/make-manifest.mjs`). Do not upload the
  repository's `manifest.excel.xml`: it points to localhost.
- Raise `<Version>` in `manifest.excel.xml` before every resubmission.

## Properties

- Categories: Productivity · Data Analytics · Financial Management
- Privacy policy: https://qalamly.uz/privacy.html
- Terms of use (own EULA): https://qalamly.uz/terms.html
- Support / help: https://qalamly.uz/support.html
- Pricing: free to install, with a free daily AI allowance. Monthly subscriptions for more AI
  requests are sold in the add-in (card transfer, approved by the qalamly team).
  In Partner Center tick **"My product requires the purchase of a service"** / "Additional purchase
  may be required", so the listing says so.

## Images

- Logo: `docs/store/logo-300.png` (300 × 300 PNG, same as the Word add-in)
- Screenshots: `docs/store/excel/screenshots/*.png` (1366 × 768), in this order:
  1. `1-chat.png`: AI Chat, a request about the selected table
  2. `2-formulas.png`: Formulas, describe a formula in words
  3. `3-format.png`: Format and clean
  4. `4-templates.png`: Ready-made Excel templates
  5. `5-translate.png`: Translate cells

---

## English

**Name:** qalamly

**Summary** (100 characters max):
AI assistant for Excel: formulas, charts, formatting, translation and templates, done in your sheet.

**Description:**

qalamly is an AI assistant that works inside Excel. Ask in plain words, and it makes the change in your workbook. Made for people who work in Uzbek, Russian and English.

What you can do:
• AI Chat: ask for what you need ("add a total row", "make a chart of sales by region", "build a pivot table", "remove duplicate rows") and qalamly does it in the workbook. Every change can be undone in one click.
• Formulas: describe a formula in words and qalamly writes it into the cell, or ask it to explain an existing one. A library of 102 functions with descriptions: fill in the fields and a working formula goes into the cell. Quick totals in one click.
• Format and clean: number formats (so'm, dollar, percent, date, thousands), a neat table or report style, borders, autofit, frozen header, data bars and colour scales; remove extra spaces, duplicates and numbers stored as text.
• Templates: a new sheet in one click with formulas, formats and charts ready: monthly budget, invoice, payroll, inventory, attendance sheet, loan calculator, task tracker and sales report.
• Translate: translate text cells between Uzbek, Russian, English, Turkish, German, Italian and French. Formulas, numbers and dates are left alone.
• Review: check the spelling of text cells, compare two sheets, and convert Uzbek cells between Cyrillic and Latin script.
• History: your conversations are saved in your account and show on all your devices.

Pricing: installing qalamly is free, and every account gets a free daily number of AI requests. Templates, formatting, the function library and Cyrillic ↔ Latin work without AI. For more AI requests you can buy a monthly subscription in the add-in.

Privacy: cell contents leave your workbook only when you run an AI action, and only the range you chose. They are used to answer your request; the workbook itself is not stored. Your chat history is kept in your account so it shows on all your devices; you can delete it or turn sync off in History. Details: https://qalamly.uz/privacy.html

Requirements: Microsoft 365 or Excel 2021 and later on Windows and Mac, or Excel on the web. Excel 2016 and 2019 get a lite version (AI chat, translation, Cyrillic ↔ Latin, formulas).

**Search keywords** (3): Formulas · Uzbek · Spreadsheet assistant

---

## Русский

**Название:** qalamly

**Краткое описание** (до 100 символов):
AI-помощник для Excel: формулы, диаграммы, оформление, перевод и шаблоны прямо в вашей книге.

**Описание:**

qalamly — AI-помощник, который работает прямо в Excel. Опишите задачу простыми словами, и он сам внесёт изменения в книгу. Создан для тех, кто работает на узбекском, русском и английском.

Возможности:
• AI-чат: попросите то, что нужно («добавь строку итогов», «построй диаграмму продаж по регионам», «сделай сводную таблицу», «удали повторяющиеся строки»), и qalamly сделает это в книге. Любое изменение отменяется одной кнопкой.
• Формулы: опишите формулу словами, и qalamly запишет её в ячейку, или попросите объяснить готовую. Библиотека из 102 функций с описаниями: заполните поля, и рабочая формула попадёт в ячейку. Быстрые итоги в один клик.
• Оформление и очистка: числовые форматы (сум, доллар, проценты, даты, тысячи), аккуратная таблица или стиль отчёта, границы, автоширина, закреплённая шапка, гистограммы и цветовые шкалы; удаление лишних пробелов, дубликатов и чисел, сохранённых как текст.
• Шаблоны: новый лист в один клик с готовыми формулами, форматами и диаграммами: месячный бюджет, счёт-фактура, ведомость зарплаты, складской учёт, табель, кредитный калькулятор, контроль задач и отчёт о продажах.
• Перевод: текстовые ячейки между узбекским, русским, английским, турецким, немецким, итальянским и французским. Формулы, числа и даты не меняются.
• Проверка: орфография текстовых ячеек, сравнение двух листов и перевод узбекских ячеек между кириллицей и латиницей.
• История: переписка хранится в учётной записи и видна на всех ваших устройствах.

Цена: установка qalamly бесплатна, каждая учётная запись получает бесплатное число запросов AI в день. Шаблоны, оформление, библиотека функций и кириллица ↔ латиница работают без AI. Для большего числа запросов AI можно купить месячную подписку в надстройке.

Конфиденциальность: содержимое ячеек покидает книгу только когда вы запускаете действие AI, и только выбранный вами диапазон. Оно используется для ответа; сама книга не сохраняется. Подробнее: https://qalamly.uz/privacy.html

Требования: Microsoft 365 или Excel 2021 и новее для Windows и Mac, либо Excel в браузере. В Excel 2016 и 2019 — облегчённая версия (AI-чат, перевод, кириллица ↔ латиница, формулы).

**Ключевые слова** (3): Формулы · Uzbek · Помощник Excel
