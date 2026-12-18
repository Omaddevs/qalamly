# qalamly: AppSource listing (Word add-in)

Everything to paste into Partner Center → Marketplace offers → qalamly (Office add-in).
The Excel add-in is a separate offer: its kit is in `docs/store/excel/`.
Uzbek is not one of AppSource's listing languages, so the listing is in English and Russian;
the add-in itself opens in Uzbek, Russian or English (see `src/i18n/index.tsx`, `pickLocale`).

## Package

- Manifest: the production manifest served at https://qalamly.uz/manifest.xml
  (built by `deploy/web.Dockerfile` with `scripts/make-manifest.mjs`). Do not upload the repository's
  `manifest.xml`: it points to localhost.
- Raise `<Version>` in `manifest.xml` before every resubmission.

## Properties

- Categories: Productivity · Document Review · Education
- Privacy policy: https://qalamly.uz/privacy.html
- Terms of use (own EULA): https://qalamly.uz/terms.html
- Support / help: https://qalamly.uz/support.html
- Pricing: free to install, with a free daily AI allowance. Monthly subscriptions for more AI
  requests are sold in the add-in (card transfer, approved by the qalamly team).
  In Partner Center tick **"My product requires the purchase of a service"** / "Additional purchase
  may be required", so the listing says so.

## Images

- Logo: `docs/store/logo-300.png` (300 × 300 PNG)
- Screenshots: `docs/store/screenshots/*.png` (1366 × 768)

---

## English

**Name:** qalamly

**Summary** (100 characters max):
AI assistant for Word in Uzbek: translate, Cyrillic ↔ Latin, write, templates and spell check.

**Description:**

qalamly is an AI assistant that works inside Word, made for people who write in Uzbek, Russian and English.

What you can do:
• AI Chat: ask for a change in plain words ("make this paragraph formal", "add a table of contents") and qalamly applies it to your document.
• Translate: translate the selected text or the whole document between Uzbek, Russian, English, Turkish, German, Italian and French, keeping the formatting.
• Cyrillic ↔ Latin: convert Uzbek text between Cyrillic and Latin script, the current Latin and the new Latin alphabet (Ö, Ğ, Ş, Ç). Bold, italics and fonts are kept, and Word's Undo reverts it. Works offline, without an account.
• AI Writer: draft new text, continue, expand, summarise or reword it, or make it formal or simpler. You see the result before anything changes in the document.
• Templates: start official papers, business documents and personal letters from ready templates, filled in by AI.
• Review: check spelling, and compare two versions of a document.
• Document from a picture or PDF: turn a photo or a scanned page into an editable Word document.
• A document for everyone on a list: fill a Word template from each row of an Excel or CSV list.
• Format: apply consistent page, font and paragraph settings in one click.

Pricing: installing qalamly is free. Cyrillic ↔ Latin and formatting need no account. The AI features need a free qalamly account, which gets a free number of AI requests every day. For more AI requests you can buy a monthly subscription in the add-in.

Privacy: text leaves your document only when you run an AI action, and only the part you chose. It is used to answer your request; the document itself is not stored. Your chat history is kept in your account so it shows on all your devices, and you can delete it or turn sync off in History. Details: https://qalamly.uz/privacy.html

Requirements: Microsoft 365 or Word 2021 and later on Windows and Mac, or Word on the web. Word 2016 and 2019 get a lite version (AI chat, translation, Cyrillic ↔ Latin).

**Search keywords** (3): Uzbek · Transliteration · Translation

---

## Русский

**Название:** qalamly

**Краткое описание** (до 100 символов):
AI-помощник для Word: перевод, кириллица ↔ латиница, тексты, шаблоны и проверка орфографии.

**Описание:**

qalamly — AI-помощник, который работает прямо в Word. Он создан для тех, кто пишет на узбекском, русском и английском.

Возможности:
• AI-чат: попросите изменить документ простыми словами («сделай абзац официальнее», «добавь оглавление») — qalamly внесёт правку сам.
• Перевод: выделенный текст или весь документ между узбекским, русским, английским, турецким, немецким, итальянским и французским с сохранением форматирования.
• Кириллица ↔ латиница: узбекский текст между кириллицей, текущей латиницей и новой латиницей (Ö, Ğ, Ş, Ç). Жирный, курсив и шрифты сохраняются, отмена — через «Отменить» в Word. Работает без интернета и без учётной записи.
• AI-автор: новый текст, продолжение, расширение, краткое изложение, перефразирование, официальный или простой стиль. Вы видите результат до того, как документ изменится.
• Шаблоны: официальные бумаги, деловые документы и личные письма из готовых шаблонов, которые заполняет AI.
• Проверка: орфография и сравнение двух версий документа.
• Документ из фото или PDF: превращает фотографию или скан в редактируемый документ Word.
• Документ для каждого из списка: заполняет шаблон Word по каждой строке списка Excel или CSV.
• Форматирование: единые настройки страницы, шрифта и абзацев в один клик.

Цена: установка qalamly бесплатна. Кириллица ↔ латиница и форматирование работают без учётной записи. Для функций AI нужна бесплатная учётная запись qalamly, которая каждый день получает бесплатное число запросов AI. Для большего числа запросов можно купить месячную подписку в надстройке.

Конфиденциальность: текст покидает документ только когда вы запускаете действие AI, и только выбранная вами часть. Он используется для ответа и не сохраняется. Подробнее: https://qalamly.uz/privacy.html

Требования: Microsoft 365 или Word 2021 и новее для Windows и Mac, либо Word в браузере. В Word 2016 и 2019 — облегчённая версия (AI-чат, перевод, кириллица ↔ латиница).

**Ключевые слова** (3): Uzbek · Транслитерация · Перевод
