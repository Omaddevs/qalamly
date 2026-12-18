// qalamly landing: language switch (uz / ru / en), the product mock, tabs, menu and reveal.
// The Uzbek text lives in the HTML (it is what search engines and no-JS visitors see);
// Russian and English come from the dictionaries below, keyed by data-i18n.

/* ───────── settings ───────── */

// Once the add-in is listed in Microsoft's store (AppSource), put its page here: every
// "Add to Word" button then opens it, and the beta (manifest) box is hidden.
const STORE_URL = "";

/* ───────── texts ───────── */

const AFTER = {
  uz: "Mazkur tadqiqotda sunʼiy intellektning taʼlim jarayonidagi ahamiyati va undan samarali foydalaniş yöllari tahlil qilinadi.",
  ru: "В данной работе анализируется роль искусственного интеллекта в образовательном процессе и пути его эффективного применения.",
  en: "This study examines the role of artificial intelligence in the learning process and ways to apply it effectively.",
};

const META = {
  uz: { title: "qalamly — Word, Excel va PowerPoint uçun AI yordamçi" },
  ru: { title: "qalamly — AI-помощник для Word, Excel и PowerPoint" },
  en: { title: "qalamly — AI assistant for Word, Excel and PowerPoint" },
};

const T = {
  ru: {
    "skip": "Перейти к содержимому",
    "hx.eyebrow": "AI-плагин для Word, Excel и PowerPoint", "hx.l1": "Умный AI-помощник", "hx.pre": "прямо в ", "hx.post": "",
    "hx.sub": "Перевод, кириллица ↔ латиница, орфография, формулы и презентации — в одной панели внутри ваших Office-приложений. Не выходя из документа.",
    "hx.w.t": "Статья.docx — Word", "hx.x.t": "Отчёт о продажах.xlsx — Excel", "hx.p.t": "Презентация.pptx — PowerPoint",
    "hx.w.done": "Переведено на латиницу", "hx.w.ask": "Переведи текст на латиницу и исправь орфографию",
    "hx.w.ans": "Готово — текст на латинице. Форматирование сохранено, отменяется через Ctrl+Z.",
    "hx.c.spell": "Проверка орфографии", "hx.c.tpl": "19 шаблонов документов", "hx.c.formula": "Сам пишет формулы", "hx.c.analyze": "Анализ таблиц",
    "hx.c.chart": "Строит диаграммы", "hx.c.clean": "Чистит данные", "hx.c.deck": "Создаёт слайды", "hx.c.notes": "Заметки докладчика",
    "hx.c.design": "Красивый дизайн", "hx.c.tr": "Перевод слайдов",
    "hero.l1": "Умный помощник", "hero.l2": "для ваших", "hero.l2w": "документов", "hero.sticker": "Бесплатно · внутри Word",
    "hero.sub4": "Перевод, кириллица ↔ латиница, AI-редактор и 19 шаблонов — в одной панели внутри Microsoft Word.",
    "bc.1.tag": "Без интернета", "bc.1.p": "Пишите — конвертирует сразу. Попробуйте:",
    "bc.2.tag": "AI-редактор", "bc.2.h": "Выделите — перепишет", "bc.2.p": "12 действий: перевод, правка, выводы, орфография. Результат сначала в панели.",
    "bc.2.c1": "Академично", "bc.2.c2": "Перевод → EN", "bc.2.c3": "Сократить",
    "bc.3.tag": "1 минута", 
    "try.old": "Латиница", "try.new": "Новая латиница", "try.cyr": "Кириллица", 
    "get.manifest": "Бета: скачать файл манифеста", 
    "apps.ppt.lead": "Напишите тему — Qalamly составит план и подготовит слайды с текстом и дизайном. Что планируется:",
    "apps.ppt.t1": "Создание презентаций", "apps.ppt.t2": "Текст слайдов", "apps.ppt.t3": "Заметки докладчика",
    "mock.pName": "Презентация.pptx — PowerPoint", "mock.r.design": "Конструктор", "mock.r.slides": "Слайды", "mock.n.deck": "Презентация",
    "mock.p.k": "01 / 08", "mock.p.title": "Искусственный интеллект в образовании", "mock.p.sub": "Возможности, риски и практические советы",
    "mock.pAsk": "Создай презентацию на 8 слайдов на тему «ИИ в образовании»",
    "mock.pAnswer": "План готов: <b>8 слайдов</b> — введение, пять основных разделов, вывод и слайд для вопросов. К каждому написал короткий текст и заметки докладчика.",
    "mock.p.make": "Создать", "mock.p.edit": "Изменить план",
    "nav.how": "Как это работает",
    "cta.try": "Попробовать бесплатно",
    "fl.1": "Форматирование сохраняется", "fl.2": "Перевод на 7 языков", "fl.3": "Кириллица ↔ латиница", "fl.4": "Отмена через Ctrl+Z",
    "st.label": "В цифрах", "st.title": "Qalamly <em>в цифрах</em>", "st.live": "AI-редактор",
    "st.1.b": "Действий AI-редактора", "st.1.s": "Создание, правка и исправление",
    "st.2.em": "языков", "st.2.b": "Языки перевода", "st.2.s": "Результат сначала в панели",
    "st.3.live": "Всё работает", "st.3.web": "Браузер", "st.3.em": "платформы", "st.3.b": "Одна надстройка — везде", 
    "feat.chat.s": "Разговор с документом", "feat.tr.s": "Между 7 языками", "feat.tl.s": "Без интернета и аккаунта", "feat.wr.s": "12 действий",
    "feat.tp.n": "Шаблоны", "feat.tp.s": "19 видов документов", "feat.fm.s": "В один клик",
    "feat.title": "Любая работа с документом <span class=\"grey\">— в одной панели</span>",
    "how.label": "Как это работает", "how.title": "Четыре шага — <br><span class=\"grey\">и документ готов</span>",
    "how.1.add": "Добавить",
    "how.3.ill": "В этой работе рассматривается, <mark>чем искусственный интеллект полезен</mark> в учёбе.",
    "how.4.t": "Подтвердите", "how.4.d": "Документ меняется, только когда вы нажмёте «Заменить» или «Вставить», — и всегда отменяется через <kbd>Ctrl</kbd>+<kbd>Z</kbd>.",
    "apps.tag.fm": "Оформление", "apps.excel.t1": "Формулы", "apps.excel.t2": "Анализ таблиц", "apps.excel.t3": "Перевод ячеек", "apps.excel.t4": "Очистка данных",
    "faq.side": "Не нашли ответ? Напишите нам в Telegram — ответим быстро.",
    "nav.features": "Возможности", "nav.install": "Установка", "nav.faq": "Вопросы",
    "nav.apps": "Приложения", "nav.pricing": "Цены", "nav.word.d": "Перевод, AI-редактор, шаблоны", "nav.excel.d": "Формулы, диаграммы, очистка", "nav.ppt.d": "Скоро",
    "pr.eyebrow": "Цены", "pr.title": "Начните бесплатно — <em>когда нужно</em>, оформите подписку",
    "pr.lead": "Подписки на Word и Excel оплачиваются отдельно. Кириллица ↔ латиница и оформление всегда бесплатны и работают без аккаунта.",
    "pr.free.t": "Бесплатно", "pr.free.d": "Чтобы попробовать и для редкой работы", "pr.sum": "сумов", "pr.perDay": "AI-единиц · каждый день", "pr.free.eq": "Обновляется каждый день",
    "pr.basic.t": "Базовый", "pr.basic.d": "Для тех, кто пользуется время от времени",
    "pr.standard.t": "Стандарт", "pr.standard.d": "Для ежедневной учёбы и работы",
    "pr.pro.t": "Про", "pr.pro.d": "Для тех, кто много пишет, и для команд",
    "pr.popular": "Самый популярный", "pr.month": "сумов / мес", "pr.units": "AI-единиц · 30 дней",
    "pr.eq.tr": "переводов", "pr.or": "или", "pr.eq.chat": "вопросов в чате",
    "pr.f.all": "Все AI-функции", "pr.f.month": "Единицы на весь месяц, без дневного лимита", "pr.f.free": "Кириллица ↔ латиница и оформление — без ограничений",
    "pr.f.account": "Вход через Google, Telegram или email", "pr.start": "Начать",
    "pr.note": "1 единица — один перевод, правка или формула; вопрос в чате — 2 единицы, каждый раздел шаблона — 3. Подписка оплачивается в самой надстройке: <b>Аккаунт → Подписки</b>, картой; включается после проверки оплаты (обычно за несколько часов).",
    "soon": "Скоро",
    "mock.docName": "Курсовая.docx — Word", "mock.r.file": "Файл", "mock.r.home": "Главная", "mock.r.insert": "Вставка", "mock.r.layout": "Макет", "mock.r.review": "Рецензирование",
    "mock.docTitle": "ВВЕДЕНИЕ",
    "mock.docP1": "Сегодня цифровые технологии стали неотъемлемой частью системы образования. Студенты быстрее находят информацию, а преподаватели проводят занятия по-новому.",
    "mock.before": "В этой работе рассматривается, чем искусственный интеллект полезен в учёбе.",
    "mock.docP2": "Цель исследования — выработать практические рекомендации.",
    "mock.connected": "Подключено", "mock.n.tr": "Перевод", "mock.n.tpl": "Шаблоны",
    "mock.ask": "Перепиши выделенное предложение в академическом стиле",
    "mock.replace": "Заменить", "mock.insert": "Вставить", "mock.copy": "Копировать", "mock.placeholder": "Напишите вопрос…",
    "mock.xName": "Отчёт по продажам.xlsx — Excel", "mock.r.formulas": "Формулы", "mock.r.data": "Данные", "mock.preview": "Скоро · пример",
    "mock.x.region": "Регион", "mock.x.month": "Месяц", "mock.x.sales": "Продажи, млн", "mock.x.total": "Итого (Toshkent)",
    "mock.x.m1": "Январь", "mock.x.m2": "Февраль", "mock.x.m3": "Март",
    "mock.n.formula": "Формула", "mock.n.analyze": "Анализ",
    "mock.xAsk": "Посчитай общие продажи по Ташкенту",
    "mock.xAnswer": "Поставил формулу в E2: <b>=SUMIF(A2:A9;\"Toshkent\";C2:C9)</b>. Результат — 573,9 млн, продажи Ташкента за три месяца.",
    "mock.apply": "Применить", "mock.explain": "Объяснить",
    "apps.title": "Там, где вы работаете — внутри <em>Word</em>, <em>Excel</em> и <em>PowerPoint</em>",
    "apps.lead": "Не нужно копировать текст между браузером и программой. Qalamly открывается в боковой панели и работает прямо с вашим документом.",
    "apps.live": "Доступно сейчас",
    "apps.word.lead": "Реферат, курсовая, письмо или договор — для любой работы с документом.",
    "apps.soon": "В разработке",
    "apps.notify": "Сообщить о выходе",
    "feat.chat.d": "Задавайте вопросы по выделенному тексту или всему документу: краткое содержание, объяснение, идеи. Можно прикрепить изображения, PDF, Word, Excel и PowerPoint.",
    "feat.tl.d": "Выделенный фрагмент, весь документ или автоматически при наборе. Работает по правилам — без интернета и без аккаунта.",
    "feat.tr.t": "Перевод",
    "feat.tr.d": "Узбекский, русский, английский, турецкий, немецкий, итальянский и французский. Сначала вы видите перевод, затем вставляете его одной кнопкой.",
    "feat.wr.t": "AI-редактор",
    "feat.wr.d": "Продолжить, расширить, сократить, академический стиль, орфография и грамматика, введение, заключение, аннотация и заголовки.",
    "feat.fm.t": "Академическое оформление",
    "feat.fm.d": "В один клик: Times New Roman, 14 pt, интервал 1,5, абзацный отступ и поля страницы. Значения можно задать самому.",
    "feat.tp.d": "Напишите тему — Qalamly сначала составит план, затем напишет каждый раздел отдельно. Готовый документ с заголовками и оглавлением открывается прямо в Word.",
    "how.1.t": "Установите", "how.1.d": "В Word откройте «Надстройки» и найдите «qalamly». Это займёт меньше минуты.",
    "how.2.t": "Войдите в аккаунт", "how.2.d": "Через Google, Telegram или email. Для кириллицы ↔ латиницы и оформления аккаунт не нужен.",
    "how.3.t": "Выделите текст", "how.3.d": "Выберите действие: перевод, правка, латиница или оформление. Результат сначала появится в панели.",
    "inst.eyebrow": "Установка",
    "inst.lead": "Надстройка устанавливается через магазин надстроек Microsoft и обновляется автоматически.",
    "inst.web": "Браузер",
    "inst.win.2": "Нажмите <b>Главная</b> → <b>Надстройки</b> (Add-ins). В старых версиях: <b>Вставка</b> → <b>Получить надстройки</b> (Get Add-ins).",
    "inst.win.3": "Введите в поиске <kbd>qalamly</kbd>.",
    "inst.win.4": "Нажмите <b>Добавить</b> (Add) — на ленте появится кнопка <b>qalamly</b>.",
    "inst.mac.2": "В меню выберите <b>Вставка</b> → <b>Надстройки</b> → <b>Получить надстройки</b>.",
    "inst.web.2": "Нажмите <b>Главная</b> → <b>Надстройки</b> (Add-ins).",
    "inst.req1": "Microsoft 365 (Windows, Mac или браузер)", "inst.req3": "Подключение к интернету",
    "ws.doc": "Документ1", "ws.file": "Файл", "ws.home": "Главная", "ws.insert": "Вставка", "ws.design": "Конструктор", "ws.layout": "Макет", "ws.review": "Рецензирование",
    "ws.paste": "Вставить", "ws.table": "Таблица", "ws.pics": "Рисунки", "ws.shapes": "Фигуры", "ws.addins": "Надстройки",
    "ws.hi": "Привет! Что напишем сегодня?", "ws.c1": "Перевод", "ws.c2": "Кирилл → Латин", "ws.c3": "Письмо",
    "ws.hello": "Добрый день", "ws.new": "Создать", "ws.blank": "Новый документ", "ws.tpl1": "Письмо", "ws.tpl2": "Резюме",
    "ws.store": "Надстройки", "ws.find": "Поиск надстроек", "ws.desc": "Перевод · Кирилл ↔ Латин · AI", "ws.add": "Добавить", "ws.done": "Готово! qalamly на ленте",
    "beta.badge": "Бета",
    "beta.title": "Пока надстройка не опубликована в магазине",
    "beta.download": "Скачать файл манифеста",
    "tr.eyebrow": "Конфиденциальность", "tr.title": "Ваш документ — <em>ваш</em>",
    "tr.1.t": "Только то, что вы выбрали", "tr.1.d": "Текст отправляется на сервер только при выполнении действия.",
    "tr.3.t": "Только ваше", "tr.3.d": "Сам документ не хранится; историю диалогов видите только вы и удаляете в любой момент.",
    "tr.4.t": "Защищённое соединение", "tr.4.d": "Весь обмен идёт по HTTPS, секретных ключей на вашем компьютере нет.",
    "faq.eyebrow": "Вопросы", "faq.title": "Частые <em>вопросы</em>",
    "faq.q1": "Нужно скачивать и устанавливать надстройку с сайта?",
    "faq.q3": "Это бесплатно? Сколько стоит?",
    "faq.a3": "Начать можно бесплатно. Кириллица ↔ латиница и оформление работают без аккаунта. Для AI-функций (чат, перевод, редактор, формулы, шаблоны) нужен аккаунт, и в каждом приложении есть ограниченное число бесплатных запросов в день. Если нужно больше — месячная подписка: Word и Excel продаются отдельно, у каждого 3 тарифа: <b>Базовый</b> — 49 000 сумов в месяц (80 AI-единиц), <b>Стандарт</b> — 99 000 сумов (170 единиц), <b>Про</b> — 199 000 сумов (360 единиц). Оплата картой в самой надстройке: <b>Аккаунт → Подписки</b>.",
    "faq.q8": "Можно ли вернуть деньги?",
    "faq.a8": "Да. Если вы обратились в течение 3 дней после начала подписки и использовали меньше 10 % AI-единиц, полученных за этот платёж, деньги возвращаются полностью. Если один платёж прошёл дважды или подписка не включилась, деньги возвращаются всегда. Деньги переводятся на карту, с которой была оплата, в течение 5 рабочих дней. Запрос отправьте через раздел поддержки в надстройке или <a href=\"support.html\">страницу поддержки</a>. Подробнее — в <a href=\"terms.html\">условиях использования</a>.",
    "faq.q5": "Мои документы в безопасности?",
    "faq.a5": "На сервер отправляется только выбранный вами текст и только при выполнении действия; сам документ на сервере не хранится. История диалогов и результатов доступна только в вашем аккаунте — её можно удалить или выключить синхронизацию в «Истории». Подробнее — в <a href=\"privacy.html\">политике конфиденциальности</a>.",
    "faq.q7": "На каких языках работает?",
    "faq.a7": "Интерфейс — на узбекском, русском и английском. Перевод — между 7 языками: узбекским, русским, английским, турецким, немецким, итальянским и французским.",
    "cta.badge": "Создано в Узбекистане",
    "ft.tg": "Написать в Telegram", "ft.product": "Продукт", "ft.help": "Помощь", "ft.support": "Центр поддержки", "ft.more": "Ещё",
    "ft.channel": "Telegram-канал", "ft.privacy": "Политика конфиденциальности",
    "ft.rights": "© qalamly. Все права защищены.",
    "ft.tm": "Microsoft, Word, Excel и PowerPoint — товарные знаки Microsoft Corporation. qalamly не связан с Microsoft.",
    // privacy & support pages
    "doc.back": "На главную",
    "pv.eyebrow": "Документ", "pv.title": "Политика <em>конфиденциальности</em>", "tm.title": "Условия <em>использования</em>", "ft.terms": "Условия использования",
    "sp.eyebrow": "Помощь", "sp.title": "Центр <em>поддержки</em>",
    // Excel and Word together
    "cta.add": "Добавить бесплатно",
    "cta.word": "Добавить в Word",
    "cta.excel": "Добавить в Excel",
    "hero.cta": "Добавить в Word и Excel",
    "hero.note2": "Бесплатно · Windows, macOS и браузер · установка за 1 минуту",
    "bc.3.h": "Добавьте в Word и Excel",
    "bc.3.p": "Word или Excel → Надстройки → «qalamly» → Добавить",
    "st.3.s": "Word и Excel — Windows, Mac и office.com",
    "st.4.b": "Готовых шаблона",
    "st.4.s": "19 документов Word и 8 таблиц Excel",
    "feat.chip": "Возможности в Word",
    "apps.eyebrow": "Один помощник — три приложения",
    "apps.excel.lead": "Скажите словами — он сам напишет формулу, построит диаграмму, отсортирует и оформит. Каждое изменение отменяется одной кнопкой.",
    "apps.excel.t5": "Орфография",
    "tr.2.t": "Всё под контролем",
    "tr.2.d": "В Word изменение сначала видно в панели, в Excel отменяется одной кнопкой.",
    "inst.title": "Скачивать <em>не нужно</em> — добавляется прямо внутри Word и Excel",
    "inst.win.1": "Откройте Microsoft Word или Excel и создайте любой файл.",
    "inst.mac.1": "Откройте Word или Excel на Mac и создайте файл.",
    "inst.web.1": "Откройте Word или Excel на <b>office.com</b> (с учётной записью Microsoft).",
    "inst.req2": "Word или Excel 2016 и новее, Microsoft 365",
    "beta.text": "Скоро qalamly появится в магазине Microsoft. Чтобы попробовать сейчас, скачайте файл надстройки (манифест) для нужного приложения и добавьте его вручную — это делается один раз.",
    "get.win": "Бета: скачать для Windows",
    "get.phone": "Бета: устанавливается на компьютере",
    "beta.win": "Один файл добавляет qalamly сразу в Word и Excel. Скачайте его и дважды щёлкните. Если Windows предупредит: <b>Подробнее</b> → <b>Выполнить в любом случае</b>. Затем полностью закройте Word и Excel и откройте снова: <b>Главная</b> → <b>qalamly</b>.",
    "beta.dlWin": "Установить в Word и Excel",
    "beta.winHow": "Файлы для Word и Excel в браузере: <a href=\"manifest.xml\" download=\"qalamly.xml\">Word</a>, <a href=\"manifest-excel.xml\" download=\"qalamly-excel.xml\">Excel</a>. <a href=\"support.html#manifest\">Пошаговая инструкция</a>",
    "beta.phone": "qalamly работает внутри Word и Excel на компьютере, на телефон он не устанавливается. Отправьте ссылку себе и откройте её на компьютере — установка продолжится отсюда.",
    "beta.toTg": "Отправить в Telegram",
    "beta.copy": "Скопировать ссылку",
    "beta.copied": "Скопировано",
    "beta.dlWord": "Манифест для Word",
    "beta.dlExcel": "Манифест для Excel",
    "beta.how": "Как добавить — <a href=\"support.html#manifest\">пошаговая инструкция</a>. Проще всего: Word (<a href=\"https://word.new\" target=\"_blank\" rel=\"noopener\">word.new</a>) или Excel (<a href=\"https://excel.new\" target=\"_blank\" rel=\"noopener\">excel.new</a>) в браузере → Add-ins → More Add-ins → My Add-ins → Manage My Add-ins → Upload My Add-in. Для Word и Excel на Windows — <a href=\"qalamly-windows.cmd\" download>один файл</a>: скачайте, дважды щёлкните и перезапустите приложение.",
    "faq.a1": "Нет. Надстройки Word и Excel не устанавливаются как программы — их добавляют прямо внутри приложения, в разделе «Надстройки», и они обновляются сами. Во время беты манифест можно добавить вручную.",
    "faq.q2": "В каких версиях Word и Excel работает?",
    "faq.a2": "Microsoft 365 (Windows и Mac), Word и Excel 2016, 2019, 2021, 2024, а также Word и Excel в браузере (office.com). Приложения для телефона и планшета пока не поддерживаются.",
    "faq.q4": "Что он умеет в Excel?",
    "faq.a4": "Скажите в чате словами — он напишет формулу, отсортирует, отфильтрует, создаст таблицу, диаграмму и сводную таблицу, настроит условное форматирование. А ещё: 105 функций с описанием, 8 готовых шаблонов, перевод ячеек, проверка орфографии и кириллицы ↔ латиницы, сравнение двух листов, оформление и очистка данных. Версия для PowerPoint в разработке — сообщим в Telegram-канале.",
    "faq.q6": "Не сломается ли форматирование документа или таблицы?",
    "faq.a6": "Нет. Изменения вносятся средствами самого Word: шрифт и стиль каждого слова сохраняются, любое изменение отменяется через <kbd>Ctrl</kbd>+<kbd>Z</kbd> (на Mac — <kbd>⌘</kbd>+<kbd>Z</kbd>). Excel не отменяет изменения надстроек через <kbd>Ctrl</kbd>+<kbd>Z</kbd> — там рядом с каждым действием есть кнопка «Отменить».",
    "cta.title": "И документы, и таблицы — с <em>Qalamly</em>",
    "cta.text": "Откройте Word или Excel, добавьте Qalamly — перевод, правка, формулы и диаграммы теперь на расстоянии одной фразы.",
    "ft.about": "Умный помощник для Microsoft Word и Excel: перевод, кириллица ↔ латиница, AI-редактор, формулы и диаграммы. PowerPoint — скоро.",
    "xl.badge": "qalamly для Excel",
    "xl.new": "Новое",
    "xl.title": "<em>Скажите</em> Excel — он сделает сам",
    "xl.lead": "Формулы, диаграммы, сортировка, условное форматирование и сводные таблицы — обычными словами. Qalamly читает вашу книгу, сразу вносит изменения и отменяет каждое одной кнопкой.",
    "xd.file": "Продажи 2026.xlsx — Excel",
    "xd.live": "Живая демонстрация",
    "xd.r.home": "Главная",
    "xd.r.insert": "Вставка",
    "xd.r.formulas": "Формулы",
    "xd.r.data": "Данные",
    "xd.h.region": "Регион",
    "xd.h.total": "Итого",
    "xd.chart": "Продажи всего, млн сум",
    "xd.sheet": "Продажи",
    "xd.sheet2": "Расходы",
    "xd.1.ask": "Добавь столбец и строку итогов, оформи таблицу красиво",
    "xd.1.ans": "Готово — 3 изменения:",
    "xd.1.a1": "E2:E6 — формула <code>=SUM</code>",
    "xd.1.a2": "Строка 7 — общий итог",
    "xd.1.a3": "Заголовок, цвета и формат чисел",
    "xd.undo": "Отменить",
    "xd.2.ask": "Построй диаграмму по регионам",
    "xd.2.ans": "Гистограмма добавлена.",
    "xd.2.a1": "Источник: A2:A6 и E2:E6",
    "xd.2.a2": "Заголовок и подписи значений",
    "xd.3.ask": "Выдели 3 лучших региона",
    "xd.3.ans": "Toshkent, Samarqand и Fargʻona выделены зелёным.",
    "xd.3.a1": "Условное форматирование: топ-3",
    "xd.3.a2": "Гистограммы данных в столбце E",
    "xd.placeholder": "Скажите Excel, что сделать…",
    "xd.s1": "Итоги и оформление",
    "xd.s2": "Диаграмма",
    "xd.s3": "Анализ",
    "xk.chat.h": "Действий — обычными словами",
    "xk.chat.p": "Чат видит вашу книгу и сразу вносит изменения: формулы, сортировка, фильтры, таблицы, диаграммы, сводные, листы и многое другое.",
    "xk.t.sort": "Сортировка",
    "xk.t.filter": "Фильтр",
    "xk.t.pivot": "Сводная таблица",
    "xk.t.cf": "Условный формат",
    "xk.t.chart": "Диаграмма",
    "xk.t.dup": "Дубликаты",
    "xk.t.dv": "Список (проверка)",
    "xk.t.freeze": "Закрепить строку",
    "xk.t.sheets": "Листы",
    "xk.t.protect": "Защита",
    "xk.fx.k": "Формулы",
    "xk.fx.h": "Функций — с объяснениями",
    "xk.fx.p": "Заполните поля — формула заработает в ячейке. Или скажите словами: AI напишет новую или объяснит существующую.",
    "xk.tpl.k": "Шаблоны",
    "xk.tpl.h": "8 готовых таблиц — в один клик",
    "xk.tpl.p": "Формулы, форматы и диаграммы готовы — вводите только свои цифры.",
    "xk.tpl.1": "Месячный бюджет",
    "xk.tpl.2": "Счёт-фактура",
    "xk.tpl.3": "Ведомость зарплаты",
    "xk.tpl.4": "Складской учёт",
    "xk.tpl.5": "Табель учёта",
    "xk.tpl.6": "Кредитный калькулятор",
    "xk.tpl.7": "Контроль задач",
    "xk.tpl.8": "Отчёт о продажах",
    "xk.tr.h": "Переводите ячейки",
    "xk.tr.p": "Текстовые ячейки переводятся на 7 языков — формулы, числа и даты не трогаются.",
    "xk.rv.k": "Проверка",
    "xk.rv.h": "Орфография, кириллица ↔ латиница, сравнение",
    "xk.rv.p": "Находит ошибки в ячейках, меняет алфавит и показывает разницу между двумя листами.",
    "xk.cl.k": "Оформление и очистка",
    "xk.cl.h": "Хаос в таблице — чисто в один клик",
    "xk.cl.p": "Денежный формат, аккуратная таблица, лишние пробелы и числа, сохранённые как текст.",
    "xl.undo": "Каждое изменение отменяется одной кнопкой <b>«Отменить»</b>",
    "xl.cta": "Добавить в Excel бесплатно",
    "wl.badge": "qalamly для Word",
    "wl.title": "<em>Скажите</em> Word — документ готов сам",
    "wl.lead": "Оформление, оглавление, таблицы, комментарии и новые разделы — обычными словами. Qalamly читает ваш документ, вносит изменения прямо в него, а Ctrl+Z отменяет их в любой момент.",
    "wd.file": "Курсовая.docx — Word",
    "wd.r.layout": "Макет",
    "wd.r.refs": "Ссылки",
    "wd.toc": "ОГЛАВЛЕНИЕ",
    "wd.h1": "Введение",
    "wd.h2": "1. Цифровое образование",
    "wd.h3": "2. Искусственный интеллект на уроке",
    "wd.h4": "Заключение",
    "wd.p1": "Сегодня цифровые технологии стали неотъемлемой частью системы образования. Учителя организуют уроки по-новому.",
    "wd.p2": "Онлайн-платформы позволяют студентам изучать материалы в любое время, работать самостоятельно и следить за своими результатами.",
    "wd.p3": "Цифровые инструменты делают урок интереснее, но пользоваться ими нужно с ясной целью и по плану учителя.",
    "wd.st.page": "Страница 3 из 14",
    "wd.st.words": "3 286 слов",
    "wd.1.ask": "Оформи документ по академическим требованиям",
    "wd.1.ans": "Готово — 3 изменения:",
    "wd.1.a1": "Times New Roman, 14 pt, интервал 1,5",
    "wd.1.a2": "Заголовки — стиль «Heading 1»",
    "wd.1.a3": "Отступ 1,25 см, выравнивание по ширине",
    "wd.undo": "Ctrl+Z — отменить",
    "wd.2.ask": "Добавь оглавление в начало и номера страниц внизу",
    "wd.2.ans": "Оглавление и номера страниц добавлены.",
    "wd.2.a1": "Оглавление — из всех заголовков",
    "wd.2.a2": "Нижний колонтитул — номер по центру",
    "wd.3.ask": "Напиши в конце короткое заключение",
    "wd.3.ans": "Раздел «Заключение» добавлен в конец документа.",
    "wd.3.a1": "Написано по содержанию документа",
    "wd.3.a2": "Заголовок попал и в оглавление",
    "wd.placeholder": "Скажите Word, что сделать…",
    "wd.s1": "Оформление",
    "wd.s2": "Оглавление",
    "wd.s3": "Заключение",
    "wk.chat.h": "действий — обычными словами",
    "wk.chat.p": "Чат читает ваш документ и сразу вносит изменения: текст, стили, таблицы, оглавление, комментарии, изображения и многое другое.",
    "wk.t.style": "Стили",
    "wk.t.table": "Таблицы",
    "wk.t.toc": "Оглавление",
    "wk.t.pn": "Номера страниц",
    "wk.t.comment": "Комментарии",
    "wk.t.foot": "Сноски",
    "wk.t.img": "Изображения",
    "wk.t.link": "Ссылки",
    "wk.t.cols": "Колонки",
    "wk.t.track": "Рецензирование",
    "wk.wr.h": "действий — выделите и выберите",
    "wk.wr.p": "Продолжить, расширить, сократить, академический стиль, орфография, введение, заключение и аннотация. Результат сначала виден в панели.",
    "wk.a.short": "Сократить",
    "wk.a.acad": "Академический стиль",
    "wk.a.spell": "Орфография",
    "wk.a.more": "Расширить",
    "wk.tpl.h": "19 видов документов — с планом",
    "wk.tpl.p": "Напишите тему — Qalamly составит план, напишет каждый раздел отдельно и откроет документ с заголовками и оглавлением.",
    "wk.tr.h": "Перевод между 7 языками",
    "wk.tr.p": "Выделенный фрагмент или весь документ. Сначала вы видите перевод, затем вставляете его одной кнопкой.",
    "wk.tl.p": "Выделенный фрагмент, весь документ или автоматически при наборе — по правилам.",
    "wk.fm.h": "По требованиям — в один клик",
    "wk.fm.p": "Шрифт, интервал, абзацный отступ и поля страницы. Значения можно задать самому.",
    "wl.undo": "Документ меняется только там, где вы попросили — и отменяется в любой момент через <b>Ctrl+Z</b>",
    "wl.cta": "Добавить в Word бесплатно",
    "tp.1": "Самостоятельная работа",
    "tp.2": "Курсовая работа",
    "tp.3": "Выпускная квалификационная работа",
    "tp.4": "Магистерская диссертация",
    "tp.5": "Научная статья",
    "tp.6": "Тезисы",
    "tp.7": "Учебное пособие",
    "tp.8": "Официальное письмо",
    "tp.9": "Заявление",
    "tp.10": "Отчёт",
    "tp.11": "Договор",
    "tp.12": "Резюме",
    "tp.13": "Рекомендательное письмо",
    "tp.more": "и другие",
    "pl.badge": "qalamly для PowerPoint",
    "pl.title": "<em>Назовите</em> тему — презентация готова",
    "pl.lead": "Qalamly составит план, создаст слайды с текстом и дизайном, напишет заметки докладчика и переведёт слайды — не выходя из PowerPoint.",
    "pd.file": "Презентация.pptx — PowerPoint",
    "pd.live": "Демо · скоро",
    "pd.r.design": "Конструктор",
    "pd.r.show": "Слайд-шоу",
    "pd.ph.t": "Заголовок слайда",
    "pd.ph.s": "Подзаголовок",
    "pd.kicker": "Презентация · 2026",
    "pd.title": "Искусственный интеллект в образовании",
    "pd.sub": "Возможности, риски и перспективы",
    "pd.notes": "Заметки докладчика",
    "pd.notes.ph": "Заметки к слайду",
    "pd.notes.tx": "Здравствуйте! Сегодня поговорим о том, как искусственный интеллект помогает школам и университетам, какие у него риски и что нас ждёт дальше.",
    "pd.1.ask": "Сделай презентацию на 5 слайдов: «Искусственный интеллект в образовании»",
    "pd.1.ans": "План готов, создано 5 слайдов:",
    "pd.1.a1": "Титул, 3 основных слайда и вывод",
    "pd.1.a2": "В каждом — заголовок и пункты",
    "pd.2.ask": "Сделай дизайн тёмным и современным",
    "pd.2.ans": "Новая тема применена ко всем слайдам.",
    "pd.2.a1": "Тёмный фон и акцентный цвет",
    "pd.2.a2": "Шрифты и расположение",
    "pd.3.ask": "Напиши заметки докладчика к каждому слайду",
    "pd.3.ans": "Заметки написаны для 5 слайдов.",
    "pd.3.a1": "Каждая — речь на 1 минуту",
    "pd.3.a2": "В панели заметок докладчика",
    "pd.placeholder": "Напишите тему презентации…",
    "pd.s1": "Слайды",
    "pd.s2": "Дизайн",
    "pd.s3": "Заметки",
    "pk.deck.h": "Из темы — готовые слайды",
    "pk.deck.p": "Напишите тему и число слайдов — Qalamly сначала составит план, затем оформит каждый слайд: заголовок, пункты и дизайн.",
    "pk.o1": "Титул",
    "pk.o2": "Что такое ИИ?",
    "pk.o3": "Возможности на уроке",
    "pk.o4": "Риски и границы",
    "pk.o5": "Вывод",
    "pk.notes.h": "Речь к каждому слайду",
    "pk.notes.p": "Не нужно думать, что сказать: заметки пишутся по содержанию слайда и лежат в панели заметок докладчика.",
    "pk.text.h": "Текст — коротко и ясно",
    "pk.text.p": "Разбивает длинные фразы на пункты, предлагает заголовки и проверяет орфографию.",
    "pk.tr.h": "Переводите слайды",
    "pk.tr.p": "Вся презентация переводится на 7 языков — дизайн и расположение сохраняются.",
    "pk.tl.h": "Алфавит — в один клик",
    "pk.tl.p": "Все слайды и заметки — без интернета, по правилам.",
    "pl.foot": "Версия для PowerPoint <b>в разработке</b> — узнайте о выходе одними из первых",
  },
  en: {
    "skip": "Skip to content",
    "hx.eyebrow": "AI add-in for Word, Excel and PowerPoint", "hx.l1": "Your smart AI assistant", "hx.pre": "right inside ", "hx.post": "",
    "hx.sub": "Translation, Cyrillic ↔ Latin, spelling, formulas and slides — in one pane inside your Office apps. Without leaving the document.",
    "hx.w.t": "Article.docx — Word", "hx.x.t": "Sales report.xlsx — Excel", "hx.p.t": "Presentation.pptx — PowerPoint",
    "hx.w.done": "Converted to Latin", "hx.w.ask": "Convert the text to Latin and fix the spelling",
    "hx.w.ans": "Done — the text is in Latin script now. Formatting kept, Ctrl+Z undoes it.",
    "hx.c.spell": "Spell check", "hx.c.tpl": "19 document templates", "hx.c.formula": "Writes formulas for you", "hx.c.analyze": "Table analysis",
    "hx.c.chart": "Builds charts", "hx.c.clean": "Cleans up data", "hx.c.deck": "Creates slides", "hx.c.notes": "Speaker notes",
    "hx.c.design": "Beautiful design", "hx.c.tr": "Translates slides",
    "hero.l1": "A smart assistant", "hero.l2": "for your", "hero.l2w": "documents", "hero.sticker": "Free · inside Word",
    "hero.sub4": "Translation, Cyrillic ↔ Latin, an AI writer and 19 templates — in one pane inside Microsoft Word.",
    "bc.1.tag": "Offline", "bc.1.p": "Type — it converts instantly. Try it:",
    "bc.2.tag": "AI writer", "bc.2.h": "Select — it rewrites", "bc.2.p": "12 actions: translate, edit, summarize, spelling. You see the result first.",
    "bc.2.c1": "Academic", "bc.2.c2": "Translate → EN", "bc.2.c3": "Shorten",
    "bc.3.tag": "1 minute", 
    "try.old": "Latin", "try.new": "New Latin", "try.cyr": "Cyrillic", 
    "get.manifest": "Beta: download the manifest file", 
    "apps.ppt.lead": "Type a topic — Qalamly drafts an outline and builds the slides with text and design. What's planned:",
    "apps.ppt.t1": "Presentation builder", "apps.ppt.t2": "Slide text", "apps.ppt.t3": "Speaker notes",
    "mock.pName": "Presentation.pptx — PowerPoint", "mock.r.design": "Design", "mock.r.slides": "Slides", "mock.n.deck": "Presentation",
    "mock.p.k": "01 / 08", "mock.p.title": "AI in education", "mock.p.sub": "Opportunities, risks and practical advice",
    "mock.pAsk": "Make an 8-slide presentation on “AI in education”",
    "mock.pAnswer": "The outline is ready: <b>8 slides</b> — an introduction, five main sections, a conclusion and a Q&A slide. Each has short text and speaker notes.",
    "mock.p.make": "Create", "mock.p.edit": "Change the outline",
    "nav.how": "How it works",
    "cta.try": "Try it free",
    "fl.1": "Formatting is kept", "fl.2": "Translate into 7 languages", "fl.3": "Cyrillic ↔ Latin", "fl.4": "Undo with Ctrl+Z",
    "st.label": "In numbers", "st.title": "Qalamly <em>in numbers</em>", "st.live": "AI writer",
    "st.1.b": "AI writer actions", "st.1.s": "Create, edit and fix",
    "st.2.em": "languages", "st.2.b": "Translation languages", "st.2.s": "Shown in the pane first",
    "st.3.live": "All working", "st.3.web": "Web", "st.3.em": "platforms", "st.3.b": "One add-in, everywhere", 
    "feat.chat.s": "Talk to your document", "feat.tr.s": "Between 7 languages", "feat.tl.s": "Offline, no account", "feat.wr.s": "12 actions",
    "feat.tp.n": "Templates", "feat.tp.s": "19 document types", "feat.fm.s": "In one click",
    "feat.title": "Every job on a document <span class=\"grey\">— in one pane</span>",
    "how.label": "How it works", "how.title": "Four steps — <br><span class=\"grey\">and your document is ready</span>",
    "how.1.add": "Add",
    "how.3.ill": "This paper looks at <mark>how AI is useful</mark> in education.",
    "how.4.t": "Confirm", "how.4.d": "The document changes only when you click Replace or Insert — and <kbd>Ctrl</kbd>+<kbd>Z</kbd> always undoes it.",
    "apps.tag.fm": "Formatting", "apps.excel.t1": "Formulas", "apps.excel.t2": "Table analysis", "apps.excel.t3": "Cell translation", "apps.excel.t4": "Data cleanup",
    "faq.side": "Didn't find your answer? Message us on Telegram — we reply quickly.",
    "nav.features": "Features", "nav.install": "Install", "nav.faq": "FAQ",
    "nav.apps": "Apps", "nav.pricing": "Pricing", "nav.word.d": "Translation, AI writer, templates", "nav.excel.d": "Formulas, charts, clean-up", "nav.ppt.d": "Coming soon",
    "pr.eyebrow": "Pricing", "pr.title": "Start free — <em>subscribe</em> when you need more",
    "pr.lead": "Word and Excel subscriptions are paid separately. Cyrillic ↔ Latin and formatting are always free and work without an account.",
    "pr.free.t": "Free", "pr.free.d": "To try it out and for light use", "pr.sum": "UZS", "pr.perDay": "AI units · every day", "pr.free.eq": "Renews every day",
    "pr.basic.t": "Basic", "pr.basic.d": "For occasional use",
    "pr.standard.t": "Standard", "pr.standard.d": "For everyday study and work",
    "pr.pro.t": "Pro", "pr.pro.d": "For heavy writers and teams",
    "pr.popular": "Most popular", "pr.month": "UZS / month", "pr.units": "AI units · 30 days",
    "pr.eq.tr": "translations", "pr.or": "or", "pr.eq.chat": "chat questions",
    "pr.f.all": "Every AI feature", "pr.f.month": "Units last the month, no daily cap", "pr.f.free": "Cyrillic ↔ Latin and formatting — unlimited",
    "pr.f.account": "Sign in with Google, Telegram or email", "pr.start": "Get started",
    "pr.note": "1 unit is one translation, edit or formula; a chat question is 2 units, each template section 3. You pay inside the add-in: <b>Account → Subscriptions</b>, by card; it turns on once the payment is checked (usually within a few hours).",
    "soon": "Soon",
    "mock.docName": "Coursework.docx — Word", "mock.r.file": "File", "mock.r.home": "Home", "mock.r.insert": "Insert", "mock.r.layout": "Layout", "mock.r.review": "Review",
    "mock.docTitle": "INTRODUCTION",
    "mock.docP1": "Digital technology has become an essential part of education. Students find information faster, and teachers run their classes in new ways.",
    "mock.before": "This paper looks at how AI is useful in education.",
    "mock.docP2": "The aim of the study is to work out practical recommendations.",
    "mock.connected": "Connected", "mock.n.tr": "Translate", "mock.n.tpl": "Templates",
    "mock.ask": "Rewrite the selected sentence in an academic style",
    "mock.replace": "Replace", "mock.insert": "Insert", "mock.copy": "Copy", "mock.placeholder": "Ask anything…",
    "mock.xName": "Sales report.xlsx — Excel", "mock.r.formulas": "Formulas", "mock.r.data": "Data", "mock.preview": "Soon · preview",
    "mock.x.region": "Region", "mock.x.month": "Month", "mock.x.sales": "Sales, mln", "mock.x.total": "Total (Toshkent)",
    "mock.x.m1": "January", "mock.x.m2": "February", "mock.x.m3": "March",
    "mock.n.formula": "Formula", "mock.n.analyze": "Analyze",
    "mock.xAsk": "Total the sales for Tashkent",
    "mock.xAnswer": "I put a formula in E2: <b>=SUMIF(A2:A9;\"Toshkent\";C2:C9)</b>. The result is 573.9 mln — Tashkent's sales over three months.",
    "mock.apply": "Apply", "mock.explain": "Explain",
    "apps.title": "Where you already work — inside <em>Word</em>, <em>Excel</em> and <em>PowerPoint</em>",
    "apps.lead": "No more copying text between a browser and your document. Qalamly opens in a side pane and works with your document directly.",
    "apps.live": "Available now",
    "apps.word.lead": "Essays, coursework, letters or contracts — for any work on a document.",
    "apps.soon": "In development",
    "apps.notify": "Tell me when it's out",
    "feat.chat.d": "Ask about the selected text or the whole document: summaries, explanations, ideas. Attach images, PDFs and Word, Excel or PowerPoint files too.",
    "feat.tl.d": "A selection, the whole document, or automatically as you type. Rule-based — works offline and without an account.",
    "feat.tr.t": "Translation",
    "feat.tr.d": "Uzbek, Russian, English, Turkish, German, Italian and French. See the translation first, then put it in place with one click.",
    "feat.wr.t": "AI writer",
    "feat.wr.d": "Continue, expand, shorten, academic style, spelling and grammar, introduction, conclusion, abstract and titles.",
    "feat.fm.t": "Academic formatting",
    "feat.fm.d": "One click: Times New Roman, 14 pt, 1.5 spacing, first-line indent and page margins. Or set your own values.",
    "feat.tp.d": "Type a topic — Qalamly drafts an outline first, then writes each section on its own. The finished document, with headings and a table of contents, opens right in Word.",
    "how.1.t": "Install", "how.1.d": "In Word, open Add-ins and find “qalamly”. It takes less than a minute.",
    "how.2.t": "Sign in", "how.2.d": "With Google, Telegram or email. Cyrillic ↔ Latin and formatting need no account at all.",
    "how.3.t": "Select text", "how.3.d": "Pick an action: translate, edit, convert to Latin or format. The result appears in the pane first.",
    "inst.eyebrow": "Install",
    "inst.lead": "The add-in installs from Microsoft's add-in store and updates itself.",
    "inst.web": "Web",
    "inst.win.2": "Click <b>Home</b> → <b>Add-ins</b>. In older versions: <b>Insert</b> → <b>Get Add-ins</b>.",
    "inst.win.3": "Search for <kbd>qalamly</kbd>.",
    "inst.win.4": "Click <b>Add</b> — a <b>qalamly</b> button appears on the ribbon.",
    "inst.mac.2": "From the menu choose <b>Insert</b> → <b>Add-ins</b> → <b>Get Add-ins</b>.",
    "inst.web.2": "Click <b>Home</b> → <b>Add-ins</b>.",
    "inst.req1": "Microsoft 365 (Windows, Mac or web)", "inst.req3": "An internet connection",
    "ws.doc": "Document1", "ws.file": "File", "ws.home": "Home", "ws.insert": "Insert", "ws.design": "Design", "ws.layout": "Layout", "ws.review": "Review",
    "ws.paste": "Paste", "ws.table": "Table", "ws.pics": "Pictures", "ws.shapes": "Shapes", "ws.addins": "Add-ins",
    "ws.hi": "Hi! What shall we write today?", "ws.c1": "Translate", "ws.c2": "Cyrillic → Latin", "ws.c3": "A letter",
    "ws.hello": "Good afternoon", "ws.new": "New", "ws.blank": "Blank document", "ws.tpl1": "Letter", "ws.tpl2": "Resume",
    "ws.store": "Add-ins", "ws.find": "Search add-ins", "ws.desc": "Translate · Cyrillic ↔ Latin · AI", "ws.add": "Add", "ws.done": "Done! qalamly is on the ribbon",
    "beta.badge": "Beta",
    "beta.title": "Until it's listed in the store",
    "beta.download": "Download the manifest file",
    "tr.eyebrow": "Privacy", "tr.title": "Your document stays <em>yours</em>",
    "tr.1.t": "Only what you choose", "tr.1.d": "Text goes to the server only when you run an action.",
    "tr.3.t": "Yours only", "tr.3.d": "The document itself is not stored; only you see your chat history, and you can delete it any time.",
    "tr.4.t": "Secure connection", "tr.4.d": "Everything travels over HTTPS; no secret keys live on your computer.",
    "faq.eyebrow": "FAQ", "faq.title": "Frequently asked <em>questions</em>",
    "faq.q1": "Do I download and install the add-in from this site?",
    "faq.q3": "Is it free? How much does it cost?",
    "faq.a3": "You can start for free. Cyrillic ↔ Latin and formatting work without an account. The AI features (chat, translation, writer, formulas, templates) need an account, and each app gives a limited number of free requests a day. If you need more, there's a monthly subscription: Word and Excel are sold separately, each at 3 plans: <b>Basic</b> 49,000 UZS a month (80 AI units), <b>Standard</b> 99,000 UZS (170 units), <b>Pro</b> 199,000 UZS (360 units). Pay by card inside the add-in under <b>Account → Subscriptions</b>.",
    "faq.q8": "Can I get a refund?",
    "faq.a8": "Yes. If you ask within 3 days of the subscription starting and have used less than 10% of the AI units that payment gave, you get a full refund. If one payment went through twice or the subscription didn't start, the money is always refunded. It goes back to the card you paid from within 5 working days. Ask through Support in the add-in or the <a href=\"support.html\">support page</a>. Details are in the <a href=\"terms.html\">terms of use</a>.",
    "faq.q5": "Are my documents safe?",
    "faq.a5": "Only the text you choose is sent, and only when you run an action; the document itself is not stored on the server. Your chat and results history is in your account only — delete it, or turn sync off, in History. Details in the <a href=\"privacy.html\">privacy policy</a>.",
    "faq.q7": "Which languages does it support?",
    "faq.a7": "The interface is in Uzbek, Russian and English. Translation covers 7 languages: Uzbek, Russian, English, Turkish, German, Italian and French.",
    "cta.badge": "Made in Uzbekistan",
    "ft.tg": "Message us on Telegram", "ft.product": "Product", "ft.help": "Help", "ft.support": "Support center", "ft.more": "More",
    "ft.channel": "Telegram channel", "ft.privacy": "Privacy policy",
    "ft.rights": "© qalamly. All rights reserved.",
    "ft.tm": "Microsoft, Word, Excel and PowerPoint are trademarks of Microsoft Corporation. qalamly is not affiliated with Microsoft.",
    "doc.back": "Home",
    "pv.eyebrow": "Document", "pv.title": "Privacy <em>policy</em>", "tm.title": "Terms of <em>use</em>", "ft.terms": "Terms of use",
    "sp.eyebrow": "Help", "sp.title": "Support <em>center</em>",
    // Excel and Word together
    "cta.add": "Add for free",
    "cta.word": "Add to Word",
    "cta.excel": "Add to Excel",
    "hero.cta": "Add to Word and Excel",
    "hero.note2": "Free · Windows, macOS and the web · 1-minute setup",
    "bc.3.h": "Add it to Word and Excel",
    "bc.3.p": "Word or Excel → Add-ins → “qalamly” → Add",
    "st.3.s": "Word and Excel — Windows, Mac and office.com",
    "st.4.b": "Ready-made templates",
    "st.4.s": "19 Word documents and 8 Excel sheets",
    "feat.chip": "In Word",
    "apps.eyebrow": "One assistant — three apps",
    "apps.excel.lead": "Say it in words — it writes the formula, builds the chart, sorts and formats for you. Every change is undone with one button.",
    "apps.excel.t5": "Spelling",
    "tr.2.t": "You stay in control",
    "tr.2.d": "In Word a change shows in the pane first; in Excel one button undoes it.",
    "inst.title": "<em>No download</em> — you add it from inside Word and Excel",
    "inst.win.1": "Open Microsoft Word or Excel and create any file.",
    "inst.mac.1": "Open Word or Excel on your Mac and create a file.",
    "inst.web.1": "Open Word or Excel on <b>office.com</b> (with a Microsoft account).",
    "inst.req2": "Word or Excel 2016 or newer, Microsoft 365",
    "beta.text": "qalamly is coming to Microsoft's store soon. To try it now, download the add-in file (manifest) for the app you need and add it by hand — you only do this once.",
    "get.win": "Beta: download for Windows",
    "get.phone": "Beta: installs on a computer",
    "beta.win": "One file adds qalamly to both Word and Excel. Download it and double-click it. If Windows warns you: <b>More info</b> → <b>Run anyway</b>. Then close Word and Excel completely and open them again: <b>Home</b> → <b>qalamly</b>.",
    "beta.dlWin": "Install in Word and Excel",
    "beta.winHow": "Files for Word and Excel on the web: <a href=\"manifest.xml\" download=\"qalamly.xml\">Word</a>, <a href=\"manifest-excel.xml\" download=\"qalamly-excel.xml\">Excel</a>. <a href=\"support.html#manifest\">Step-by-step guide</a>",
    "beta.phone": "qalamly works inside Word and Excel on a computer; it can't be installed on a phone. Send yourself the link and open it on your computer to carry on from here.",
    "beta.toTg": "Send with Telegram",
    "beta.copy": "Copy the link",
    "beta.copied": "Copied",
    "beta.dlWord": "Manifest for Word",
    "beta.dlExcel": "Manifest for Excel",
    "beta.how": "How to add it — <a href=\"support.html#manifest\">step-by-step guide</a>. Easiest: Word (<a href=\"https://word.new\" target=\"_blank\" rel=\"noopener\">word.new</a>) or Excel (<a href=\"https://excel.new\" target=\"_blank\" rel=\"noopener\">excel.new</a>) on the web → Add-ins → More Add-ins → My Add-ins → Manage My Add-ins → Upload My Add-in. For Word and Excel on Windows — <a href=\"qalamly-windows.cmd\" download>one file</a>: download it, double-click it and restart the app.",
    "faq.a1": "No. Word and Excel add-ins aren't installed like programs — you add them from inside the app, under Add-ins, and they update themselves. During the beta you can add the manifest file by hand.",
    "faq.q2": "Which versions of Word and Excel does it work in?",
    "faq.a2": "Microsoft 365 (Windows and Mac), Word and Excel 2016, 2019, 2021, 2024, and Word and Excel on the web (office.com). Phone and tablet apps aren't supported yet.",
    "faq.q4": "What can it do in Excel?",
    "faq.a4": "Tell the chat in plain words — it writes formulas, sorts, filters, creates tables, charts and pivot tables, and sets conditional formatting. Plus: 105 functions with explanations, 8 ready-made templates, cell translation, spelling and Cyrillic ↔ Latin checks, comparing two sheets, formatting and data cleanup. The PowerPoint version is in development — we'll announce it on our Telegram channel.",
    "faq.q6": "Will it break the formatting of my document or sheet?",
    "faq.a6": "No. Changes are made with Word's own tools: every word keeps its font and style, and you can undo any change with <kbd>Ctrl</kbd>+<kbd>Z</kbd> (<kbd>⌘</kbd>+<kbd>Z</kbd> on Mac). Excel doesn't undo add-in changes with <kbd>Ctrl</kbd>+<kbd>Z</kbd> — there, every action has an Undo button next to it.",
    "cta.title": "Documents and spreadsheets — with <em>Qalamly</em>",
    "cta.text": "Open Word or Excel, add Qalamly — translation, editing, formulas and charts are now one sentence away.",
    "ft.about": "A smart assistant for Microsoft Word and Excel: translation, Cyrillic ↔ Latin, an AI writer, formulas and charts. PowerPoint — coming soon.",
    "xl.badge": "qalamly for Excel",
    "xl.new": "New",
    "xl.title": "<em>Tell</em> Excel — it does the work",
    "xl.lead": "Formulas, charts, sorting, conditional formatting and pivot tables — in plain words. Qalamly reads your workbook, makes the change right away and undoes each one with a single button.",
    "xd.file": "Sales 2026.xlsx — Excel",
    "xd.live": "Live demo",
    "xd.r.home": "Home",
    "xd.r.insert": "Insert",
    "xd.r.formulas": "Formulas",
    "xd.r.data": "Data",
    "xd.h.region": "Region",
    "xd.h.total": "Total",
    "xd.chart": "Total sales, mln UZS",
    "xd.sheet": "Sales",
    "xd.sheet2": "Expenses",
    "xd.1.ask": "Add a total column and row, and make the table look good",
    "xd.1.ans": "Done — 3 changes:",
    "xd.1.a1": "E2:E6 — a <code>=SUM</code> formula",
    "xd.1.a2": "Row 7 — the grand total",
    "xd.1.a3": "Header, colours and number format",
    "xd.undo": "Undo",
    "xd.2.ask": "Make a chart by region",
    "xd.2.ans": "Column chart added.",
    "xd.2.a1": "Source: A2:A6 and E2:E6",
    "xd.2.a2": "Title and data labels",
    "xd.3.ask": "Highlight the top 3 regions",
    "xd.3.ans": "Toshkent, Samarqand and Fargʻona are highlighted in green.",
    "xd.3.a1": "Conditional formatting: top 3",
    "xd.3.a2": "Data bars in column E",
    "xd.placeholder": "Tell Excel what to do…",
    "xd.s1": "Totals & styling",
    "xd.s2": "Chart",
    "xd.s3": "Analysis",
    "xk.chat.h": "Actions — in plain words",
    "xk.chat.p": "The chat sees your workbook and makes the change itself: formulas, sorting, filters, tables, charts, pivots, sheets and more.",
    "xk.t.sort": "Sort",
    "xk.t.filter": "Filter",
    "xk.t.pivot": "Pivot table",
    "xk.t.cf": "Conditional format",
    "xk.t.chart": "Chart",
    "xk.t.dup": "Duplicates",
    "xk.t.dv": "Dropdown list",
    "xk.t.freeze": "Freeze rows",
    "xk.t.sheets": "Sheets",
    "xk.t.protect": "Protection",
    "xk.fx.k": "Formulas",
    "xk.fx.h": "Functions — explained",
    "xk.fx.p": "Fill in the fields — the formula works in the cell. Or say it in words: the AI writes a new one or explains an existing one.",
    "xk.tpl.k": "Templates",
    "xk.tpl.h": "8 ready-made sheets — one click",
    "xk.tpl.p": "Formulas, formats and charts are ready — just type your own numbers.",
    "xk.tpl.1": "Monthly budget",
    "xk.tpl.2": "Invoice",
    "xk.tpl.3": "Payroll",
    "xk.tpl.4": "Inventory",
    "xk.tpl.5": "Attendance sheet",
    "xk.tpl.6": "Loan calculator",
    "xk.tpl.7": "Task tracker",
    "xk.tpl.8": "Sales report",
    "xk.tr.h": "Translate cells",
    "xk.tr.p": "Text cells are translated into 7 languages — formulas, numbers and dates are left alone.",
    "xk.rv.k": "Review",
    "xk.rv.h": "Spelling, Cyrillic ↔ Latin, compare",
    "xk.rv.p": "Finds mistakes in cells, switches the script and shows the difference between two sheets.",
    "xk.cl.k": "Format & clean",
    "xk.cl.h": "A messy sheet — clean in one click",
    "xk.cl.p": "Currency formats, a neat table, extra spaces and numbers stored as text.",
    "xl.undo": "Every change is undone with a single <b>Undo</b> button",
    "xl.cta": "Add to Excel for free",
    "wl.badge": "qalamly for Word",
    "wl.title": "<em>Tell</em> Word — the document does itself",
    "wl.lead": "Formatting, a table of contents, tables, comments and new sections — in plain words. Qalamly reads your document, makes the change right in it, and Ctrl+Z undoes it any time.",
    "wd.file": "Coursework.docx — Word",
    "wd.r.layout": "Layout",
    "wd.r.refs": "References",
    "wd.toc": "CONTENTS",
    "wd.h1": "Introduction",
    "wd.h2": "1. Digital learning",
    "wd.h3": "2. AI in the classroom",
    "wd.h4": "Conclusion",
    "wd.p1": "Today digital technology has become an essential part of education. Teachers are organising their lessons in new ways.",
    "wd.p2": "Online platforms let students study the material at any time, work on their own and follow their progress.",
    "wd.p3": "Digital tools make lessons more engaging, but they should be used with a clear goal and the teacher's plan.",
    "wd.st.page": "Page 3 of 14",
    "wd.st.words": "3,286 words",
    "wd.1.ask": "Format the document to academic standards",
    "wd.1.ans": "Done — 3 changes:",
    "wd.1.a1": "Times New Roman, 14 pt, 1.5 spacing",
    "wd.1.a2": "Headings — the “Heading 1” style",
    "wd.1.a3": "1.25 cm indent, justified",
    "wd.undo": "Ctrl+Z — undo",
    "wd.2.ask": "Add a table of contents at the top and page numbers at the bottom",
    "wd.2.ans": "Table of contents and page numbers added.",
    "wd.2.a1": "Contents — from every heading",
    "wd.2.a2": "Footer — number in the centre",
    "wd.3.ask": "Write a short conclusion at the end",
    "wd.3.ans": "A “Conclusion” section was added at the end.",
    "wd.3.a1": "Written from what the document says",
    "wd.3.a2": "The heading is in the contents too",
    "wd.placeholder": "Tell Word what to do…",
    "wd.s1": "Formatting",
    "wd.s2": "Contents",
    "wd.s3": "Conclusion",
    "wk.chat.h": "actions — in plain words",
    "wk.chat.p": "The chat reads your document and makes the change right away: text, styles, tables, contents, comments, images and more.",
    "wk.t.style": "Styles",
    "wk.t.table": "Tables",
    "wk.t.toc": "Contents",
    "wk.t.pn": "Page numbers",
    "wk.t.comment": "Comments",
    "wk.t.foot": "Footnotes",
    "wk.t.img": "Images",
    "wk.t.link": "Links",
    "wk.t.cols": "Columns",
    "wk.t.track": "Track changes",
    "wk.wr.h": "actions — select and pick",
    "wk.wr.p": "Continue, expand, shorten, academic style, spelling, introduction, conclusion and abstract. You see the result in the pane first.",
    "wk.a.short": "Shorten",
    "wk.a.acad": "Academic style",
    "wk.a.spell": "Spelling",
    "wk.a.more": "Expand",
    "wk.tpl.h": "19 document types — with an outline",
    "wk.tpl.p": "Type a topic — Qalamly drafts an outline, writes each section on its own and opens the document with headings and a table of contents.",
    "wk.tr.h": "Translation between 7 languages",
    "wk.tr.p": "A selection or the whole document. See the translation first, then put it in place with one click.",
    "wk.tl.p": "A selection, the whole document, or automatically as you type — rule-based.",
    "wk.fm.h": "To the rules — in one click",
    "wk.fm.p": "Font, spacing, first-line indent and page margins. Or set your own values.",
    "wl.undo": "The document changes only where you asked — and <b>Ctrl+Z</b> undoes it any time",
    "wl.cta": "Add to Word for free",
    "tp.1": "Independent study",
    "tp.2": "Coursework",
    "tp.3": "Graduation thesis",
    "tp.4": "Master's thesis",
    "tp.5": "Research article",
    "tp.6": "Conference abstract",
    "tp.7": "Study guide",
    "tp.8": "Official letter",
    "tp.9": "Application",
    "tp.10": "Report",
    "tp.11": "Contract",
    "tp.12": "Résumé",
    "tp.13": "Recommendation letter",
    "tp.more": "and more",
    "pl.badge": "qalamly for PowerPoint",
    "pl.title": "<em>Name</em> a topic — the deck is ready",
    "pl.lead": "Qalamly drafts an outline, builds the slides with text and design, writes speaker notes and translates the slides — without leaving PowerPoint.",
    "pd.file": "Presentation.pptx — PowerPoint",
    "pd.live": "Demo · coming soon",
    "pd.r.design": "Design",
    "pd.r.show": "Slide Show",
    "pd.ph.t": "Click to add title",
    "pd.ph.s": "Subtitle",
    "pd.kicker": "Presentation · 2026",
    "pd.title": "AI in education",
    "pd.sub": "Opportunities, risks and what's next",
    "pd.notes": "Speaker notes",
    "pd.notes.ph": "Click to add notes",
    "pd.notes.tx": "Hello everyone! Today we'll talk about how AI is helping schools and universities, what risks it brings and what lies ahead.",
    "pd.1.ask": "Make a 5-slide deck on “AI in education”",
    "pd.1.ans": "Outline ready, 5 slides created:",
    "pd.1.a1": "Title, 3 main slides and a summary",
    "pd.1.a2": "Each with a heading and bullet points",
    "pd.2.ask": "Make the design dark and modern",
    "pd.2.ans": "New theme applied to every slide.",
    "pd.2.a1": "Dark background and an accent colour",
    "pd.2.a2": "Fonts and layout",
    "pd.3.ask": "Write speaker notes for every slide",
    "pd.3.ans": "Notes written for 5 slides.",
    "pd.3.a1": "Each one a 1-minute talk",
    "pd.3.a2": "In the speaker notes pane",
    "pd.placeholder": "Type the topic of your deck…",
    "pd.s1": "Slides",
    "pd.s2": "Design",
    "pd.s3": "Notes",
    "pk.deck.h": "From a topic — ready slides",
    "pk.deck.p": "Type a topic and the number of slides — Qalamly drafts an outline first, then builds each slide with a heading, bullets and design.",
    "pk.o1": "Title",
    "pk.o2": "What is AI?",
    "pk.o3": "In the classroom",
    "pk.o4": "Risks and limits",
    "pk.o5": "Summary",
    "pk.notes.h": "A talk for every slide",
    "pk.notes.p": "No more wondering what to say: notes are written from each slide and sit in the speaker notes pane.",
    "pk.text.h": "Short, clear slide text",
    "pk.text.p": "Splits long sentences into bullets, suggests titles and checks the spelling.",
    "pk.tr.h": "Translate your slides",
    "pk.tr.p": "The whole deck goes into 7 languages — design and layout stay as they are.",
    "pk.tl.h": "Switch the alphabet in one click",
    "pk.tl.p": "Every slide and note — offline and rule-based.",
    "pl.foot": "The PowerPoint version is <b>in development</b> — be among the first to know",
  },
};

/* ───────── language ───────── */

const LANGS = ["uz", "ru", "en"];
const nodes = [...document.querySelectorAll("[data-i18n]")];
const uzText = new Map(nodes.map((el) => [el, el.innerHTML]));
const uzTitle = document.title;
const reduced = matchMedia("(prefers-reduced-motion: reduce)").matches;
// The visitor's system, to open the right install steps.
const ua = navigator.userAgent;
// iPhones say "like Mac OS X", and iPads call themselves a Mac (with a touch screen).
const onPhone = /Android|iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
const detectedOs = onPhone ? null : /Macintosh|Mac OS X/.test(ua) ? "mac" : /Windows/.test(ua) ? "win" : null;

function initialLang() {
  const asked = new URLSearchParams(location.search).get("lang");
  if (LANGS.includes(asked)) return asked;
  try {
    const saved = localStorage.getItem("qalam-lang");
    if (LANGS.includes(saved)) return saved;
  } catch { /* storage blocked */ }
  const nav = (navigator.language || "").slice(0, 2);
  return nav === "ru" ? "ru" : nav === "en" ? "en" : "uz";
}

let lang = initialLang();

function applyLang(next) {
  lang = next;
  document.documentElement.lang = next;
  for (const el of nodes) {
    const key = el.dataset.i18n;
    el.innerHTML = next === "uz" ? uzText.get(el) : (T[next][key] ?? uzText.get(el));
  }
  const pageTitle = document.body.dataset.title;
  document.title = pageTitle ? `${(T[next]?.[pageTitle] ?? uzTitle.split(" — ")[0]).replace(/<\/?em>/g, "")} — qalamly` : META[next].title;
  if (pageTitle && next === "uz") document.title = uzTitle;
  document.querySelectorAll("[data-set-lang]").forEach((b) => b.setAttribute("aria-checked", String(b.dataset.setLang === next)));
  document.querySelectorAll(".lang-code").forEach((c) => { c.textContent = next.toUpperCase(); });
  document.querySelectorAll(".doc [data-lang]").forEach((a) => a.classList.toggle("on", a.dataset.lang === next));
  try { localStorage.setItem("qalam-lang", next); } catch { /* storage blocked */ }
  syncFeature();
  runTry(false);
  restartMock();
  window.qalamHero?.refresh();
}

// The globe menu: opens on click, closes on a choice, Escape or a click outside.
document.querySelectorAll(".lang").forEach((box) => {
  const btn = box.querySelector(".lang-btn");
  const menu = box.querySelector(".lang-menu");
  const setOpen = (open) => { menu.hidden = !open; btn.setAttribute("aria-expanded", String(open)); };
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    setOpen(menu.hidden);
    if (!menu.hidden) menu.querySelector('[aria-checked="true"]')?.focus();
  });
  menu.querySelectorAll("[data-set-lang]").forEach((b) => b.addEventListener("click", () => {
    applyLang(b.dataset.setLang);
    setOpen(false);
    btn.focus();
  }));
  document.addEventListener("click", (e) => { if (!box.contains(e.target)) setOpen(false); });
  box.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !menu.hidden) { setOpen(false); btn.focus(); }
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      const items = [...menu.querySelectorAll("button")];
      const i = items.indexOf(document.activeElement);
      if (i < 0) return;
      e.preventDefault();
      items[(i + (e.key === "ArrowDown" ? 1 : items.length - 1)) % items.length].focus();
    }
  });
});

/* ───────── store link / beta box ───────── */

if (STORE_URL) {
  document.querySelectorAll("[data-get]").forEach((a) => {
    a.href = STORE_URL;
    a.target = "_blank";
    a.rel = "noopener";
  });
  document.getElementById("beta")?.setAttribute("hidden", "");
} else {
  // Show what this visitor can use: the one-click file on Windows, "open it on a computer" on a
  // phone, the manifests elsewhere.
  const dev = onPhone ? "phone" : detectedOs ?? "other";
  document.querySelectorAll("[data-dev]").forEach((el) => { el.hidden = !el.dataset.dev.split(" ").includes(dev); });
  if (dev === "phone" || dev === "win") {
    // The install buttons go straight there; the steps above are for the store, where it isn't listed yet.
    document.querySelectorAll(`[data-get]:not(.os-pill)${dev === "win" ? ', .os-pill[data-os-link="win"]' : ""}`).forEach((a) => {
      a.href = a.getAttribute("href").replace(/#.*$/, "#beta");
    });
  }
  // The files do nothing on a phone: explain instead of downloading (support page included).
  if (onPhone) document.addEventListener("click", (e) => {
    if (!e.target.closest?.("a[download]")) return;
    e.preventDefault();
    const box = document.getElementById("beta");
    if (box) box.scrollIntoView({ behavior: reduced ? "auto" : "smooth", block: "center" });
    else location.href = "index.html#beta";
  });
}

const copyBtn = document.getElementById("beta-copy");
copyBtn?.addEventListener("click", async () => {
  const link = "https://qalamly.uz/#beta";
  try {
    await navigator.clipboard.writeText(link);
  } catch {
    // In-app browsers (Instagram) may refuse the clipboard: show the link to copy by hand.
    prompt("", link);
    return;
  }
  const [label, done] = copyBtn.querySelectorAll("[data-i18n]");
  label.hidden = true; done.hidden = false;
  setTimeout(() => { label.hidden = false; done.hidden = true; }, 2000);
});

/* ───────── product mock: a rewrite, typed out, then put into the page ───────── */

const answer = document.getElementById("mock-answer");
const caret = document.getElementById("mock-caret");
const actions = document.getElementById("mock-actions");
const sel = document.getElementById("mock-sel");
let mockTimers = [];
function restartMock() {
  if (!answer || !sel) return;
  mockTimers.forEach(clearTimeout);
  mockTimers = [];
  const text = AFTER[lang];
  const before = lang === "uz" ? uzText.get(sel) : T[lang]["mock.before"];
  const run = () => {
    sel.innerHTML = before;
    sel.classList.remove("done");
    answer.textContent = "";
    actions.hidden = true;
    caret.hidden = false;
    if (reduced) {
      answer.textContent = text;
      caret.hidden = true;
      actions.hidden = false;
      return;
    }
    let n = 0;
    const step = () => {
      n = Math.min(text.length, n + 2 + Math.floor(Math.random() * 3));
      answer.textContent = text.slice(0, n);
      if (n < text.length) return mockTimers.push(setTimeout(step, 28));
      caret.hidden = true;
      actions.hidden = false;
      mockTimers.push(setTimeout(() => {
        sel.textContent = text;
        sel.classList.add("done");
      }, 1400));
      mockTimers.push(setTimeout(run, 7000));
    };
    mockTimers.push(setTimeout(step, 900));
  };
  run();
}

/* ───────── tabs (mock: Word / Excel / PowerPoint; install: Windows / Mac / web) ───────── */

function tabs(buttons, show) {
  buttons.forEach((b) => b.addEventListener("click", () => {
    buttons.forEach((x) => x.setAttribute("aria-selected", String(x === b)));
    show(b);
  }));
}
tabs([...document.querySelectorAll(".seg [role=tab]")], (b) => {
  document.querySelectorAll(".lid .window").forEach((w) => { w.hidden = w.id !== b.getAttribute("aria-controls"); });
});
/* ───────── install walkthrough: a drawn Word window, the cursor clicks through each step ───────── */

const walk = (() => {
  const ws = document.getElementById("ws");
  if (!ws) return { setOs() {} };
  const win = ws.querySelector(".ws-win");
  const cur = ws.querySelector(".ws-cur");
  const ring = ws.querySelector(".ws-ring");
  const num = ws.querySelector(".ws-num");
  const query = document.getElementById("ws-q");
  const main = ws.closest(".install-main");
  const QUERY = "qalamly";
  const STATES = ["s-start", "s-store", "s-typing", "s-found", "s-added", "s-installed", "s-toast", "tab-home", "tab-ins"];
  let os = ws.dataset.os;
  let step = 0;
  let token = 0;
  let visible = false;
  let ringOn = null;
  if (reduced) main.classList.add("still");

  const steps = () => [...document.querySelectorAll(`#steps-${os} li`)];
  const el = (t) => (t === "tab" ? ws.querySelector(`.ws-tab[data-tab="${os === "mac" ? "ins" : "home"}"]`) : ws.querySelector(`[data-t="${t}"]`));
  const box = (node) => {
    const a = node.getBoundingClientRect();
    const b = win.getBoundingClientRect();
    return { x: a.left - b.left, y: a.top - b.top, w: a.width, h: a.height };
  };
  const set = (...on) => {
    ws.classList.remove(...STATES);
    ws.classList.add(...on);
    ws.querySelectorAll(".ws-tab").forEach((t) => t.classList.toggle("on", ws.classList.contains(`tab-${t.dataset.tab}`)));
  };
  const add = (c) => {
    ws.classList.add(c);
    if (c.startsWith("tab-")) set(...[...ws.classList].filter((k) => STATES.includes(k) && !k.startsWith("tab-")), c);
  };
  function showRing(t) {
    ringOn = t;
    if (!t) return ring.classList.remove("on");
    const r = box(el(t));
    Object.assign(ring.style, { left: `${r.x - 3}px`, top: `${r.y - 3}px`, width: `${r.w + 6}px`, height: `${r.h + 6}px` });
    ring.classList.add("on");
  }
  function moveTo(t) {
    const r = box(el(t));
    const at = `translate(${r.x + r.w * 0.55}px, ${r.y + r.h * 0.6}px)`;
    cur.style.setProperty("--at", at);
    cur.style.transform = at;
  }
  const wait = (ms, my) => new Promise((ok, no) => setTimeout(() => (my === token ? ok() : no()), ms));
  async function click(t, my) {
    showRing(t);
    moveTo(t);
    await wait(950, my);
    cur.classList.remove("press");
    ring.classList.remove("hit");
    void cur.offsetWidth;
    cur.classList.add("press");
    ring.classList.add("hit");
    await wait(320, my);
  }

  // What the window looks like when a step begins, and the steps themselves.
  const START = [
    () => set("s-start", "tab-home"),
    () => set("tab-home"),
    () => set(os === "mac" ? "tab-ins" : "tab-home", "s-store"),
    () => set(os === "mac" ? "tab-ins" : "tab-home", "s-store", "s-typing", "s-found"),
  ];
  const TARGET = ["blank", "addins", "search", "add"];
  const PLAY = [
    async (my) => { await click("blank", my); ws.classList.remove("s-start"); await wait(500, my); },
    async (my) => {
      if (os === "mac") { await click("tab", my); add("tab-ins"); await wait(350, my); }
      await click("addins", my); add("s-store"); await wait(600, my);
    },
    async (my) => {
      await click("search", my); add("s-typing");
      for (let i = 1; i <= QUERY.length; i++) { query.textContent = QUERY.slice(0, i); await wait(110, my); }
      await wait(350, my); add("s-found"); await wait(500, my);
    },
    async (my) => {
      await click("add", my); add("s-added"); await wait(800, my);
      ws.classList.remove("s-store"); add("s-installed"); showRing(null);
      await wait(700, my); num.textContent = "✓"; showRing("qbtn"); moveTo("qbtn"); add("s-toast"); await wait(2600, my); ws.classList.remove("s-toast");
    },
  ];
  const DUR = [2600, 3600, 3800, 7000];

  function enter(k) {
    step = k;
    steps().forEach((li, i) => {
      li.classList.toggle("on", i === k);
      if (i === k) { li.style.animation = "none"; void li.offsetWidth; li.style.animation = ""; }
    });
    main.style.setProperty("--ws-dur", `${DUR[k]}ms`);
    START[k]();
    query.textContent = k === 3 ? QUERY : "";
    num.textContent = String(k + 1).padStart(2, "0");
  }
  async function play(from) {
    const my = ++token;
    try {
      for (let k = from; ; k = (k + 1) % START.length) {
        enter(k);
        if (k === 0) showRing(null);
        await wait(450, my);
        await PLAY[k](my);
        await wait(900, my);
      }
    } catch { /* a newer run took over */ }
  }
  function still(k) {
    token++;
    enter(k);
    if (k === 2) { add("s-typing"); query.textContent = QUERY; }
    showRing(TARGET[k]);
    moveTo(TARGET[k]);
  }
  const go = (k) => (reduced || !visible ? still(k) : play(k));

  // Clicking a step shows it; the cursor starts once the window is on screen and stops when it leaves.
  document.querySelectorAll(".install-steps .olist li").forEach((li) => {
    li.tabIndex = 0;
    const pick = () => go([...li.parentElement.children].indexOf(li));
    li.addEventListener("click", pick);
    li.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); pick(); } });
  });
  if ("IntersectionObserver" in window && !reduced) {
    new IntersectionObserver(([e]) => {
      visible = e.isIntersecting;
      if (visible) play(step); else token++;
    }, { threshold: 0.35 }).observe(ws);
  }
  addEventListener("resize", () => { if (ringOn) showRing(ringOn); });
  requestAnimationFrame(() => still(0));
  return {
    setOs(next) {
      os = next;
      ws.dataset.os = next;
      go(0);
    },
  };
})();

const osTabs = [...document.querySelectorAll(".tabs [data-os]")];
// The hero's Windows / macOS buttons open the install steps for that system.
document.querySelectorAll("[data-os-link]").forEach((a) => a.addEventListener("click", () => {
  if (!STORE_URL) osTabs.find((b) => b.dataset.os === a.dataset.osLink)?.click();
}));
tabs(osTabs, (b) => {
  osTabs.forEach((x) => { document.getElementById(`steps-${x.dataset.os}`).hidden = x !== b; });
  walk.setOs(b.dataset.os);
});
// Open the tab for the visitor's own system.
if (detectedOs) osTabs.find((b) => b.dataset.os === detectedOs)?.click();

/* ───────── nav: shadow on scroll, mobile menu ───────── */

const nav = document.getElementById("nav");
const onScroll = () => nav?.classList.toggle("scrolled", scrollY > 48);
addEventListener("scroll", onScroll, { passive: true });
onScroll();
const burger = document.querySelector(".burger");
burger?.addEventListener("click", () => {
  const open = nav.classList.toggle("open");
  burger.setAttribute("aria-expanded", String(open));
});
document.querySelectorAll(".mobile-menu a").forEach((a) => a.addEventListener("click", () => {
  nav.classList.remove("open");
  burger?.setAttribute("aria-expanded", "false");
}));

/* ───────── nav: the "Ilovalar" menu (Word, Excel, PowerPoint) ───────── */

document.querySelectorAll(".nav-drop").forEach((box) => {
  const btn = box.querySelector(".nav-drop-btn");
  const menu = box.querySelector(".nav-drop-menu");
  const setOpen = (open) => { menu.hidden = !open; btn.setAttribute("aria-expanded", String(open)); };
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    setOpen(menu.hidden);
    if (!menu.hidden) menu.querySelector("a")?.focus();
  });
  // Hover opens it too, on devices with a mouse.
  if (matchMedia("(hover: hover)").matches) {
    let t;
    box.addEventListener("pointerenter", () => { clearTimeout(t); setOpen(true); });
    box.addEventListener("pointerleave", () => { t = setTimeout(() => setOpen(false), 160); });
  }
  menu.querySelectorAll("a").forEach((a) => a.addEventListener("click", () => setOpen(false)));
  document.addEventListener("click", (e) => { if (!box.contains(e.target)) setOpen(false); });
  box.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !menu.hidden) { setOpen(false); btn.focus(); }
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      const items = [...menu.querySelectorAll("a")];
      const i = items.indexOf(document.activeElement);
      if (i < 0) return;
      e.preventDefault();
      items[(i + (e.key === "ArrowDown" ? 1 : items.length - 1)) % items.length].focus();
    }
  });
});

/* ───────── pricing: Word / Excel, with the prices the admin set ───────── */
// The HTML holds the default plans; the API's public list replaces them when it answers.
// A translation is 1 unit and a chat question 2 (backend/src/me/quota.ts COST).

const API = /(^|\.)qalamly\.uz$/.test(location.hostname) ? "https://api.qalamly.uz" : "";
let plans = null;
let prApp = "word";
const som = (n) => new Intl.NumberFormat("ru-RU").format(n).replace(/\s/g, "\u00a0");
function renderPrices() {
  const p = plans?.products.find((x) => x.id === prApp);
  if (!p) return;
  document.querySelectorAll("[data-pr-free]").forEach((el) => { el.textContent = som(p.freeDaily); });
  for (const t of p.tiers) {
    const set = (attr, v) => document.querySelectorAll(`[${attr}="${t.id}"]`).forEach((el) => { el.textContent = som(v); });
    set("data-pr-price", t.price);
    set("data-pr-units", t.monthlyUnits);
    set("data-pr-tr", t.monthlyUnits);
    set("data-pr-chat", Math.floor(t.monthlyUnits / 2));
  }
}
const prTabs = [...document.querySelectorAll("[data-pr-app]")];
tabs(prTabs, (b) => { prApp = b.dataset.prApp; renderPrices(); });
if (API) {
  fetch(`${API}/billing/plans`).then((r) => (r.ok ? r.json() : null)).then((data) => {
    if (!data?.products?.length) return;
    plans = data;
    renderPrices();
  }).catch(() => { /* offline: the defaults in the page stay */ });
}

/* ───────── hero: a real Kirill ↔ Lotin converter to try ───────── */
// A port of src/modules/transliteration/alifbo.ts (the add-in's own converter): joriy lotin
// ("old") ↔ yangi lotin ("new": Ö Ğ Ş Ç) ↔ kirill ("cyr"), every conversion via "new".

const APOS = "ʻ‘'`’ʼ";
const WORD_RE = new RegExp(`[\\p{L}]+(?:[${APOS}][\\p{L}]*)*`, "gu");
const CYR_VOWELS = "аеёиоуўэюя";
const LAT_VOWELS = "aeiouö";
const detectScript = (t) => (/[Ѐ-ӿ]/.test(t) ? "cyr" : /[ÖöĞğŞşÇç]/.test(t) ? "new" : "old");
const oldToNew = (w) => w
  .replace(new RegExp(`o[${APOS}]`, "g"), "ö")
  .replace(new RegExp(`g[${APOS}]`, "g"), "ğ")
  .replace(/sh/g, "ş")
  .replace(/ch/g, "ç")
  .replace(new RegExp(`[${APOS}]`, "g"), "ʼ");
const newToOld = (w) => w.replace(/ö/g, "oʻ").replace(/ğ/g, "gʻ").replace(/ş/g, "sh").replace(/ç/g, "ch");
const LAT_CYR = { a: "а", b: "б", d: "д", f: "ф", g: "г", h: "ҳ", i: "и", j: "ж", k: "к", l: "л", m: "м", n: "н", o: "о", p: "п", q: "қ", r: "р", s: "с", t: "т", u: "у", v: "в", x: "х", y: "й", z: "з", c: "с", w: "в", ö: "ў", ğ: "ғ", ş: "ш", ç: "ч", ʼ: "ъ" };
const Y_PAIRS = { ye: "е", yo: "ё", yu: "ю", ya: "я" };
function newToCyr(w) {
  let out = "";
  for (let i = 0; i < w.length; i++) {
    const pair = Y_PAIRS[w.slice(i, i + 2)];
    if (pair) { out += pair; i++; continue; }
    const ch = w[i];
    if (ch === "e") { out += i === 0 || LAT_VOWELS.includes(w[i - 1]) ? "э" : "е"; continue; }
    out += LAT_CYR[ch] ?? ch;
  }
  return out;
}
const CYR_LAT = { а: "a", б: "b", в: "v", г: "g", д: "d", ё: "yo", ж: "j", з: "z", и: "i", й: "y", к: "k", л: "l", м: "m", н: "n", о: "o", п: "p", р: "r", с: "s", т: "t", у: "u", ф: "f", х: "x", ц: "ts", ч: "ç", ш: "ş", щ: "şç", ъ: "ʼ", ы: "i", ь: "", э: "e", ю: "yu", я: "ya", ў: "ö", қ: "q", ғ: "ğ", ҳ: "h" };
function cyrToNew(w) {
  let out = "";
  for (let i = 0; i < w.length; i++) {
    const ch = w[i];
    if (ch === "е") {
      const prev = w[i - 1] ?? "";
      out += i === 0 || CYR_VOWELS.includes(prev) || prev === "ъ" || prev === "ь" ? "ye" : "e";
      continue;
    }
    out += CYR_LAT[ch] ?? ch;
  }
  return out;
}
const TO_NEW = { old: oldToNew, new: (w) => w, cyr: cyrToNew };
const FROM_NEW = { old: newToOld, new: (w) => w, cyr: newToCyr };
function restoreCase(src, out) {
  if (!out || src === src.toLowerCase()) return out;
  const letters = src.replace(new RegExp(`[${APOS}]`, "g"), "");
  if (letters.length > 1 && letters === letters.toUpperCase()) return out.toUpperCase();
  if (src[0] !== src[0].toLowerCase()) return out[0].toUpperCase() + out.slice(1);
  return out;
}
function convertScript(text, from, to) {
  if (!text || from === to) return text;
  return text.replace(WORD_RE, (w) => restoreCase(w, FROM_NEW[to](TO_NEW[from](w.toLowerCase()))));
}

const tryInput = document.getElementById("try-input");
const tryOutput = document.getElementById("try-output");
const toButtons = [...document.querySelectorAll(".try-to [data-to]")];
let tryTarget = "old";
function runTry(auto) {
  if (!tryInput) return;
  const from = detectScript(tryInput.value);
  // Typing in the script that is selected as the target flips the target to the other script.
  if (auto && from === tryTarget) tryTarget = from === "cyr" ? "old" : "cyr";
  toButtons.forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.to === tryTarget)));
  tryOutput.textContent = convertScript(tryInput.value, from, tryTarget);
}
tryInput?.addEventListener("input", () => runTry(true));
toButtons.forEach((b) => b.addEventListener("click", () => { tryTarget = b.dataset.to; runTry(false); }));
/* ───────── hero: install buttons for the visitor's system ───────── */

const heroPlay = document.getElementById("hero-play");
if (heroPlay && detectedOs) heroPlay.dataset.osLink = detectedOs;
document.querySelectorAll(".os-pill").forEach((a) => a.classList.toggle("me", a.dataset.osLink === detectedOs));
if (STORE_URL) document.querySelectorAll("[data-beta]").forEach((el) => el.setAttribute("hidden", ""));

/* ───────── features: tool shelf + carousel ───────── */

const tools = [...document.querySelectorAll("#shelf .tool")];
const featDesc = document.getElementById("feat-desc");
let featIndex = 0;
let featTimer;
function syncFeature() {
  const tool = tools[featIndex];
  if (!tool || !featDesc) return;
  tools.forEach((t) => t.classList.toggle("on", t === tool));
  featDesc.innerHTML = tool.querySelector("p").innerHTML;
  document.getElementById("feat-name").innerHTML = tool.querySelector("b").innerHTML;
  document.getElementById("feat-sub").innerHTML = tool.querySelector("small").innerHTML;
  document.getElementById("feat-ic").innerHTML = tool.querySelector(".ic").innerHTML;
  document.getElementById("feat-n").textContent = String(featIndex + 1).padStart(2, "0");
}
function showFeature(i, user) {
  featIndex = (i + tools.length) % tools.length;
  syncFeature();
  if (user) clearInterval(featTimer); // the visitor took over: stop the auto-advance
}
tools.forEach((t, i) => t.addEventListener("click", () => showFeature(i, true)));
document.getElementById("feat-next")?.addEventListener("click", () => showFeature(featIndex + 1, true));
if (!reduced && tools.length) featTimer = setInterval(() => showFeature(featIndex + 1), 4200);

/* ───────── how it works: cards, arrows and the numbered timeline ───────── */

const track = document.getElementById("how-track");
const cards = track ? [...track.querySelectorAll(".hcard")] : [];
const dots = [...document.querySelectorAll("#how-line [data-step]")];
const prog = document.getElementById("how-prog");
let step = 0;
function setStep(i, scroll) {
  step = Math.max(0, Math.min(cards.length - 1, i));
  cards.forEach((c, k) => c.classList.toggle("on", k === step));
  dots.forEach((d, k) => {
    d.classList.toggle("on", k === step);
    d.classList.toggle("done", k < step);
  });
  if (prog && dots.length > 1) {
    const first = dots[0].offsetLeft + dots[0].offsetWidth / 2;
    const at = dots[step].offsetLeft + dots[step].offsetWidth / 2;
    prog.style.left = `${first}px`;
    prog.style.width = `${at - first}px`;
  }
  const prev = document.getElementById("how-prev");
  const next = document.getElementById("how-next");
  if (prev) prev.disabled = step === 0;
  if (next) next.disabled = step === cards.length - 1;
  if (scroll && track) {
    const pad = parseFloat(getComputedStyle(track).scrollPaddingInlineStart) || 0;
    track.scrollTo({ left: cards[step].offsetLeft - track.offsetLeft - pad, behavior: reduced ? "auto" : "smooth" });
  }
}
document.getElementById("how-prev")?.addEventListener("click", () => setStep(step - 1, true));
document.getElementById("how-next")?.addEventListener("click", () => setStep(step + 1, true));
dots.forEach((d, k) => d.addEventListener("click", () => setStep(k, true)));
cards.forEach((c, k) => c.addEventListener("click", () => setStep(k, false)));
addEventListener("resize", () => setStep(step, false));
// Measured after the first paint: reading positions now would make the browser lay out the
// whole page before showing anything, and again once the texts change language.
requestAnimationFrame(() => setStep(0, false));

/* ───────── reveal on scroll ───────── */

const reveals = document.querySelectorAll(".reveal");
if (reduced || !("IntersectionObserver" in window)) {
  reveals.forEach((el) => el.classList.add("in"));
} else {
  const io = new IntersectionObserver((entries) => entries.forEach((e) => {
    if (!e.isIntersecting) return;
    e.target.classList.add("in");
    io.unobserve(e.target);
  }), { rootMargin: "0px 0px -8% 0px", threshold: 0.1 });
  reveals.forEach((el) => (el.closest(".hero") ? requestAnimationFrame(() => el.classList.add("in")) : io.observe(el)));
}

applyLang(lang);

// Document pages hold one article per language: a link such as support.html#manifest goes to
// the heading in the article that is shown (#manifest, #manifest-ru, #manifest-en).
function scrollToShownAnchor() {
  const id = location.hash.slice(1);
  if (!id || !document.querySelector(".doc")) return;
  const target = document.querySelector(`.doc [data-lang].on [id="${CSS.escape(lang === "uz" ? id : `${id}-${lang}`)}"]`);
  target?.scrollIntoView({ block: "start" });
}
scrollToShownAnchor();
addEventListener("hashchange", scrollToShownAnchor);
