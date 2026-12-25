/* The install guide (install.html): a video beside the steps, for the chosen app (Word, Excel, PowerPoint), system
   (Windows, Mac, browser) and the language of the visitor's own Office. The player is guide.js; here are
   the short Windows and browser scenes, and the words of the simulated screens in Russian and Uzbek.
   The captions are the step cards of the page, so the site's build translates them with the rest. */
(() => {
  "use strict";
  const G = window.qalamGuide;
  const root = document.querySelector(".in-video");
  if (!G || !root) return;
  const { expand, desk, menu, view, item, explorer, crumb, office, officeBody, macScenes, NIB, ICON_DOWN, appOf, rib, spans } = G;

  /* ───────── what the buttons are called: English → [Russian, Uzbek] ───────── */
  // Uzbek names differ between Office versions, so the page always shows the English one next to them.
  // macOS has no Uzbek: names without one stay English.
  const WORDS = {
    "File": ["Файл", "Fayl"], "Home": ["Главная", "Bosh sahifa"], "Insert": ["Вставка", "Qoʻshish"], "Draw": ["Рисование", "Chizish"],
    "Design": ["Конструктор", "Dizayn"], "Layout": ["Макет", "Maket"], "References": ["Ссылки", "Havolalar"], "Mailings": ["Рассылки", "Xatlar"],
    "Page Layout": ["Разметка", "Sahifa maketi"], "Formulas": ["Формулы", "Formulalar"], "Data": ["Данные", "Maʼlumotlar"],
    "Review": ["Рецензирование", "Taqriz"], "View": ["Вид", "Koʻrinish"], "Help": ["Справка", "Yordam"],
    "Paste": ["Вставить", "Joylash"], "Clipboard": ["Буфер обмена", "Bufer"], "Font": ["Шрифт", "Shrift"], "Paragraph": ["Абзац", "Paragraf"],
    "Alignment": ["Выравнивание", "Tekislash"], "Styles": ["Стили", "Uslublar"], "Normal": ["Обычный", "Oddiy"], "No Spac…": ["Без инт…", "Oraliqsiz"],
    "Heading": ["Заголовок", "Sarlavha"], "General": ["Общий", "Umumiy"], "Cond. Fmt": ["Условн.", "Shartli"], "AutoSave ○ Off": ["Автосохранение ○ Выкл.", "Avtosaqlash ○ Oʻchiq"],
    "Add-ins": ["Надстройки", "Qoʻshimchalar"], "More Add-ins": ["Другие надстройки", "Boshqa qoʻshimchalar"], "Get Add-ins": ["Получить надстройки", "Qoʻshimcha olish"],
    "My Add-ins": ["Мои надстройки", "Mening qoʻshimchalarim"], "My Add-ins ▾": ["Мои надстройки ▾", "Mening qoʻshimchalarim ▾"], "MY ADD-INS": ["МОИ НАДСТРОЙКИ", "MENING QOʻSHIMCHALARIM"],
    "See My Add-ins…": ["Просмотреть мои надстройки…"], "Developer Add-ins": ["Надстройки разработчика"], "Office Add-ins": ["Надстройки Office", "Office qoʻshimchalari"], "STORE": ["МАГАЗИН", "DOʻKON"],
    "Manage My Add-ins": ["Управление моими надстройками", "Qoʻshimchalarimni boshqarish"], "Manage My Add-ins ▾": ["Управление моими надстройками ▾", "Qoʻshimchalarimni boshqarish ▾"],
    "Upload My Add-in": ["Отправить мою надстройку", "Qoʻshimchamni yuklash"], "Upload Add-in": ["Отправка надстройки", "Qoʻshimchani yuklash"],
    "Browse…": ["Обзор…", "Tanlash…"], "Upload": ["Отправить", "Yuklash"], "Cancel": ["Отмена", "Bekor qilish"], "Pages": ["Страницы"], "PivotTable": ["Сводная"], "New Slide": ["Создать слайд"],
    "Transitions": ["Переходы", "Oʻtishlar"], "Animations": ["Анимация", "Animatsiya"], "Slide Show": ["Слайд-шоу", "Slayd-shou"], "Slides": ["Слайды", "Slaydlar"],
    "Reset": ["Сбросить", "Tiklash"], "Section": ["Раздел", "Boʻlim"], "Table": ["Таблица"], "Pictures": ["Рисунки"], "Shapes": ["Фигуры"], "Chart": ["Диаграмма"],
    "Add-ins you add will appear here.": ["Здесь появятся ваши надстройки.", "Qoʻshgan qoʻshimchalaringiz shu yerda chiqadi."],
    "Choose the add-in file from your computer.": ["Выберите файл надстройки на компьютере.", "Kompyuteringizdan qoʻshimcha faylini tanlang."],
    // Windows
    "Downloads": ["Загрузки", "Yuklanmalar"], "Documents": ["Документы", "Hujjatlar"], "Pictures ": ["Изображения", "Rasmlar"], "Desktop": ["Рабочий стол", "Ish stoli"], "Music": ["Музыка", "Musiqa"],
    "This PC": ["Этот компьютер", "Bu kompyuter"], "Local Disk (C:)": ["Локальный диск (C:)", "Mahalliy disk (C:)"], "Network": ["Сеть", "Tarmoq"], "Search": ["Поиск", "Qidirish"],
    "+ New ▾": ["+ Создать ▾", "+ Yangi ▾"], "Cut": ["Вырезать", "Kesish"], "Copy": ["Копировать", "Nusxalash"], "Rename": ["Переименовать", "Nomlash"], "Share": ["Поделиться", "Ulashish"], "Sort ▾": ["Сортировать ▾", "Saralash ▾"], "View ▾": ["Просмотр ▾", "Koʻrinish ▾"],
    "Keep": ["Сохранить", "Saqlash"], "Delete": ["Удалить", "Oʻchirish"], "This file may be dangerous": ["Этот файл может быть опасным", "Bu fayl xavfli boʻlishi mumkin"], "Open file": ["Открыть файл", "Faylni ochish"],
    "Windows protected your PC": ["Система Windows защитила ваш компьютер", "Windows kompyuteringizni himoya qildi"],
    "Microsoft Defender SmartScreen prevented an unrecognized app from starting. Running this app might put your PC at risk.": ["Фильтр SmartScreen в Microsoft Defender предотвратил запуск неопознанного приложения, которое может подвергнуть компьютер риску.", "Microsoft Defender SmartScreen notanish ilovaning ishga tushishini toʻxtatdi. U kompyuterga xavf tugʻdirishi mumkin."],
    "More info": ["Подробнее", "Batafsil"], "Run anyway": ["Выполнить в любом случае", "Baribir ishga tushirish"], "Don't run": ["Не выполнять", "Ishga tushirmaslik"],
    "App: qalamly-windows.cmd": ["Приложение: qalamly-windows.cmd", "Ilova: qalamly-windows.cmd"], "Publisher: Unknown publisher": ["Издатель: Неизвестный издатель", "Nashriyotchi: Nomaʼlum"],
    // Mac
    "Edit": ["Правка"], "Go": ["Переход"], "Window": ["Окно"], "Format": ["Формат"], "Tools": ["Сервис"], "History": ["История"], "Bookmarks": ["Закладки"],
    "Recents": ["Недавние"], "Applications": ["Программы"], "Favourites": ["Избранное"], "Locations": ["Места"], "untitled folder": ["новая папка"],
    "New Folder": ["Новая папка"], "Get Info": ["Свойства"], "Paste Item": ["Вставить объект"], "Use Stacks": ["Использовать стопки"], "Sort By": ["Сортировать"], "Show View Options": ["Показать параметры вида"],
    "Open": ["Открыть"], "Open With": ["Открыть в программе"], "Move to Bin": ["Переместить в Корзину"], "Duplicate": ["Дублировать"], "Quick Look": ["Быстрый просмотр"], "Share…": ["Поделиться…"],
    "Back": ["Назад"], "Forward": ["Вперед"], "Enclosing Folder": ["Объемлющая папка"], "Utilities": ["Утилиты"], "Go to Folder…": ["Переход к папке…"], "Connect to Server…": ["Подключение к серверу…"], "⌕ Search": ["⌕ Поиск"],
  };
  // Mac Office and Finder have no Uzbek.
  const word = (en, ui, mac) => {
    const w = WORDS[en] || WORDS[`${en} `];
    if (!w || ui === "en" || (ui === "uz" && mac)) return en;
    return w[ui === "ru" ? 0 : 1] || en;
  };

  const st = { app: "word", os: "win", ui: "en" };
  const mac = () => st.os === "mac";
  function loc(el) {
    if (st.ui === "en") return;
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let n; (n = walk.nextNode()); ) {
      const t = n.data.trim();
      if (!t || n.parentElement.closest(".pn-b, .pn-in, .ap-grid")) continue;
      const m = /^Copy “(.+)”$/.exec(t);
      const v = m && st.ui === "ru" ? `Скопировать «${m[1]}»` : word(t, st.ui, mac());
      if (v !== t) n.data = n.data.replace(t, () => v);
    }
  }

  /* ───────── scenes (the steps' language is explained in guide.js) ───────── */
  const say = (k) => document.querySelector(`.in-say [data-k="${k}"]`)?.textContent ?? "";
  const CMD = "qalamly-windows.cmd";
  // Word for word what the file prints: all three languages, the visitor's one highlighted.
  const DONE = [
    ["uz", `Tayyor! Word'da yuqoridagi "Bosh sahifa" (Home) varag'ining o'ng chetida qalamly tugmasini bosing.`],
    ["ru", `Готово! В Word на вкладке "Главная" (Home) справа нажмите кнопку qalamly.`],
    ["en", "Done! In Word, press the qalamly button at the right end of the Home tab."],
  ];
  const browser = (url, title, inner, run = "") => `<div class="w-win pop on" data-k="br" style="left:40px;top:18px;width:720px;height:420px">
      <div class="b-tabs"><div class="b-tab"><img src="/assets/favicon.png" alt="">${title}</div></div>
      <div class="b-tool"><span>←</span><span>→</span><span>↻</span><div class="b-url">${url}</div><span class="b-dlbtn" data-k="dlb">${ICON_DOWN}</span><span>⋯</span></div>${inner}</div>`;
  const sitePage = (button) => `<div class="b-page"><div class="b-card in-page"><span class="in-lg">${NIB}</span><h4>qalamly</h4><p>${say("bit")}</p><span class="b-btn" data-k="dl">${ICON_DOWN}${button}</span></div></div>`;

  function winScenes(c) {
    return [
      [desk(c, browser("qalamly.uz", "qalamly", sitePage(say("dl")) + `<div class="b-fly pop" data-k="fly"><h5>Downloads</h5>
          <div class="pop on" data-k="ask"><div class="b-dl"><i class="fi bat"></i><div><b>${CMD}</b><small>This file may be dangerous</small></div></div><div class="in-keep"><span class="bt pri" data-k="keep">Keep</span><span class="bt">Delete</span></div></div>
          <div class="pop" data-k="got"><div class="b-dl"><i class="fi bat"></i><div><b>${CMD}</b><a>Open file</a></div></div></div></div>`), ["edge"]),
        [["w", 500], ["go", "dl"], ["on", "dlb"], ["on", "fly"], ["w", 1100], ["go", "keep"], ["off", "ask"], ["on", "got"], ["w", 900]]],

      [desk(c, explorer({ on: false, title: "Home", addr: crumb("Home"), side: "sd-home",
          views: view("v-home", true, item("", "fo", "Desktop") + item("", "fo", "Documents") + item("", "fo", "Music")) + view("v-dl", false, item("f-cmd", "bat", CMD, "wide")) })),
        [["w", 400], ["go", "tb-exp"], ["on", "ex"], ["cl", "tb-exp", "run"], ["w", 700], ["go", "sd-dl"], ["one", "sd-dl", "act"], ["off", "v-home"], ["on", "v-dl"], ["txt", "addr", crumb("Downloads")], ["txt", "ttl", "Downloads"], ["w", 800],
          ["dbl", "f-cmd"], ["one", "f-cmd", "sel"], ["w", 900]]],

      [desk(c, explorer({ title: "Downloads", addr: crumb("Downloads"), side: "sd-dl", views: view("v-dl", true, item("f-cmd", "bat", CMD, "wide sel")) })
          + `<div class="in-ss pop" data-k="ss"><h5>Windows protected your PC</h5><p>Microsoft Defender SmartScreen prevented an unrecognized app from starting. Running this app might put your PC at risk.</p>
            <u class="pop on" data-k="more">More info</u><div class="pop" data-k="info"><p>App: ${CMD}</p><p>Publisher: Unknown publisher</p></div>
            <div class="in-ss-f"><span class="pop" data-k="run">Run anyway</span><span>Don't run</span></div></div>`, ["exp"]),
        [["w", 400], ["on", "ss"], ["w", 1300], ["go", "more"], ["off", "more"], ["on", "info"], ["on", "run"], ["w", 1000], ["go", "run"], ["off", "ss"], ["w", 500]]],

      [desk(c, office({ ...c, app: "word", A: "Word" }, { on: false, q: true })
          + `<div class="in-con pop on" data-k="con"><div class="w-bar">${CMD}<span class="ctl"><i>—</i><i>▢</i><i>✕</i></span></div><pre><span>qalamly — Word, Excel va PowerPoint uchun plagin qo'shilmoqda...</span><span class="pop" data-k="l2">${DONE.map(([ui, x]) => `<span${ui === st.ui ? ' class="me"' : ""}>${x}</span>`).join("")}</span></pre></div>`),
        [["w", 1700], ["on", "l2"], ["m", "l2"], ["w", 1500], ["on", "app"], ["w", 1500]]],

      [desk(c, office(c, { on: st.app === "word", q: true }), st.app === "word" ? ["app"] : []),
        [["w", 500], ...(st.app === "word" ? [] : [["go", "tb-app"], ["cl", "tb-app", "run"], ["on", "app"], ["w", 900]]),
          ["go", "qbtn"], ["on", "pane"], ["w", 500], ["m", "pmsg"], ["w", 300], ["key", c.L.ready, "ok"], ["w", 2000]]],
    ];
  }

  const NEW = { word: "word.new", excel: "excel.new", ppt: "powerpoint.new" };
  const webOffice = (c, q) => {
    const R = rib(c);
    return browser(NEW[c.app] || NEW.word, c.A, `<div class="ap ${c.app} in-web">
      <div class="ap-tabs"><span class="file">File</span><span class="on">Home</span><span>Insert</span>${spans(R.web)}<span>Review</span><span>View</span><span>Help</span></div>
      <div class="ap-rib"><div class="rgp"><div class="rr"><span class="rbig"><i class="sq paste"></i>Paste</span></div><span>Clipboard</span></div>
        <div class="rgp"><div class="rr"><span class="inp" style="width:84px;height:20px">Aptos</span><b>B</b><i>I</i><u>U</u></div><span>Font</span></div>
        <div class="rgp"><div class="rr" style="font-size:15px;letter-spacing:3px">≡≡≡≡</div><span>${R.para}</span></div>
        <div class="rgp" style="border:0"><div class="rr"><span class="rbig" data-k="addins"><i class="sq add"></i>Add-ins</span><span class="rbig ql pop${q ? " on" : ""}" data-k="qbtn"><i class="sq">${NIB}</i>qalamly</span></div><span>&nbsp;</span></div></div>
      <div class="ap-body">${officeBody(c)}</div></div>`);
  };
  const dialog = (on) => `<div class="dlg pop${on ? " on" : ""}" data-k="oad" style="left:120px;top:60px;width:560px;height:340px"><div class="w-bar">Office Add-ins<span class="ctl"><i>✕</i></span></div>
      <div class="oa-tabs"><span class="on">MY ADD-INS</span><span>STORE</span><span data-k="mng" class="in-mng">Manage My Add-ins ▾</span></div><div class="oa-body"><p style="margin:0;color:#666">Add-ins you add will appear here.</p></div></div>`;

  function webScenes(c) {
    return [
      [desk(c, browser("qalamly.uz", "qalamly", sitePage(c.file) + `<div class="b-fly pop" data-k="fly"><h5>Downloads</h5><div class="b-dl"><i class="fi xm"></i><div><b>${c.file}</b><a>Open file</a></div></div></div>`), ["edge"]),
        [["w", 500], ["go", "dl"], ["on", "dlb"], ["on", "fly"], ["w", 500], ["m", "fly"], ["w", 900]]],
      [desk(c, webOffice(c) + menu("afly", [["<b>Add-ins</b>"], "-", ["Translator"], ["Wikipedia"], "-", ["More Add-ins", "more"]]) + dialog(false), ["edge"]),
        [["w", 900], ["go", "addins"], ["menu", "afly"], ["w", 800], ["go", "more"], ["off", "afly"], ["on", "oad"], ["w", 900]]],
      [desk(c, webOffice(c) + dialog(true) + menu("mm", [["My Add-ins"], ["Upload My Add-in", "upm"]])
          + `<div class="dlg pop" data-k="upl" style="left:220px;top:130px;width:360px;height:190px"><div class="w-bar">Upload Add-in<span class="ctl"><i>✕</i></span></div><div class="dlg-body" style="background:#fff"><p style="margin:0 0 14px">Choose the add-in file from your computer.</p><span class="inp" data-k="fn" style="width:210px;height:26px">&nbsp;</span> <span class="bt" data-k="brw">Browse…</span></div><div class="dlg-foot"><span class="bt blue" data-k="go">Upload</span><span class="bt">Cancel</span></div></div>
          <div class="dlg pop" data-k="pick" style="left:170px;top:90px;width:460px;height:270px"><div class="w-bar">Open<span class="ctl"><i>✕</i></span></div><div class="dlg-body" style="background:#fff"><p style="margin:0 0 10px;color:#666">Downloads</p>${item("pf", "xm", c.file)}</div></div>`, ["edge"]),
        [["w", 500], ["go", "mng"], ["menu", "mm"], ["w", 600], ["go", "upm"], ["off", "mm"], ["on", "upl"], ["w", 700], ["go", "brw"], ["on", "pick"], ["w", 600], ["dbl", "pf"], ["off", "pick"], ["txt", "fn", c.file], ["w", 700], ["go", "go"], ["off", "upl"], ["off", "oad"], ["w", 300], ["on", "qbtn"], ["w", 900]]],
      [desk(c, webOffice(c, true), ["edge"]),
        [["w", 500], ["go", "qbtn"], ["on", "pane"], ["w", 500], ["m", "pmsg"], ["w", 300], ["key", c.L.ready, "ok"], ["w", 2000]]],
    ];
  }
  const wrap = (list) => list.map(([html, steps]) => ({ html, steps: expand(steps) }));
  // The Mac walkthrough of guide.js, its last two scenes in one: choose qalamly, the pane opens.
  function macGuide(c) {
    const s = macScenes({ ...c, L: { ...c.L, betaH: "qalamly", betaP: say("bit"), btn: { word: "Word: qalamly.xml", excel: "Excel: qalamly-excel.xml", ppt: "PowerPoint: qalamly-powerpoint.xml" } } });
    return [...s.slice(0, 4), { html: s[4].html, steps: [...s[4].steps, ...expand([["on", "pane"], ["w", 500], ["m", "pmsg"], ["w", 300], ["key", c.L.ready, "ok"], ["w", 2000]])] }];
  }

  /* ───────── the page ───────── */
  const $$ = (s) => [...document.querySelectorAll(s)];
  const list = () => document.querySelector(`.in-steps[data-os="${st.os}"]`);
  const cards = () => [...list().children];
  const player = document.createElement("div");
  player.className = "wg";
  player.dataset.wg = "ext";
  root.replaceChildren(player);

  /** The names of the buttons on the page, in the language of the visitor's Office. */
  function names() {
    const A = appOf(st.app);
    const DL = { word: "/manifest.xml", excel: "/manifest-excel.xml", ppt: "/manifest-powerpoint.xml" };
    $$("[data-app-name]").forEach((e) => { e.textContent = A.A; });
    $$("[data-app-file]").forEach((e) => { e.textContent = A.file; });
    $$("[data-app-dl]").forEach((a) => { a.href = DL[st.app] || DL.word; a.download = A.file; });
    $$("[data-app-new]").forEach((a) => { a.textContent = NEW[st.app] || NEW.word; a.href = `https://${NEW[st.app] || NEW.word}`; });
    $$("[data-app-path]").forEach((e) => { e.textContent = `~/Library/Containers/com.microsoft.${A.box}/Data/Documents`; });
    $$("[data-u]").forEach((e) => {
      const onMac = !!e.closest('[data-os="mac"]');
      const v = word(e.dataset.u, st.ui, onMac);
      e.textContent = v;
      if (st.ui === "uz" && v !== e.dataset.u) { const s = document.createElement("i"); s.textContent = ` (${e.dataset.u})`; e.append(s); }
    });
  }

  const api = G.mount(player, {
    app: () => st.app, ui: () => st.ui, mac, loc,
    scenes: (c) => (mac() ? macGuide(c) : wrap(st.os === "web" ? webScenes(c) : winScenes(c))),
    steps: () => cards().map((li) => [li.querySelector("h3").textContent, `<b>${li.querySelector("h3").innerHTML}</b>`]),
    onStep: (i, on) => cards().forEach((li, j) => { li.classList.toggle("on", !!on && j === i); li.classList.toggle("done", !!on && j < i); }),
    onEnd: () => cards().forEach((li) => { li.classList.remove("on"); li.classList.add("done"); }),
  });

  const ready = { word: 1, excel: 1, ppt: 1 };
  function show() {
    const soon = !ready[st.app];
    document.querySelector(".in-body").hidden = soon;
    document.querySelector(".in-soon").hidden = !soon;
    document.querySelector(".p-sheet").dataset.app = st.app;
    $$("[data-pick]").forEach((b) => { const [k, v] = b.dataset.pick.split(":"); b.setAttribute("aria-pressed", String(st[k] === v)); });
    if (soon) return;
    $$(".in-steps").forEach((o) => { o.hidden = o.dataset.os !== st.os; });
    names();
    api.reset();
  }
  function url() {
    const u = new URL(location.href);
    if (st.app === "word") u.searchParams.delete("app"); else u.searchParams.set("app", st.app);
    u.searchParams.set("os", st.os);
    history.replaceState(history.state, "", u);
  }
  $$("[data-pick]").forEach((b) => b.addEventListener("click", () => {
    const [k, v] = b.dataset.pick.split(":");
    if (st[k] === v) return;
    st[k] = v;
    if (k === "ui") try { localStorage.setItem("qalam-office-lang", v); } catch { /* storage blocked */ }
    url();
    show();
  }));
  $$(".in-steps > li > button").forEach((b) => b.addEventListener("click", () => {
    api.play(cards().indexOf(b.parentElement));
    // On a narrow screen the video is above the steps.
    if (root.getBoundingClientRect().top < 0) root.scrollIntoView({ block: "center", behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
  }));
  $$("[data-copy]").forEach((b) => b.addEventListener("click", async () => {
    try { await navigator.clipboard.writeText(b.previousElementSibling.textContent); } catch { return; }
    const [a, z] = b.children;
    a.hidden = true; z.hidden = false;
    setTimeout(() => { a.hidden = false; z.hidden = true; }, 1600);
  }));

  // Start with what this visitor has: the link's app, their system, and the language of their computer.
  const query = new URLSearchParams(location.search);
  const one = (v, all) => (all.includes(v) ? v : null);
  st.app = one(query.get("app"), ["word", "excel", "ppt"]) ?? "word";
  st.os = one(query.get("os"), ["win", "mac", "web"]) ?? (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints < 2 ? "mac" : "win");
  let saved = null;
  try { saved = localStorage.getItem("qalam-office-lang"); } catch { /* storage blocked */ }
  const has = (navigator.language || "").slice(0, 2);
  st.ui = one(saved, ["uz", "ru", "en"]) ?? one(has, ["uz", "ru", "en"]) ?? (document.documentElement.lang === "en" ? "en" : "ru");
  document.body.classList.add("marked");
  show();
})();
