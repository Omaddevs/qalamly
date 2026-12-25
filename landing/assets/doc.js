// qalamly landing, "the page is the document": the pane's buttons edit this page, the pen flies out
// and does it. The text these buttons need in another language is in the HTML (data-v). Kirill ↔ Lotin is the real converter (convertScript in site.js), on every text here.

(() => {
  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  const page = document.body;
  const main = document.getElementById("main");
  const pen = document.querySelector(".d-pen");
  const me = document.querySelector(".d-me");
  const ans = document.querySelector(".d-ans");
  const buttons = [...document.querySelectorAll(".d-do [data-do]")];
  const on = { cyr: false, en: false, short: false, mark: false };

  // What the pane says and asks, in the page's language (`lang` is from site.js).
  // say: [done, undone]; apps: [request, answer].
  const SAYS = {
    uz: {
      busy: "Bajaryapman…",
      cyr: ["Tayyor. Butun sahifa kirillchada.", "Tayyor. Sahifa yana lotinchada."],
      en: ["Tayyor. Sarlavha inglizchaga tarjima qilindi.", "Tayyor. Oʻzbekchasi qaytdi."],
      short: ["Tayyor. Matn bitta gapga qisqardi.", "Tayyor. Toʻliq matn qaytdi."],
      mark: ["Tayyor. Muhim joylarini belgiladim.", "Tayyor. Belgilar olib tashlandi."],
      word: ["Matnni lotinga oʻgir", "Tayyor. Matn lotinchada."],
      excel: ["Jamini hisobla va diagramma chiz", "Tayyor. Jami va diagramma joyida."],
      ppt: ["Suvning aylanishi haqida taqdimot tuz", "Tayyor. Slaydlar shabloningizga yozildi."],
      asks: ["Matnni lotinga oʻgir", "Xatolarni tuzat", "Ishga kirish uchun ariza yoz", "Savdoni oy boʻyicha jamla"],
    },
    kaa: {
      busy: "Orınlap atırman…",
      en: ["Tayar. Bas qatar inglizshege awdarıldı.", "Tayar. Qaraqalpaqshası qayttı."],
      short: ["Tayar. Tekst bir gápke qısqardı.", "Tayar. Tolıq tekst qayttı."],
      mark: ["Tayar. Áhmiyetli jerlerin belgiledim.", "Tayar. Belgiler alıp taslandı."],
      word: ["Tekstti latınǵa ótker", "Tayar. Tekst latınsha."],
      excel: ["Jámisin esapla hám diagramma sız", "Tayar. Jámi hám diagramma ornında."],
      ppt: ["Suwdıń aylanıwı haqqında prezentaciya dúz", "Tayar. Slaydlar shablonıńızǵa jazıldı."],
      asks: ["Qátelerdi dúzet", "Ózbekshege awdar", "Jumısqa kiriw ushın arza jaz", "Satıwdı aylar boyınsha jámle"],
    },
    kk: {
      busy: "Орындап жатырмын…",
      en: ["Дайын. Тақырып ағылшыншаға аударылды.", "Дайын. Қазақшасы қайтты."],
      short: ["Дайын. Мәтін бір сөйлемге қысқарды.", "Дайын. Толық мәтін қайтты."],
      mark: ["Дайын. Маңызды жерлерін белгіледім.", "Дайын. Белгілер алып тасталды."],
      word: ["Мәтінді латынға ауыстыр", "Дайын. Мәтін латын әліпбиінде."],
      excel: ["Барлығын есепте де, диаграмма сыз", "Дайын. Қорытынды мен диаграмма орнында."],
      ppt: ["Судың айналымы туралы презентация жаса", "Дайын. Слайдтар үлгіңізге жазылды."],
      asks: ["Қателерді түзет", "Өзбекшеге аудар", "Жұмысқа өтініш жаз", "Сатылымды ай бойынша қос"],
    },
    ky: {
      busy: "Аткарып жатам…",
      en: ["Даяр. Башкы сап англисчеге которулду.", "Даяр. Кыргызчасы кайтты."],
      short: ["Даяр. Текст бир сүйлөмгө кыскарды.", "Даяр. Толук текст кайтты."],
      mark: ["Даяр. Маанилүү жерлерин белгиледим.", "Даяр. Белгилер алынып салынды."],
      word: ["Текстти латынга өткөр", "Даяр. Текст латын арибинде."],
      excel: ["Жалпысын эсептеп, диаграмма чий", "Даяр. Жыйынтык жана диаграмма ордунда."],
      ppt: ["Суунун айланышы тууралуу презентация түз", "Даяр. Слайддар шаблонуңузга жазылды."],
      asks: ["Каталарды оңдо", "Өзбекчеге котор", "Жумушка арыз жаз", "Сатууну ай боюнча кош"],
    },
    tg: {
      busy: "Иҷро карда истодаам…",
      en: ["Тайёр. Сарлавҳа ба англисӣ тарҷума шуд.", "Тайёр. Матни тоҷикӣ баргашт."],
      short: ["Тайёр. Матн то як ҷумла кӯтоҳ шуд.", "Тайёр. Матни пурра баргашт."],
      mark: ["Тайёр. Ҷойҳои муҳимро ҷудо кардам.", "Тайёр. Қайдҳо гирифта шуданд."],
      word: ["Матнро ба лотинӣ гардон", "Тайёр. Матн бо лотинӣ аст."],
      excel: ["Ҳамагиро ҳисоб кун ва диаграмма соз", "Тайёр. Ҳамагӣ ва диаграмма дар ҷояшон."],
      ppt: ["Дар бораи гардиши об презентатсия соз", "Тайёр. Слайдҳо ба қолаби шумо навишта шуданд."],
      asks: ["Хатоҳоро ислоҳ кун", "Ба ӯзбекӣ тарҷума кун", "Аризаи кор навис", "Фурӯшро аз рӯи моҳҳо ҷамъ кун"],
    },
    ru: {
      busy: "Выполняю…",
      en: ["Готово. Заголовок переведён на английский.", "Готово. Русский текст вернулся."],
      short: ["Готово. Текст сокращён до одной фразы.", "Готово. Полный текст вернулся."],
      mark: ["Готово. Главное выделено.", "Готово. Выделение убрано."],
      word: ["Переведи на латиницу", "Готово. Текст на латинице."],
      excel: ["Посчитай итог и построй диаграмму", "Готово. Итог и диаграмма на месте."],
      ppt: ["Сделай презентацию о круговороте воды", "Готово. Слайды записаны в ваш шаблон."],
      asks: ["Исправь ошибки", "Переведи на узбекский", "Напиши заявление на работу", "Сложи продажи по месяцам"],
    },
    en: {
      busy: "Working on it…",
      en: ["Done. The headline is in Uzbek now.", "Done. The English is back."],
      short: ["Done. Cut down to one sentence.", "Done. The full text is back."],
      mark: ["Done. The key points are highlighted.", "Done. Highlights removed."],
      word: ["Convert this to Latin script", "Done. The text is in Latin."],
      excel: ["Work out the total and draw a chart", "Done. Total and chart are in place."],
      ppt: ["Make a presentation on the water cycle", "Done. The slides are written into your template."],
      asks: ["Fix the mistakes", "Translate this into Uzbek", "Write a job application", "Add up sales by month"],
    },
  }[lang];

  /* ── what each button does to the page ── */

  // Names stay as they are, only the Uzbek ending changes: Word'da → Word'да.
  const NAMES = /^([^\p{L}]*(?:qalamly|Word|Excel|PowerPoint|Microsoft|Office|Windows|Mac|Telegram|Finder|AI|Ctrl|Pro|SUM|Insert|Home|Add-ins|More|My|Keep|Run|anyway|info|Upload|Add-in|Manage|Corporation|wef|Z|G))(?=$|[^\p{L}])(.*)$/u;
  const cyrWord = (w) => {
    if (/[Ѐ-ӿ]/.test(w)) return w;
    const m = NAMES.exec(w);
    return m ? m[1] + (m[2] ? convertScript(m[2], "old", "cyr") : "") : convertScript(w.replace(/'(?=(?:da|dan|ga|ni|ning)(?!\p{L}))/u, ""), "old", "cyr");
  };
  let kept = [];
  function setCyr(to) {
    if (!to) { kept.forEach(([n, t]) => { n.data = t; }); kept = []; return; }
    const walk = document.createTreeWalker(main, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => (!/\p{L}/u.test(n.data) || n.parentElement.closest("[lang=en], code, kbd, script, .d-old, .gt-ill, .u-ill, .d-sig, .d-abc, .d-rot, .d-files, .d-scenes") ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT),
    });
    const nodes = [];
    while (walk.nextNode()) nodes.push(walk.currentNode);
    nodes.forEach((n) => { kept.push([n, n.data]); n.data = n.data.replace(/[^\s→↔]+/gu, cyrWord); });
  }
  function setText() {
    const v = on.en ? "en" : on.short ? "short" : "uz";
    document.querySelectorAll("[data-v]").forEach((el) => { el.hidden = !el.dataset.v.split(" ").includes(v); });
    fitName();
  }
  const DO = {
    cyr: { run: () => setCyr(on.cyr), say: SAYS.cyr, area: () => main.querySelectorAll("h1, h2, h3, p, td, summary, li") },
    en: { run: setText, say: SAYS.en, area: () => document.querySelectorAll(".d-first [data-v]"), home: true },
    short: { run: setText, say: SAYS.short, area: () => document.querySelectorAll(".d-first .d-p [data-v]"), home: true },
    mark: { run: () => page.classList.toggle("marked", on.mark), say: SAYS.mark, area: () => main.querySelectorAll("mark") },
  };

  /* ── the pen: out of the pane, over the text, back again (transform only) ── */

  const inView = (el) => { const r = el.getBoundingClientRect(); return r.width && r.bottom > 100 && r.top < innerHeight - 40; };
  function fly(els, width = 640) {
    const now = getComputedStyle(pen).transform;
    pen.getAnimations().forEach((a) => a.cancel());
    const p = pen.getBoundingClientRect();
    const tip = { x: p.left + p.width * 0.54, y: p.top + p.height * 0.97 };
    const rows = els.slice(0, 3).map((el) => el.getBoundingClientRect());
    const at = (x, y, turn) => ({ transform: `translate(${Math.round(x - tip.x)}px, ${Math.round(y - tip.y)}px) rotate(${turn}deg)` });
    const frames = [{ transform: now, easing: "cubic-bezier(.5,0,.2,1)" }];
    rows.forEach((r) => {
      const right = Math.min(r.right, r.left + width, innerWidth - 20);
      frames.push({ ...at(r.left, r.bottom - 6, 24), easing: "ease-in-out" }, { ...at(right, r.bottom - 6, 32), easing: "cubic-bezier(.5,0,.3,1)" });
    });
    frames.push({ transform: "none" });
    return pen.animate(frames, { duration: 900 + rows.length * 420 });
  }

  let busy = false;
  async function press(btn) {
    if (busy) return;
    const key = btn.dataset.do;
    const job = DO[key];
    const label = btn.querySelector(on[key] ? ".b" : ".a").textContent;
    // The English and the short text replace each other.
    const other = { en: "short", short: "en" }[key];
    on[key] = !on[key];
    if (other && on[key]) on[other] = false;
    stopShow();
    busy = true;
    me.hidden = false;
    me.textContent = label;
    ans.textContent = SAYS.busy;
    const finish = () => {
      buttons.forEach((b) => b.setAttribute("aria-pressed", String(on[b.dataset.do])));
      ans.textContent = job.say[on[key] ? 0 : 1];
      busy = false;
    };
    if (still) { job.run(); finish(); return; }
    me.animate([{ opacity: 0, transform: "translateY(16px)" }, { opacity: 1, transform: "none" }], { duration: 320, easing: "cubic-bezier(.2,1,.3,1)" });
    // The text these two change is on the first sheet: go there first.
    if (job.home && !inView(document.querySelector(".d-h1"))) {
      scrollTo({ top: 0, behavior: "smooth" });
      await new Promise((ok) => { let last = -1; const f = () => (scrollY === last ? ok() : ((last = scrollY), setTimeout(f, 90))); setTimeout(f, 90); });
    }
    const before = [...job.area()].filter(inView);
    const flight = fly(before.length ? before : [document.querySelector(".d-sheet")]);
    setTimeout(() => {
      job.run();
      if (key !== "mark") [...job.area()].filter(inView).slice(0, 24).forEach((el, i) => el.animate(
        [{ opacity: 0, transform: "translateY(12px)" }, { opacity: 1, transform: "none" }],
        { duration: 420, delay: i * 45, easing: "cubic-bezier(.2,1,.3,1)", fill: "backwards" },
      ));
    }, 380);
    flight.finished.catch(() => {}).then(finish);
  }
  buttons.forEach((b) => b.addEventListener("click", () => press(b)));

  /* ── the first sheet: three files, the name in the headline and the paper change with the app,
        the pane gets a request and the pen flies in to do it. Runs by itself until the visitor
        presses something; the tabs replay one file. ── */

  const APPS = ["word", "excel", "ppt"];
  const TURN = 7600;
  const first = document.querySelector(".d-first");
  const files = [...document.querySelectorAll(".d-files button")];
  const rots = [...document.querySelectorAll(".d-rot")];
  const sp = document.getElementById("s-p");
  const sh = document.getElementById("s-h");
  const sfx = document.getElementById("s-fx");
  const sum = document.getElementById("s-sum");
  const CYR = [sh.textContent, sp.textContent];
  const LAT = CYR.map((t) => convertScript(t, "cyr", "old"));
  let app = "word";
  let turn = 0; // a new number stops everything the previous turn still had to do
  let auto = !still;

  rots.forEach((r) => r.classList.add("ok"));
  rots.forEach((r) => r.querySelectorAll("b").forEach((b) => {
    b.innerHTML = [...b.textContent].map((c, i) => `<span class="ch" style="--i:${i}">${c}</span>`).join("");
  }));
  // The line makes room for the new name; what follows it slides there instead of jumping.
  function fitName(slide) {
    rots.forEach((r) => {
      const w = r.querySelector(`.d-name[data-app="${app}"]`).offsetWidth;
      if (!w) return;
      const was = r.offsetWidth;
      r.style.width = `${w}px`;
      const next = r.nextElementSibling;
      if (slide && next && was) next.animate([{ transform: `translateX(${was - w}px)` }, { transform: "none" }], { duration: 650, easing: "cubic-bezier(.2,1,.3,1)" });
    });
  }
  // fn(0…1) on every frame; stops when the turn is over.
  const over = (ms, id, fn) => new Promise((ok) => {
    const from = performance.now();
    const f = (t) => {
      if (id !== turn) return;
      const k = Math.min(1, Math.max(0, (t - from) / ms));
      fn(k);
      if (k < 1) requestAnimationFrame(f); else ok();
    };
    requestAnimationFrame(f);
  });
  const wait = (ms, id) => over(ms, id, () => {});
  const money = (n) => String(Math.round(n)).replace(/\B(?=(\d{3})+$)/g, " ");
  const WORK = {
    word(k) { [sh, sp].forEach((el, i) => { const n = Math.round(LAT[i].length * k); const t = LAT[i].slice(0, n) + CYR[i].slice(Math.round(CYR[i].length * k)); if (el.textContent !== t) el.textContent = t; }); },
    excel(k) { const f = "=SUM(B2:B4)"; sfx.textContent = f.slice(0, Math.round(f.length * Math.min(1, k * 2))); sum.textContent = k > 0.5 ? money(3750000 * (1 - (1 - (k - 0.5) * 2) ** 3)) : ""; },
    ppt() {},
  };
  const sceneOf = (a) => document.querySelector(`.d-scene[data-app="${a}"]`);
  const pop = (el) => el.animate([{ opacity: 0, transform: "translateY(16px)" }, { opacity: 1, transform: "none" }], { duration: 320, easing: "cubic-bezier(.2,1,.3,1)" });

  function setApp(a) {
    const prev = app;
    app = a;
    page.dataset.app = a;
    files.forEach((b) => { const me_ = b.dataset.app === a; b.setAttribute("aria-selected", String(me_)); b.tabIndex = me_ ? 0 : -1; });
    rots.forEach((r) => r.querySelectorAll(".d-name").forEach((n) => {
      n.classList.toggle("leave", n.dataset.app === prev && prev !== a);
      n.classList.toggle("on", n.dataset.app === a);
    }));
    fitName(prev !== a && !still);
    if (!still) rots.forEach((r) => r.querySelector(".d-scrib svg").animate([{ transform: "scaleX(0)" }, { transform: "none" }], { duration: 700, delay: 320, easing: "cubic-bezier(.5,0,.2,1)", fill: "backwards" }));
  }

  async function play(a) {
    const id = ++turn;
    setApp(a);
    if (still) { WORK[a](1); return; }
    WORK[a](0);
    const scene = sceneOf(a);
    document.querySelectorAll(".d-scene").forEach((s) => s.classList.remove("run"));
    requestAnimationFrame(() => requestAnimationFrame(() => { if (id === turn) scene.classList.add("run"); }));
    await wait(900, id);
    me.hidden = false; me.textContent = SAYS[a][0]; pop(me);
    ans.textContent = SAYS.busy;
    await wait(600, id);
    const target = { word: [sp], excel: [sum, scene.querySelector(".s-chart")], ppt: [scene.querySelector(".s-slide")] }[a];
    if (inView(target[0])) fly(target, a === "excel" ? 150 : 900);
    await wait(550, id);
    await over(a === "word" ? 1250 : 1500, id, WORK[a]);
    await wait(700, id);
    ans.textContent = SAYS[a][1]; pop(ans);
    await wait(TURN - 5200, id);
    // Waits while the first sheet is out of sight, and for the pane to be free.
    while (id === turn && (!auto || !seen)) await wait(300, id);
    if (id === turn) play(APPS[(APPS.indexOf(a) + 1) % APPS.length]);
  }
  let seen = true;
  // The visitor has taken over: finish what is on the paper at once and stay on this file.
  function stopShow() {
    turn++;
    auto = false;
    page.classList.remove("auto");
    WORK[app](1);
  }
  files.forEach((b, i) => {
    const go = (x) => { if (busy) return; stopShow(); play(x); };
    b.addEventListener("click", () => go(b.dataset.app));
    b.addEventListener("keydown", (e) => {
      const d = { ArrowRight: 1, ArrowLeft: 2 }[e.key];
      if (!d) return;
      const n = files[(i + d) % 3];
      n.focus(); go(n.dataset.app);
    });
  });

  // The pen's eyes follow the pointer.
  const look = document.querySelector(".d-look");
  if (!still && matchMedia("(pointer: fine)").matches) addEventListener("pointermove", (e) => {
    const x = Math.round((e.clientX / innerWidth - 0.85) * 12);
    const y = Math.round((e.clientY / innerHeight - 0.5) * 9);
    look.style.transform = `translate(${x}px, ${y}px)`;
  }, { passive: true });

  /* ── the workbook: the picked row explains itself in the formula bar ── */

  const grid = document.querySelector(".d-grid");
  const cell = document.getElementById("d-cell");
  const tell = document.getElementById("d-tell");
  grid.querySelectorAll("button").forEach((b, i) => {
    const pick = () => {
      grid.style.setProperty("--r", i);
      cell.textContent = `A${i + 2}`;
      tell.textContent = on.cyr ? b.dataset.tell.replace(/[^\s→↔]+/gu, cyrWord) : b.dataset.tell;
    };
    b.addEventListener("focus", pick);
    b.addEventListener("click", pick);
    b.closest("tr").addEventListener("pointerenter", (e) => { if (e.pointerType === "mouse") pick(); });
  });

  /* ── before and after ── */

  const cmp = document.querySelector(".d-cmp");
  const range = cmp.querySelector("input");
  const put = (v) => cmp.style.setProperty("--x", `${v}%`);
  let touched = false;
  range.addEventListener("input", () => { touched = true; put(range.value); });

  /* ── things that happen when they come on screen ── */

  if (auto) page.classList.add("auto");
  play("word");
  document.fonts?.ready.then(() => fitName());
  let fitId;
  addEventListener("resize", () => { clearTimeout(fitId); fitId = setTimeout(fitName, 150); });

  const links = [...document.querySelectorAll(".d-links a")];
  if (!("IntersectionObserver" in window)) return;
  const here = new IntersectionObserver((list) => list.forEach((e) => {
    if (e.isIntersecting) links.forEach((a) => a.classList.toggle("here", a.hash === `#${e.target.parentNode.id}`));
  }), { rootMargin: "-40% 0px -55% 0px" });
  document.querySelectorAll(".d-sheet").forEach((s) => here.observe(s));
  new IntersectionObserver(([e]) => { seen = e.isIntersecting; }, { threshold: 0.25 }).observe(first);
  if (still) return;
  const once = (el, fn) => new IntersectionObserver(([e], io) => { if (e.isIntersecting) { io.disconnect(); fn(); } }, { threshold: 0.6 }).observe(el);
  once(cmp, () => {
    // Shows once that the line moves: all old → mostly new.
    const from = performance.now();
    const step = (t) => {
      if (touched) return;
      const k = Math.min(1, Math.max(0, (t - from) / 1300));
      const v = 92 - 50 * (1 - (1 - k) ** 3);
      put(v); range.value = v;
      if (k < 1) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  });
  const sig = document.querySelector(".d-sig");
  once(sig, () => sig.classList.add("go"));
  const logos = document.querySelector(".d-logos");
  once(logos, () => logos.classList.add("go"));

  // "How to use it": requests type themselves; the install steps light up one after another.
  const ask = document.getElementById("u-ask");
  const steps = document.getElementById("ornatis");
  const vis = new Map();
  const watch = new IntersectionObserver((l) => l.forEach((e) => vis.set(e.target, e.isIntersecting)));
  watch.observe(ask); watch.observe(steps);
  let a = 0, c = 0, hold = 0;
  setInterval(() => {
    if (!vis.get(ask) || document.hidden) return;
    if (hold > 0) { hold--; if (hold === 12) ask.parentNode.classList.add("sent"); if (hold === 8) ask.parentNode.classList.remove("sent"); if (!hold) { a = (a + 1) % SAYS.asks.length; c = 0; } return; }
    ask.textContent = SAYS.asks[a].slice(0, ++c);
    if (c >= SAYS.asks[a].length) hold = 30;
  }, 55);
  let n = 0;
  setInterval(() => {
    if (!vis.get(steps) || document.hidden) return;
    const cards = [...steps.querySelectorAll(".gt-steps:not([hidden]) .gt-card")];
    cards.forEach((x, i) => x.classList.toggle("now", i === n % cards.length));
    n++;
  }, 2200);
})();
