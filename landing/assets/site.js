// qalamly landing: language menu, the product mock, tabs, menu and reveal.
// The Uzbek text lives in the HTML; scripts/build-site.mjs writes the pages in other languages
// from texts.mjs and texts/, so every language is in the HTML that search engines read.

/* ───────── settings ───────── */

// Once the add-in is listed in Microsoft's store (AppSource), put its page here: every
// "Add to Word" button then opens it, and the beta (manifest) box is hidden.
const STORE_URL = "";

/* ───────── texts ───────── */

const AFTER = {
  uz: "Mazkur tadqiqotda sunʼiy intellektning taʼlim jarayonidagi ahamiyati va undan samarali foydalanish yoʻllari tahlil qilinadi.",
  ru: "В данной работе анализируется роль искусственного интеллекта в образовательном процессе и пути его эффективного применения.",
  en: "This study examines the role of artificial intelligence in the learning process and ways to apply it effectively.",
};

/* ───────── language ───────── */

const LANGS = ["uz", "kaa", "kk", "ky", "tg", "ru", "en"];
const reduced = matchMedia("(prefers-reduced-motion: reduce)").matches;
// The visitor's system, to open the right install steps.
const ua = navigator.userAgent;
// iPhones say "like Mac OS X", and iPads call themselves a Mac (with a touch screen).
const onPhone = /Android|iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
const detectedOs = onPhone ? null : /Macintosh|Mac OS X/.test(ua) ? "mac" : /Windows/.test(ua) ? "win" : null;

// Each language has its own address (/, /ru/, /kk/ …): the page is already written in it.
const lang = LANGS.includes(document.documentElement.lang) ? document.documentElement.lang : "uz";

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
  // Links to the same page in another language. The choice is kept: "/" then opens in it (see the
  // script in the page's head), and the place on the page (#narxlar) goes along.
  menu.querySelectorAll("[data-set-lang]").forEach((a) => a.addEventListener("click", () => {
    try { localStorage.setItem("qalam-lang-pick", a.dataset.setLang); } catch { /* storage blocked */ }
    a.hash = location.hash;
  }));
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

/* ───────── store link / beta box ───────── */

if (STORE_URL) {
  document.querySelectorAll("[data-get]").forEach((a) => {
    a.href = STORE_URL;
    a.target = "_blank";
    a.rel = "noopener";
  });
  document.querySelectorAll("[data-beta], [data-dev]").forEach((el) => el.setAttribute("hidden", ""));
  document.querySelectorAll("[data-store]").forEach((el) => { el.hidden = false; });
} else {
  // Show what this visitor can use: the one-click file on Windows, the steps on a Mac or in a
  // browser, "send it to my computer" on a phone.
  const dev = onPhone ? "phone" : detectedOs ?? "other";
  document.querySelectorAll("[data-dev]").forEach((el) => { el.toggleAttribute("hidden", !el.dataset.dev.split(" ").includes(dev)); });
  document.querySelectorAll("[data-dl]").forEach((a) => {
    if (dev === "win") {
      a.href = "/qalamly-windows.cmd";
      a.setAttribute("download", "");
      a.dataset.winFile = "";
    } else if (dev === "phone") {
      a.href = document.getElementById("beta-tg").href;
      a.target = "_blank";
      a.rel = "noopener";
    }
  });
  // The file is on its way: take the visitor to what comes next.
  document.querySelectorAll("[data-win-file]").forEach((a) => a.addEventListener("click", () => {
    pickOs("win");
    document.getElementById("get-started").hidden = false;
    document.getElementById("get-steps-win").classList.add("started");
    if (a.dataset.dl !== undefined) document.getElementById("beta").scrollIntoView({ behavior: reduced ? "auto" : "smooth", block: "start" });
  }));
  // The files do nothing on a phone: explain instead of downloading (support page included).
  if (onPhone) document.addEventListener("click", (e) => {
    if (!e.target.closest?.("a[download]")) return;
    e.preventDefault();
    const box = document.getElementById("beta");
    if (box) box.scrollIntoView({ behavior: reduced ? "auto" : "smooth", block: "center" });
    else location.href = "./#beta";
  });
}

// The folder the Mac steps need, for Word, Excel or PowerPoint (its container is spelled "Powerpoint");
// it follows the file that was downloaded.
const macPath = document.getElementById("gt-path");
const pathBtns = [...document.querySelectorAll("[data-path]")];
function setPath(app) {
  pathBtns.forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.path === app)));
  macPath.textContent = `~/Library/Containers/com.microsoft.${app}/Data/Documents`;
}
pathBtns.forEach((b) => b.addEventListener("click", () => setPath(b.dataset.path)));
document.querySelectorAll("[data-app-dl]").forEach((a) => a.addEventListener("click", () => setPath({ excel: "Excel", ppt: "Powerpoint" }[a.dataset.appDl] || "Word")));

const copyBtn = document.getElementById("beta-copy");
async function copyFrom(btn, text) {
  try {
    await navigator.clipboard.writeText(text);
  } catch {
    // In-app browsers (Instagram) may refuse the clipboard: show the text to copy by hand.
    prompt("", text);
    return;
  }
  const [label, done] = btn.querySelectorAll("[data-i18n]");
  label.hidden = true; done.hidden = false;
  setTimeout(() => { label.hidden = false; done.hidden = true; }, 2000);
}
copyBtn?.addEventListener("click", () => copyFrom(copyBtn, "https://qalamly.uz/#beta"));
const pathCopy = document.getElementById("gt-copy");
pathCopy?.addEventListener("click", () => copyFrom(pathCopy, macPath.textContent));

/* ───────── product mock: a rewrite, typed out, then put into the page ───────── */

const answer = document.getElementById("mock-answer");
const caret = document.getElementById("mock-caret");
const actions = document.getElementById("mock-actions");
const sel = document.getElementById("mock-sel");
const mockBefore = sel?.innerHTML;
let mockTimers = [];
function restartMock() {
  if (!answer || !sel) return;
  mockTimers.forEach(clearTimeout);
  mockTimers = [];
  const text = AFTER[lang] ?? AFTER.ru;
  const before = mockBefore;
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

// Two sets of tabs: the steps shown now (#get-tabs) and the store walkthrough.
const getTabs = [...document.querySelectorAll("#get-tabs [data-os]")];
const osTabs = [...document.querySelectorAll(".install-main .tabs [data-os]")];
function pickOs(os) {
  [getTabs, osTabs].forEach((set) => set.find((b) => b.dataset.os === os)?.click());
}
tabs(getTabs, (b) => {
  getTabs.forEach((x) => { document.getElementById(`get-steps-${x.dataset.os}`).hidden = x !== b; });
  document.getElementById("get-plain").hidden = b.dataset.os !== "win";
  if (b.dataset.os !== "win") document.getElementById("get-started").hidden = true;
});
tabs(osTabs, (b) => {
  osTabs.forEach((x) => { document.getElementById(`steps-${x.dataset.os}`).hidden = x !== b; });
  walk.setOs(b.dataset.os);
});
// Windows / Mac / Browser links open the steps for that system.
document.querySelectorAll("[data-os-link]").forEach((a) => a.addEventListener("click", () => { if (!STORE_URL) pickOs(a.dataset.osLink); }));
// Open the tab for the visitor's own system; elsewhere (Linux, Chromebook) the browser works.
pickOs(detectedOs ?? "web");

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

/* ───────── nav: "Install" opens the guides (Word, Excel, PowerPoint) ───────── */

document.querySelectorAll(".nav-drop").forEach((box) => {
  const btn = box.querySelector(".nav-drop-btn");
  const menu = box.querySelector(".nav-drop-menu");
  const setOpen = (open) => { menu.hidden = !open; btn.setAttribute("aria-expanded", String(open)); };
  const mouse = matchMedia("(hover: hover)").matches;
  // The name is a link to the guide. Without a mouse the first tap opens the menu instead.
  btn.addEventListener("click", (e) => {
    if (mouse || !menu.hidden) return;
    e.preventDefault();
    e.stopPropagation();
    setOpen(true);
  });
  btn.addEventListener("keydown", (e) => {
    if (e.key !== "ArrowDown") return;
    e.preventDefault();
    e.stopPropagation();
    setOpen(true);
    menu.querySelector("a")?.focus();
  });
  box.addEventListener("focusout", (e) => { if (!box.contains(e.relatedTarget)) setOpen(false); });
  if (mouse) {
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

/* ───────── pricing: Word / Excel / PowerPoint, with the prices the admin set ───────── */
// The HTML holds the default plans; the API's public list replaces them when it answers.
// A chat question is 2 units (backend/src/me/quota.ts COST); translation and spell-check have their own
// characters a day (backend/src/billing/products.ts DAILY_CHARS).

const API = /(^|\.)qalamly\.uz$/.test(location.hostname) ? "https://api.qalamly.uz" : "";
let plans = null;
let prApp = "word";
const som = (n) => new Intl.NumberFormat("ru-RU").format(n).replace(/\s/g, "\u00a0");
// What a tier buys differs by app (rows' [data-pr-for]); [data-pr-q="basic:2"] is that tier's units ÷ 2:
// a chat question is 2 units, a ready document 4 (plan 1 + text 3), a formula or a translation 1, a
// 12-slide presentation 5 (backend/src/me/quota.ts slidesCost).
function showApp() {
  document.querySelectorAll("[data-pr-for]").forEach((el) => { el.hidden = el.dataset.prFor !== prApp; });
}
function renderPrices() {
  showApp();
  const p = plans?.products.find((x) => x.id === prApp);
  if (!p) return;
  const units = { free: p.freeWeekly, ...Object.fromEntries(p.tiers.map((t) => [t.id, t.monthlyUnits])) };
  document.querySelectorAll("[data-pr-q]").forEach((el) => {
    const [tier, per] = el.dataset.prQ.split(":");
    if (units[tier] != null) el.textContent = som(Math.floor(units[tier] / Number(per)));
  });
  document.querySelectorAll("[data-pr-free]").forEach((el) => { el.textContent = som(p.freeWeekly); });
  if (plans.dailyChars) document.querySelectorAll("[data-pr-daily]").forEach((el) => { el.textContent = som(plans.dailyChars.translate); });
  for (const t of p.tiers) {
    const set = (attr, v) => document.querySelectorAll(`[${attr}="${t.id}"]`).forEach((el) => { el.textContent = som(v); });
    set("data-pr-price", t.price);
    set("data-pr-units", t.monthlyUnits);
    for (const x of t.periods ?? []) if (x.months > 1) set(x.months === 12 ? "data-pr-y1" : "data-pr-m3", x.price);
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

document.querySelectorAll(".os-pill, .hx-os a").forEach((a) => a.classList.toggle("me", a.dataset.osLink === detectedOs));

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

syncFeature();
runTry(false);
restartMock();

// Document pages hold one article per language: a link such as support.html#manifest goes to
// the heading in the article that is shown (#manifest, #manifest-ru, #manifest-kk …).
function scrollToShownAnchor() {
  const id = location.hash.slice(1);
  if (!id || !document.querySelector(".doc")) return;
  const target = document.querySelector(`.doc [data-lang].on [id="${CSS.escape(lang === "uz" ? id : `${id}-${lang}`)}"]`);
  target?.scrollIntoView({ block: "start" });
}
scrollToShownAnchor();
addEventListener("hashchange", scrollToShownAnchor);
