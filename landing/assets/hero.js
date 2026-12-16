// qalamly landing — the hero showcase. Loaded after site.js (uses its convertScript).
// Every 7 s the hero turns into the next app (Word → Excel → PowerPoint): the app name in the
// headline flips letter by letter, the window plays a short scene of qalamly at work, chips fly in
// and the hero's colour follows. Hovering the window pauses it; the dock jumps to an app.
// The window leans back and straightens as it scrolls into view, and follows the pointer a little.

(() => {
  const hero = document.getElementById("hx");
  if (!hero) return;

  const APPS = ["word", "excel", "ppt"];
  const DUR = 7200;
  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  const $ = (s, root = hero) => root.querySelector(s);
  const $$ = (s, root = hero) => [...root.querySelectorAll(s)];
  const clamp = (v, a = 0, b = 1) => Math.min(b, Math.max(a, v));
  const ease = (t) => 1 - Math.pow(1 - t, 3);

  /* ───────── the rotating app name ───────── */
  const rot = $(".hx-rot");
  const words = $$(".hx-word", rot);
  const scrib = $(".hx-scrib", rot);
  for (const w of words) {
    const b = w.querySelector("b");
    const text = b.textContent;
    b.textContent = "";
    [...text].forEach((c, i) => {
      const s = document.createElement("span");
      s.className = "ch";
      s.style.setProperty("--i", i);
      s.textContent = c;
      b.append(s);
    });
  }
  const wordOf = (app) => words.find((w) => w.dataset.app === app);
  // Word widths are measured once (and again when fonts load or the window resizes), so a
  // switch never has to stop and measure the page.
  const widths = {};
  const measure = () => { for (const w of words) widths[w.dataset.app] = w.offsetWidth; fitWidth(); };
  const fitWidth = () => { if (widths[cur]) rot.style.setProperty("--w", `${widths[cur]}px`); };

  /* ───────── scene parts driven from here ───────── */
  const cyr = $("#hx-cyr");
  const cyrH = $("#hx-cyr-h");
  const SRC = cyr.textContent;
  const SRC_H = cyrH.textContent;
  const toLat = (t) => (typeof convertScript === "function" ? convertScript(t, "cyr", "old") : t);
  const LAT = toLat(SRC);
  const LAT_H = toLat(SRC_H);
  const GLYPHS = "абвгдежзийклмнопрстуфхўқғҳabdefghijklmnopqrstuvxyzʻ";

  const fx = $("#hx-fx");
  const res = $("#hx-res");
  const FORMULA = '=SUMIF(A2:A9;"Toshkent";C2:C9)';
  const TOTAL = 573.9;

  $$('.hx-scene[data-app="excel"] .hx-grid-t .c').forEach((c, i) => c.style.setProperty("--d", 120 + i * 22));

  // A string halfway between `from` and `to`: done letters, a band of noise, then the rest of `from`.
  function scramble(from, to, k, seed) {
    if (k <= 0) return from;
    if (k >= 1) return to;
    const n = Math.round(to.length * k);
    const band = 7;
    let mid = "";
    for (let i = 0; i < band && n + i < to.length; i++) {
      const ch = to[n + i];
      mid += /\s/.test(ch) ? ch : GLYPHS[(seed * 31 + (n + i) * 17) % GLYPHS.length];
    }
    const restAt = Math.round(from.length * ((n + mid.length) / to.length));
    return to.slice(0, n) + mid + from.slice(restAt);
  }

  const last = {};
  const put = (el, key, text) => { if (last[key] !== text) { el.textContent = text; last[key] = text; } };

  // Draw the parts of the current scene that depend on time (ms into the scene).
  function render(t) {
    if (cur === "word") {
      const k = clamp((t - 2700) / 1100);
      const seed = Math.floor(t / 45);
      put(cyr, "cyr", scramble(SRC, LAT, k, seed));
      put(cyrH, "cyrH", scramble(SRC_H, LAT_H, k, seed));
      cyr.classList.toggle("ok", k >= 1);
    } else if (cur === "excel") {
      put(fx, "fx", FORMULA.slice(0, Math.round(FORMULA.length * clamp((t - 1900) / 1100))));
      put(res, "res", (TOTAL * ease(clamp((t - 3100) / 900))).toFixed(1).replace(".", ","));
    }
  }

  /* ───────── switching apps ───────── */
  const dockBtns = $$(".hx-dock [role=tab]");
  const bars = dockBtns.map((b) => b.querySelector(".bar"));
  const outTimers = [];
  let cur = "word";
  let elapsed = 0;

  // Restarting CSS animations: take the classes off now, put them back two frames later.
  // (No forced layout: the browser simply sees "off" in one frame and "on" in the next.)
  let restartId = 0;
  const later = (fn) => { const id = ++restartId; requestAnimationFrame(() => requestAnimationFrame(() => { if (id === restartId) fn(); })); };

  function show(app) {
    const prev = cur;
    cur = app;
    elapsed = 0;
    hero.dataset.app = app;
    outTimers.splice(0).forEach(clearTimeout);

    // the outgoing scene drifts away before it resets
    if (prev !== app) {
      $$(`.hx-scene[data-app="${prev}"]`).forEach((el) => {
        el.classList.add("out");
        outTimers.push(setTimeout(() => el.classList.remove("run", "out"), 800));
      });
      $$(`.hx-chat[data-app="${prev}"], .hx-chip[data-app="${prev}"]`).forEach((el) => el.classList.remove("run"));
      const old = wordOf(prev);
      old.classList.remove("on");
      old.classList.add("leave");
      outTimers.push(setTimeout(() => old.classList.remove("leave"), 700));
    }
    const incoming = $$(`.hx-scene[data-app="${app}"], .hx-chat[data-app="${app}"], .hx-chip[data-app="${app}"]`);
    incoming.forEach((el) => el.classList.remove("run", "out"));
    const sheen = $(".hx-sheen");
    sheen.classList.remove("go");
    scrib.classList.remove("draw");
    const w = wordOf(app);
    w.classList.remove("leave");
    fitWidth();
    later(() => {
      incoming.forEach((el) => el.classList.add("run"));
      w.classList.add("on");
      scrib.classList.add("draw");
      if (prev !== app) sheen.classList.add("go");
    });

    for (const k in last) delete last[k];
    dockBtns.forEach((b) => {
      const on = b.dataset.app === app;
      b.setAttribute("aria-selected", String(on));
      b.tabIndex = on ? 0 : -1;
    });
    bars.forEach((bar) => { bar.style.transform = "scaleX(0)"; });
    render(still ? DUR : 0);
  }

  dockBtns.forEach((b, i) => {
    b.addEventListener("click", () => show(b.dataset.app));
    b.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
      e.preventDefault();
      const next = dockBtns[(i + (e.key === "ArrowRight" ? 1 : dockBtns.length - 1)) % dockBtns.length];
      next.focus();
      show(next.dataset.app);
    });
  });

  /* ───────── clock: pauses on hover, off screen and in a hidden tab ───────── */
  const showEl = $("#hx-show");
  const win = $(".hx-win");
  let hovered = false;
  let onScreen = true;
  win.addEventListener("pointerenter", () => { hovered = true; hero.classList.add("paused"); });
  win.addEventListener("pointerleave", () => { hovered = false; hero.classList.remove("paused"); });
  if ("IntersectionObserver" in window) {
    new IntersectionObserver(([e]) => { onScreen = e.isIntersecting; }).observe(showEl);
  }

  /* ───────── tilt: leans back until scrolled into view, follows the pointer ───────── */
  // Only the window's transform is written, and only while it is still moving: no style
  // recalculation of the hero on every frame.
  const tilt = $("#hx-tilt");
  let mx = 0, my = 0, rx = 18, ry = 0, scrollP = 0;
  const readScroll = () => {
    const top = showEl.getBoundingClientRect().top;
    scrollP = clamp((innerHeight - top) / (innerHeight * 0.7));
  };
  addEventListener("scroll", readScroll, { passive: true });
  addEventListener("resize", readScroll);
  if (matchMedia("(pointer: fine)").matches) {
    addEventListener("pointermove", (e) => {
      mx = e.clientX / innerWidth - 0.5;
      my = e.clientY / innerHeight - 0.5;
    }, { passive: true });
  }

  let prevT = performance.now();
  let lastBar = -1;
  function frame(now) {
    const dt = Math.min(100, now - prevT);
    prevT = now;
    if (!still && onScreen && !document.hidden) {
      if (!hovered) {
        elapsed += dt;
        if (elapsed >= DUR) show(APPS[(APPS.indexOf(cur) + 1) % APPS.length]);
        const p = Math.round((elapsed / DUR) * 400) / 400;
        if (p !== lastBar) {
          lastBar = p;
          const bar = bars[dockBtns.findIndex((b) => b.dataset.app === cur)];
          if (bar) bar.style.transform = `scaleX(${p})`;
        }
        render(elapsed);
      }
      const trx = 18 * (1 - ease(scrollP)) - my * 5;
      const tryy = mx * 7;
      if (Math.abs(trx - rx) > 0.01 || Math.abs(tryy - ry) > 0.01) {
        rx += (trx - rx) * 0.09;
        ry += (tryy - ry) * 0.09;
        tilt.style.transform = `rotateX(${rx.toFixed(2)}deg) rotateY(${ry.toFixed(2)}deg)`;
      }
    }
    requestAnimationFrame(frame);
  }

  // Start after the first paint, so the page shows up before any of this runs.
  requestAnimationFrame(() => {
    readScroll();
    measure();
    show("word");
    prevT = performance.now();
    requestAnimationFrame(frame);
  });
  document.fonts?.ready.then(measure);
  let resizeId;
  addEventListener("resize", () => { clearTimeout(resizeId); resizeId = setTimeout(measure, 150); });

  // site.js calls this after a language change: the texts changed, so play the scene again.
  window.qalamHero = { refresh: () => show(cur) };
})();
