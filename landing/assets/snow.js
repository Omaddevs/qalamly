// New Year on the landing: snow falling in depth (dots far away, crystals close, a few out-of-focus flakes
// right at the "lens"), snow lying on the first sheet, the pane and the install button, ornaments hanging
// under the first sheet's tabs that swing when the cursor touches them, and a hat on qalamly's pen.
// On the other pages (support, privacy, terms, install, 404) the same snow, about half as much, and the
// snow lies on their sheet and pane; the ornaments only hang on the landing page.
// Only from 15 December to 14 January (?snow=1 shows it any day, ?snow=0 never). Its styles (snow.css) are
// loaded only then. The header button turns the falling snow off; that is remembered. Canvas, transform
// and opacity only; fewer flakes if frames get slow, nothing runs while the tab is hidden.

(() => {
  const q = new URLSearchParams(location.search).get("snow");
  const now = new Date();
  const season = (now.getMonth() === 11 && now.getDate() >= 15) || (now.getMonth() === 0 && now.getDate() <= 14);
  if (q === "0" || (!season && q !== "1")) return;

  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  const root = document.documentElement;
  const me = document.currentScript;
  const css = document.createElement("link");
  css.rel = "stylesheet";
  css.href = me.src.replace(/snow\.js(\?.*)?$/, "snow.css?v=2");
  document.head.appendChild(css);
  root.classList.add("ny");

  const SAY = {
    uz: ["Qorni oʻchirish", "Qorni yoqish"],
    kaa: ["Qardı óshiriw", "Qardı jaǵıw"],
    kk: ["Қарды өшіру", "Қарды қосу"],
    ky: ["Карды өчүрүү", "Карды күйгүзүү"],
    tg: ["Барфро хомӯш кардан", "Барфро фаъол кардан"],
    ru: ["Выключить снег", "Включить снег"],
    en: ["Turn snow off", "Turn snow on"],
  };
  const say = SAY[root.lang] || SAY.uz;
  const KEY = "qalamly-snow";
  const NS = "http://www.w3.org/2000/svg";
  const rnd = (a, b) => a + Math.random() * (b - a);
  const svg = (html, cls) => {
    const s = document.createElementNS(NS, "svg");
    s.setAttribute("aria-hidden", "true");
    if (cls) s.setAttribute("class", cls);
    s.innerHTML = html;
    return s;
  };

  /* ───────── wind: two slow waves and an occasional gust ───────── */
  let gust = 0, gustTo = 0, nextGust = 6;
  function windAt(t, dt) {
    if (t > nextGust) { gustTo = rnd(-1, 1) > 0 ? rnd(35, 75) : rnd(-60, -25); nextGust = t + rnd(9, 17); }
    gust += (gustTo - gust) * Math.min(1, dt * 0.9);
    gustTo *= Math.exp(-dt * 0.45);
    return 14 * Math.sin(t * 0.11) + 8 * Math.sin(t * 0.37 + 1.3) + gust;
  }

  /* ───────── snow lying on things ───────── */
  const caps = [];
  function capPath(w, h) {
    // A soft bumpy ridge along the top, rounded ends that hang a little over the edges.
    const pts = [];
    for (let x = 6; x < w - 6; x += rnd(16, 34)) pts.push([x, h - rnd(h * 0.45, h * 0.95)]);
    pts.push([w - 6, h - rnd(h * 0.35, h * 0.6)]);
    let d = `M0 ${h + 3} C0 ${h - 4} 2 ${pts[0][1] + 4} 6 ${pts[0][1]}`;
    for (let i = 1; i < pts.length; i++) {
      const [x0, y0] = pts[i - 1], [x1, y1] = pts[i], mx = (x0 + x1) / 2;
      d += ` Q${x0 + (x1 - x0) * 0.25} ${Math.min(y0, y1) - rnd(1, 4)} ${mx} ${(y0 + y1) / 2} T${x1} ${y1}`;
    }
    d += ` C${w - 2} ${pts[pts.length - 1][1] + 4} ${w} ${h - 4} ${w} ${h + 3}`;
    // the underside follows the edge, with a few bumps where it hangs over
    for (let x = w - 10; x > 10; x -= rnd(26, 60)) d += ` Q${x + 8} ${h + rnd(2, 6)} ${x} ${h + rnd(1, 3)}`;
    return d + " Z";
  }
  // outside: the element clips what sticks out of it, so the snow goes into its parent, at its place.
  function addCap(el, { h = 18, icicles = 0, glints = 3, outside = false } = {}) {
    if (!el) return;
    const box = document.createElement("span");
    box.className = "ny-cap";
    box.style.setProperty("--h", `${h}px`);
    const host = outside ? el.parentElement : el;
    if (getComputedStyle(host).position === "static") host.style.position = "relative";
    host.appendChild(box);
    caps.push({ el, box, h, icicles, glints, outside, w: 0 });
    if (window.ResizeObserver) new ResizeObserver(() => drawCaps()).observe(el);
  }
  function drawCaps() {
    for (const c of caps) {
      if (c.outside) Object.assign(c.box.style, { left: `${c.el.offsetLeft - 5}px`, right: "auto", top: `${c.el.offsetTop - c.h + 5}px` });
      const w = Math.round(c.el.offsetWidth + 10);
      if (!w || Math.abs(w - c.w) < 2) continue;
      c.w = w;
      const H = c.h + 26;
      let ice = "";
      for (let i = 0; i < c.icicles; i++) {
        const x = rnd(0.08, 0.92) * w, len = rnd(7, 22), half = rnd(2.2, 3.8);
        ice += `<path class="ny-ice" style="--n:${i}" d="M${x - half} ${c.h + 1} Q${x} ${c.h + len * 0.55} ${x + 0.3} ${c.h + len} Q${x + 0.6} ${c.h + len * 0.5} ${x + half} ${c.h + 1} Z"/>`;
      }
      let glint = "";
      for (let i = 0; i < c.glints; i++) glint += `<circle class="ny-glint" style="--n:${i}" cx="${rnd(0.1, 0.9) * w}" cy="${c.h * rnd(0.4, 0.7)}" r="1.4"/>`;
      c.box.replaceChildren(svg(
        `<defs><linearGradient id="ny-s${caps.indexOf(c)}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff"/><stop offset=".62" stop-color="#f7faff"/><stop offset="1" stop-color="#dbe5f2"/></linearGradient></defs>` +
        `${ice}<path class="ny-snow" fill="url(#ny-s${caps.indexOf(c)})" d="${capPath(w, c.h)}"/>${glint}`,
      ));
      c.box.firstChild.setAttribute("viewBox", `0 0 ${w} ${H}`);
      c.box.firstChild.setAttribute("width", w);
      c.box.firstChild.setAttribute("height", H);
    }
  }

  /* ───────── the hat on the pen ───────── */
  const HAT = `<defs><linearGradient id="ny-red" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#f0444a"/><stop offset=".55" stop-color="#d1121c"/><stop offset="1" stop-color="#8e0b12"/></linearGradient>
    <radialGradient id="ny-fur" cx=".4" cy=".3" r=".8"><stop offset="0" stop-color="#fff"/><stop offset=".7" stop-color="#f3f6fb"/><stop offset="1" stop-color="#cfd8e6"/></radialGradient></defs>
    <path d="M7 39C10 22 22 8 39 6c10-1 17 4 19 13 1 5-1 10-4 13-1-6-5-10-10-9-5 2-6 9-4 16z" fill="url(#ny-red)"/>
    <path d="M19 24c6-8 14-13 22-13" fill="none" stroke="#fff" stroke-opacity=".35" stroke-width="3" stroke-linecap="round"/>
    <circle cx="55" cy="33" r="6.5" fill="url(#ny-fur)"/>
    <rect x="2" y="35" width="47" height="12" rx="6" fill="url(#ny-fur)"/>`;
  function hat(mark) {
    const pen = mark.querySelector("svg");
    if (!pen) return;
    mark.classList.add("ny-hatted");
    mark.insertBefore(svg(HAT, "ny-hat"), pen.nextSibling).setAttribute("viewBox", "0 0 64 50");
  }

  /* ───────── ornaments under the first sheet's tabs ───────── */
  const orns = [];
  // p: which go first when there is little room (lowest first). They hang in the free space right of the
  // heading and the text, measured from their lines; where there is none (phones) none hang.
  const ORN = [
    { p: 4, len: 44, d: 40, k: "ball red" },
    { p: 0, len: 98, d: 54, k: "ball lime band" },
    { p: 1, len: 26, d: 46, k: "star" },
    { p: 2, len: 70, d: 46, k: "ball blue" },
    { p: 3, len: 132, d: 50, k: "tag" },
  ];
  const STAR = `<defs><linearGradient id="ny-gold" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#fff3c4"/><stop offset=".35" stop-color="#f2c94c"/><stop offset=".7" stop-color="#c8931a"/><stop offset="1" stop-color="#8a5d06"/></linearGradient></defs>
    <path d="M25 2l6.6 14.2 15.4 1.9-11.3 10.6 2.9 15.3L25 36.5 11.4 44l2.9-15.3L3 18.1l15.4-1.9z" fill="url(#ny-gold)" stroke="#a87412" stroke-width="1" stroke-linejoin="round"/>
    <path d="M25 2l6.6 14.2L25 25zM47 18.1L35.7 28.7 25 25zM38.6 44L25 36.5V25zM11.4 44l2.9-15.3L25 25zM3 18.1l15.4-1.9L25 25z" fill="#fff" fill-opacity=".22"/>
    <circle cx="20" cy="14" r="2.2" fill="#fff" fill-opacity=".9"/>`;
  function hang(sheet, tabs) {
    if (!sheet) return;
    const box = document.createElement("div");
    box.className = "ny-orns";
    box.setAttribute("aria-hidden", "true");
    for (const o of ORN) {
      const el = document.createElement("div");
      el.className = `ny-orn ${o.k}`;
      el.style.cssText = `--len:${o.len}px;--d:${o.d}px`;
      let body = '<i class="ny-thread"></i>';
      if (o.k === "star") body += `<b class="ny-body">${STAR.replace("<defs>", '<svg viewBox="0 0 50 47"><defs>')}</svg></b>`;
      else if (o.k === "tag") body += '<b class="ny-body"><span>2027</span></b>';
      else body += '<b class="ny-body"><i class="ny-top"></i><i class="ny-ball"></i></b>';
      el.innerHTML = body;
      box.appendChild(el);
      orns.push({ el, p: o.p, len: o.len, r: o.d / 2, x: 0, a: rnd(-0.06, 0.06), w: 0, inside: false, off: false });
    }
    sheet.appendChild(box);
    orns.box = box;
    const lines = [sheet.querySelector(".d-h1"), sheet.querySelector(".d-lead .d-p"), sheet.querySelector(".d-get")];
    const place = () => {
      const top = tabs ? tabs.offsetTop + tabs.offsetHeight : 0;
      const s = sheet.getBoundingClientRect(), y0 = s.top + top;
      // the rightmost text within the ornaments' reach
      let right = s.left;
      // the boxes of the text itself (not of the blocks around it), skipping app names not shown now
      const r = document.createRange();
      for (const el of lines) {
        if (!el) continue;
        const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        for (let n; (n = walk.nextNode()); ) {
          if (!n.data.trim() || n.parentElement.closest(".sr")) continue;
          const name = n.parentElement.closest(".d-name");
          if (name && +getComputedStyle(name).opacity < 0.5) continue;
          r.selectNodeContents(n);
          for (const b of r.getClientRects()) if (b.width > 1 && b.top < y0 + 210 && b.bottom > y0) right = Math.max(right, b.right);
        }
      }
      const room = s.right - 22 - right - 18;
      const n = Math.max(0, Math.min(ORN.length, Math.floor(room / 46)));
      const w = Math.min(room, n * 50);
      box.style.top = `${top}px`;
      box.style.width = `${Math.max(0, w)}px`;
      const shown = orns.filter((o) => o.p < n);
      for (const o of orns) { o.off = o.p >= n; o.el.hidden = o.off; }
      shown.forEach((o, i) => { o.x = (i + 0.5) / shown.length; o.el.style.left = `${o.x * 100}%`; });
      orns.any = n > 0;
      if (orns.any && orns.seen && !still) start();
    };
    place();
    let pt = 0;
    const later = () => { clearTimeout(pt); pt = setTimeout(place, 200); };
    addEventListener("resize", later);
    if (document.fonts) document.fonts.ready.then(later);
    // the heading's app name changes with the tabs
    new MutationObserver(() => setTimeout(place, 900)).observe(document.body, { attributes: true, attributeFilter: ["data-app"] });
    box.addEventListener("click", (e) => {
      const el = e.target.closest(".ny-orn");
      const o = el && orns.find((x) => x.el === el);
      if (!o) return;
      o.w += (Math.random() > 0.5 ? 1 : -1) * rnd(3.5, 5);
      const r = el.querySelector(".ny-body").getBoundingClientRect();
      burst(r.left + r.width / 2, r.top + r.height / 2);
    });
  }

  /* ───────── falling snow ───────── */
  const dpr = Math.min(devicePixelRatio || 1, 2);
  let cv, ctx, W = 0, H = 0, flakes = [], sparks = [], running = false, raf = 0, last = 0, t = 0;
  let pointer = { x: -1e4, y: -1e4, vx: 0, vy: 0, at: -10 }, lastScroll = scrollY, slow = 0, frames = 0;
  const DOT = [], CRYSTAL = [], BOKEH = [], GLINT = [];

  function sprite(px, draw) {
    const c = document.createElement("canvas");
    c.width = c.height = Math.ceil(px * dpr);
    const g = c.getContext("2d");
    g.scale(dpr, dpr);
    draw(g, px);
    return c;
  }
  function makeSprites() {
    // A dot: white with a faint blue-grey rim and shadow, so it shows on the white sheets as well.
    for (const blur of [0, 1]) DOT.push(sprite(24, (g, s) => {
      const c = s / 2;
      let r = g.createRadialGradient(c, c + 1.6, 0, c, c + 1.6, c);
      r.addColorStop(0, "rgba(70,92,125,.30)"); r.addColorStop(0.55, "rgba(70,92,125,.16)"); r.addColorStop(1, "rgba(70,92,125,0)");
      g.fillStyle = r; g.fillRect(0, 0, s, s);
      r = g.createRadialGradient(c - 1, c - 1, 0, c, c, c * (blur ? 0.9 : 0.62));
      r.addColorStop(0, "#fff"); r.addColorStop(blur ? 0.25 : 0.6, "rgba(255,255,255,.95)"); r.addColorStop(1, "rgba(245,249,255,0)");
      g.fillStyle = r; g.fillRect(0, 0, s, s);
    }));
    // Crystals: six arms with side branches, each one a little different.
    for (let v = 0; v < 8; v++) {
      const arms = [], R = 26;
      const n = 2 + (v % 3);
      for (let i = 0; i < n; i++) { const p = 0.3 + (i / n) * 0.55 + rnd(-0.04, 0.04); arms.push([p * R, (1 - p) * R * rnd(0.35, 0.62)]); }
      const tip = v % 2 ? rnd(3, 5) : 0;
      CRYSTAL.push(sprite(64, (g, s) => {
        const path = () => {
          g.beginPath();
          for (let k = 0; k < 6; k++) {
            const a = (k * Math.PI) / 3, ca = Math.cos(a), sa = Math.sin(a);
            const P = (x, y) => [s / 2 + x * ca - y * sa, s / 2 + x * sa + y * ca];
            g.moveTo(...P(0, 0)); g.lineTo(...P(R, 0));
            for (const [d, l] of arms) {
              g.moveTo(...P(d, 0)); g.lineTo(...P(d + l * 0.5, -l * 0.866));
              g.moveTo(...P(d, 0)); g.lineTo(...P(d + l * 0.5, l * 0.866));
            }
            if (tip) { g.moveTo(...P(R - tip, -tip * 0.7)); g.lineTo(...P(R, 0)); g.lineTo(...P(R - tip, tip * 0.7)); }
          }
        };
        g.lineCap = g.lineJoin = "round";
        g.save(); g.translate(0, 1.2); path(); g.strokeStyle = "rgba(60,84,120,.34)"; g.lineWidth = 4; g.stroke(); g.restore();
        path(); g.strokeStyle = "#fff"; g.lineWidth = 2.4; g.stroke();
        path(); g.strokeStyle = "rgba(196,220,250,.55)"; g.lineWidth = 0.9; g.stroke();
        g.beginPath(); g.arc(s / 2, s / 2, 3.2, 0, 7); g.fillStyle = "#fff"; g.fill();
      }));
    }
    // Out of focus, right in front of the "lens".
    BOKEH.push(sprite(96, (g, s) => {
      const c = s / 2, r = g.createRadialGradient(c, c, 0, c, c, c);
      r.addColorStop(0, "rgba(255,255,255,.42)"); r.addColorStop(0.5, "rgba(255,255,255,.26)");
      r.addColorStop(0.8, "rgba(240,246,255,.1)"); r.addColorStop(1, "rgba(240,246,255,0)");
      g.fillStyle = r; g.fillRect(0, 0, s, s);
    }));
    for (const col of ["255,214,102", "255,255,255", "198,244,50"]) GLINT.push(sprite(32, (g, s) => {
      const c = s / 2;
      const r = g.createRadialGradient(c, c, 0, c, c, c);
      r.addColorStop(0, `rgba(${col},1)`); r.addColorStop(0.25, `rgba(${col},.45)`); r.addColorStop(1, `rgba(${col},0)`);
      g.fillStyle = r; g.fillRect(0, 0, s, s);
      g.fillStyle = "#fff";
      g.beginPath(); g.moveTo(c, 1); g.quadraticCurveTo(c, c, s - 1, c); g.quadraticCurveTo(c, c, c, s - 1); g.quadraticCurveTo(c, c, 1, c); g.quadraticCurveTo(c, c, c, 1); g.fill();
    }));
  }

  function flake(z, top) {
    const f = { z, x: rnd(-20, W + 20), y: top ? rnd(-H * 0.2, -10) : rnd(-20, H), px: 0, py: 0, ph: rnd(0, 7), fr: rnd(0.4, 1.1), rot: rnd(0, 7), vr: rnd(-0.9, 0.9) };
    if (z > 0.985) Object.assign(f, { kind: 2, s: rnd(30, 56), vy: rnd(26, 40), amp: rnd(10, 20), al: rnd(0.3, 0.55) });
    else if (z > 0.86) Object.assign(f, { kind: 1, s: rnd(9, 19), vy: rnd(58, 92), amp: rnd(14, 26), al: 1, spr: CRYSTAL[(Math.random() * CRYSTAL.length) | 0] });
    else if (z > 0.45) Object.assign(f, { kind: 0, s: rnd(4.5, 8), vy: rnd(36, 56), amp: rnd(8, 16), al: rnd(0.85, 1), spr: DOT[0] });
    else Object.assign(f, { kind: 0, s: rnd(2.6, 4.6), vy: rnd(18, 32), amp: rnd(4, 9), al: rnd(0.55, 0.85), spr: DOT[1] });
    return f;
  }
  // pages to read (body.p) and their videos get about half the snow
  const light = document.body.classList.contains("p") ? 0.55 : 1;
  function wanted() {
    const small = W < 700;
    return Math.round(light * Math.min(small ? 120 : 340, Math.max(small ? 50 : 110, (W * H) / (small ? 4400 : 4800))));
  }
  function size() {
    W = innerWidth; H = innerHeight;
    cv.width = Math.round(W * dpr); cv.height = Math.round(H * dpr);
    cv.style.width = `${W}px`; cv.style.height = `${H}px`;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const n = wanted();
    while (flakes.length < n) flakes.push(flake(Math.random(), false));
    flakes.length = Math.min(flakes.length, n);
    flakes.sort((a, b) => a.z - b.z);
  }
  function burst(x, y) {
    for (let i = 0; i < 22; i++) {
      const a = rnd(0, Math.PI * 2), v = rnd(60, 230);
      sparks.push({ x, y, vx: Math.cos(a) * v, vy: Math.sin(a) * v - 60, life: 0, max: rnd(0.7, 1.3), s: rnd(8, 18), g: GLINT[i % GLINT.length] });
    }
    if (!running && cv && !still) start();
  }

  function tick(ms) {
    const dt = Math.min(0.05, (ms - last) / 1000 || 0.016);
    last = ms; t += dt;
    const wind = windAt(t, dt);
    const sy = scrollY, ds = sy - lastScroll; lastScroll = sy;
    const near = t - pointer.at < 1.2;

    // ornaments: a pendulum each, nudged by the wind and the cursor
    if (swinging()) {
      const b = orns.box.getBoundingClientRect();
      for (const o of orns) {
        if (o.off) continue;
        const L = o.len + o.r;
        if (near) {
          const cx = b.left + o.x * b.width + Math.sin(o.a) * L;
          const cy = b.top + Math.cos(o.a) * L;
          const hit = Math.hypot(pointer.x - cx, pointer.y - cy) < o.r + 8;
          if (hit && !o.inside) o.w += Math.max(-5, Math.min(5, (pointer.vx * 0.9) / L));
          o.inside = hit;
        }
        o.w += (-(1400 / L) * Math.sin(o.a) - 1.25 * o.w + wind * 0.012 * (0.6 + Math.sin(t * 1.7 + o.len) * 0.4)) * dt;
        o.a += o.w * dt;
        o.el.style.transform = `rotate(${o.a}rad)`;
      }
    }

    if (snowing) {
      ctx.clearRect(0, 0, W, H);
      for (const f of flakes) {
        if (ds) f.y -= ds * (0.08 + f.z * 0.32);
        if (near) {
          const dx = f.x - pointer.x, dy = f.y - pointer.y, d2 = dx * dx + dy * dy, R = 70 + f.z * 50;
          if (d2 < R * R && d2 > 1) {
            const d = Math.sqrt(d2), k = (1 - d / R) * (0.4 + f.z);
            f.px += (dx / d) * k * 900 * dt + pointer.vx * k * 0.05;
            f.py += (dy / d) * k * 500 * dt + pointer.vy * k * 0.03;
          }
        }
        const damp = Math.exp(-dt * 2.2);
        f.px *= damp; f.py *= damp;
        f.x += (wind * (0.35 + f.z * 0.85) + Math.sin(t * f.fr + f.ph) * f.amp + f.px) * dt;
        f.y += (f.vy * (1 + Math.max(0, gust) * 0.004) + f.py) * dt;
        f.rot += f.vr * dt;
        const m = f.s;
        if (f.y > H + m) Object.assign(f, flake(f.z, true), { z: f.z });
        else if (f.y < -m - H * 0.3) f.y = H + m * 0.5;
        if (f.x > W + m) f.x = -m; else if (f.x < -m) f.x = W + m;
        ctx.globalAlpha = f.al;
        if (f.kind === 1) {
          ctx.setTransform(dpr * Math.cos(f.rot), dpr * Math.sin(f.rot), -dpr * Math.sin(f.rot), dpr * Math.cos(f.rot), f.x * dpr, f.y * dpr);
          ctx.drawImage(f.spr, -m / 2, -m / 2, m, m);
          ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        } else ctx.drawImage(f.kind === 2 ? BOKEH[0] : f.spr, f.x - m / 2, f.y - m / 2, m, m);
      }
    } else if (sparks.length || spark) ctx.clearRect(0, 0, W, H);

    // sparks from a clicked ornament
    spark = sparks.length > 0;
    for (let i = sparks.length - 1; i >= 0; i--) {
      const p = sparks[i];
      p.life += dt;
      if (p.life > p.max) { sparks.splice(i, 1); continue; }
      p.vx *= Math.exp(-dt * 2.4); p.vy = p.vy * Math.exp(-dt * 2.4) + 260 * dt;
      p.x += p.vx * dt; p.y += p.vy * dt - ds;
      const k = 1 - p.life / p.max;
      ctx.globalAlpha = k;
      const s = p.s * (0.5 + k * 0.5) * (0.8 + Math.sin(p.life * 30) * 0.2);
      ctx.drawImage(p.g, p.x - s / 2, p.y - s / 2, s, s);
    }
    ctx.globalAlpha = 1;
    pointer.vx *= 0.8; pointer.vy *= 0.8;

    // real stutter (under ~22 fps; 30 fps in power saving is fine): drop a quarter of the flakes, not below 60
    if (snowing && ++frames > 30) {
      slow = slow * 0.9 + (dt > 0.045 ? 0.1 : 0);
      if (slow > 0.6 && flakes.length > 60 * light) { flakes = flakes.filter((_, i) => i % 4); slow = 0; }
    }
    if (snowing || spark || (swinging())) raf = requestAnimationFrame(tick);
    else running = false;
  }
  let snowing = false, spark = false;
  const swinging = () => orns.length > 0 && orns.seen && orns.any;
  function start() {
    if (running || document.hidden) return;
    running = true;
    last = performance.now();
    lastScroll = scrollY;
    raf = requestAnimationFrame(tick);
  }
  function stop() { cancelAnimationFrame(raf); running = false; }

  /* ───────── putting it on the page ───────── */
  function setup() {
    for (const mark of document.querySelectorAll(".d-nav .wordmark, .d-pane .wordmark, .p-nav .wordmark, header .wordmark")) if (!mark.classList.contains("ny-hatted")) hat(mark);
    addCap(document.querySelector(".d-first") || document.querySelector(".d-sheet"), { h: 20, glints: 5, outside: true });
    addCap(document.querySelector(".d-pane"), { h: 16, icicles: 9, glints: 3 });
    addCap(document.querySelector(".d-first .d-cta"), { h: 11, icicles: 3, glints: 1, outside: true });
    const sheet = document.querySelector(".d-first");
    if (sheet) hang(sheet, sheet.querySelector(".d-files"));
    drawCaps();
    let rt = 0;
    addEventListener("resize", () => { clearTimeout(rt); rt = setTimeout(() => { drawCaps(); if (cv) size(); }, 150); });

    if (orns.length) {
      orns.seen = true;
      new IntersectionObserver(([e]) => { orns.seen = e.isIntersecting; if (swinging() && !still) start(); }).observe(orns.box.parentElement);
    }
    if (still) return;

    cv = document.createElement("canvas");
    cv.className = "ny-snowfall";
    cv.setAttribute("aria-hidden", "true");
    ctx = cv.getContext("2d");
    document.body.appendChild(cv);
    makeSprites();
    size();

    // the header button
    const bar = document.querySelector(".d-bar, .p-bar, header > div");
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "ny-tog";
    btn.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2.5v19M3.8 7.25l16.4 9.5M3.8 16.75l16.4-9.5M9.5 3.8 12 6.3l2.5-2.5M9.5 20.2 12 17.7l2.5 2.5M3.6 10.6l3.4.9-.9-3.4M20.4 13.4l-3.4-.9.9 3.4M6.1 15.9l.9-3.4-3.4.9M17.9 8.1l-.9 3.4 3.4-.9" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>';
    const set = (on) => {
      snowing = on;
      root.classList.toggle("ny-off", !on);
      btn.setAttribute("aria-pressed", String(on));
      btn.setAttribute("aria-label", on ? say[0] : say[1]);
      btn.title = on ? say[0] : say[1];
      if (on) start(); else { ctx.clearRect(0, 0, W, H); }
    };
    btn.addEventListener("click", () => {
      const on = !snowing;
      try { localStorage.setItem(KEY, on ? "on" : "off"); } catch {}
      set(on);
    });
    const lang = bar && bar.querySelector(".lang");
    const before = lang || bar?.querySelector(".btn");
    if (bar) bar.insertBefore(btn, before || null);
    if (!before) btn.classList.add("alone");
    let saved = null;
    try { saved = localStorage.getItem(KEY); } catch {}
    set(saved !== "off");

    addEventListener("pointermove", (e) => {
      if (e.pointerType === "touch") return;
      // velocity from real time between events; `at` is in the animation's own clock (t)
      const n = performance.now() / 1000, dtp = n - (pointer.real || 0);
      if (dtp < 0.25) { pointer.vx = (e.clientX - pointer.x) / Math.max(0.008, dtp); pointer.vy = (e.clientY - pointer.y) / Math.max(0.008, dtp); }
      Object.assign(pointer, { x: e.clientX, y: e.clientY, at: t, real: n });
      if (!running && swinging()) start();
    }, { passive: true });
    document.addEventListener("visibilitychange", () => { if (document.hidden) stop(); else start(); });
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", setup);
  else setup();
})();
