// The document pages (support, privacy, terms): the article is cut into sections, the pane lists them,
// and the pen in the pane sits on the section you are reading. Also: the ruler and the ring fill as you
// read, sections come in as you reach them, a click on a path copies it. Texts come from the page
// (.p-say), so the build translates them with the rest.
(() => {
  const page = document.body;
  const article = document.querySelector(".doc article.on") || document.querySelector(".doc article");
  const list = document.querySelector(".p-toc ol");
  if (!article || !list) return;
  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  page.classList.add("p-js");
  requestAnimationFrame(() => requestAnimationFrame(() => page.classList.add("marked")));

  /* ───────── sections: each h3 and what follows it ───────── */
  const sections = [];
  const heads = [...article.querySelectorAll(":scope > h3")];
  heads.forEach((h, i) => {
    const sec = document.createElement("section");
    sec.className = "p-sec";
    h.before(sec);
    for (let n = h; n && !(n !== h && n.nodeType === 1 && n.tagName === "H3"); ) {
      const next = n.nextSibling;
      sec.append(n);
      n = next;
    }
    // "1. Biz kimmiz" → a number chip and the words; headings without a number are counted.
    const first = h.firstChild;
    const m = first?.nodeType === 3 ? /^\s*(\d+)\.\s*/.exec(first.data) : null;
    const num = m ? +m[1] : i + 1;
    if (m) first.data = first.data.slice(m[0].length);
    const title = h.textContent.trim();
    const chip = document.createElement("span");
    chip.className = "p-n";
    chip.setAttribute("aria-hidden", "true");
    chip.textContent = String(num).padStart(2, "0");
    h.prepend(chip);
    if (!h.id) h.id = `s${num}`;
    sec.querySelectorAll("ol").forEach((ol) => [...ol.children].forEach((li, k) => li.style.setProperty("--k", k)));

    const li = document.createElement("li");
    const a = document.createElement("a");
    a.href = `#${h.id}`;
    a.innerHTML = `<i aria-hidden="true">${chip.textContent}</i>`;
    a.append(title);
    li.append(a);
    list.append(li);
    sections.push({ sec, h, a });
  });
  // Paragraphs before the first heading (the "last updated" line) join the first section.
  if (sections[0]) while (article.firstElementChild !== sections[0].sec) sections[0].sec.prepend(sections[0].sec.previousElementSibling ?? article.firstChild);

  /* ───────── the pen on the section you read ───────── */
  const mark = document.createElement("span");
  mark.className = "p-mark";
  mark.setAttribute("aria-hidden", "true");
  mark.innerHTML = '<span class="p-nib"><svg viewBox="-8 -8 216 366"><use href="#nb"/></svg><svg class="d-eyes" viewBox="-8 -8 216 366"><path d="M40 152q20-24 40 0M114 142q20-24 40 0" fill="none" stroke="#fff" stroke-width="14" stroke-linecap="round"/></svg></span>';
  list.prepend(mark);
  const toc = list.parentElement;
  const wide = matchMedia("(min-width: 1081px)");
  let current = -1;
  function show(i) {
    if (i === current) return;
    const was = current;
    current = i;
    sections.forEach((s, k) => s.a.setAttribute("aria-current", String(k === i)));
    const a = sections[i]?.a;
    if (!a) return;
    mark.style.setProperty("--y", `${a.offsetTop}px`);
    mark.style.height = `${a.offsetHeight}px`;
    mark.classList.add("on");
    if (was >= 0 && !still) { mark.classList.remove("hop"); void mark.offsetWidth; mark.classList.add("hop"); }
    // Keep the lit item in view inside the pane (a column on wide screens, a row of chips below).
    if (wide.matches) {
      const top = a.offsetTop, bottom = top + a.offsetHeight;
      if (top < toc.scrollTop + 10 || bottom > toc.scrollTop + toc.clientHeight - 10) toc.scrollTo({ top: top - toc.clientHeight / 3, behavior: still ? "auto" : "smooth" });
    } else {
      toc.scrollTo({ left: a.offsetLeft - 8, behavior: still ? "auto" : "smooth" });
    }
  }

  /* ───────── reading: ruler, ring and the section in view, one frame at a time ───────── */
  const ruler = document.querySelector(".d-rule i");
  const ring = document.querySelector(".p-file b");
  const pct = ring?.querySelector("span");
  const timeline = CSS.supports?.("animation-timeline: scroll()");
  let queued = false;
  function read() {
    queued = false;
    const max = document.documentElement.scrollHeight - innerHeight;
    const r = max > 0 ? Math.min(1, Math.max(0, scrollY / max)) : 1;
    if (ruler && !timeline) ruler.style.transform = `scaleX(${r})`;
    if (ring) { ring.style.setProperty("--read", r.toFixed(3)); pct.textContent = `${Math.round(r * 100)}%`; }
    // The section whose top has passed a line a third down the screen; the last one at the very bottom.
    const line = innerHeight / 3;
    let i = 0;
    sections.forEach((s, k) => { if (s.sec.getBoundingClientRect().top < line) i = k; });
    if (max - scrollY < 4) i = sections.length - 1;
    show(i);
  }
  const later = () => { if (!queued) { queued = true; requestAnimationFrame(read); } };
  addEventListener("scroll", later, { passive: true });
  addEventListener("resize", () => { current = -1; later(); });
  wide.addEventListener?.("change", () => { current = -1; later(); });
  read();

  /* ───────── sections and the document cards come in as you reach them ───────── */
  const comes = [...sections.map((s) => s.sec), ...document.querySelectorAll(".p-docs")];
  document.querySelectorAll(".p-docs a").forEach((a, k) => a.style.setProperty("--k", k));
  const lit = (el) => { el.classList.add("p-in"); setTimeout(() => el.classList.add("p-on"), 60); };
  if (still || !("IntersectionObserver" in window)) comes.forEach(lit);
  else {
    const io = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) { lit(e.target); io.unobserve(e.target); } }), { rootMargin: "0px 0px -10% 0px", threshold: 0.04 });
    comes.forEach((el) => (el.getBoundingClientRect().top < innerHeight ? lit(el) : io.observe(el)));
  }
  const sig = document.querySelector(".p-next .d-sig");
  if (sig) {
    if (still || !("IntersectionObserver" in window)) sig.classList.add("go");
    else {
      const so = new IntersectionObserver(([e]) => { if (e.isIntersecting) { sig.classList.add("go"); so.disconnect(); } }, { threshold: 0.6 });
      so.observe(sig);
    }
  }

  // A link to a section (#manifest, or one from the pane) shows it at once, without waiting to fade in.
  // The anchor is #manifest in every language; in /kk/ the heading's id is manifest-kk.
  function reach(first) {
    const id = location.hash.slice(1);
    if (!id) return;
    const lang = document.documentElement.lang;
    const el = article.querySelector(`[id="${CSS.escape(id)}"]`) || article.querySelector(`[id="${CSS.escape(`${id}-${lang}`)}"]`);
    const s = el && sections.find((x) => x.sec.contains(el));
    if (!s) return;
    s.sec.style.transition = "none";
    lit(s.sec);
    void s.sec.offsetWidth;
    s.sec.style.transition = "";
    // The page has changed under the browser's first jump (chips, sections): land on the heading again.
    if (first) requestAnimationFrame(() => el.scrollIntoView({ block: "start" }));
  }
  reach(true);
  addEventListener("hashchange", () => reach(false));
  sections.forEach((s) => s.a.addEventListener("click", () => lit(s.sec)));

  /* ───────── support: a tab per app (Word, Excel; PowerPoint soon) ───────── */
  // The tab sets the sheet's colour and the app the videos show; ?app=excel opens on Excel.
  const tabs = [...document.querySelectorAll(".p-apps > button")];
  if (tabs.length) {
    const sheet = tabs[0].closest(".p-sheet");
    const base = tabs[0].querySelector("span").textContent.replace(/\.docx$/i, "");
    tabs.forEach((t) => { const x = t.querySelector("[data-x]"); if (x) x.textContent = `${base}.${x.dataset.x}`; });
    const soon = tabs.find((t) => t.getAttribute("aria-disabled") === "true");
    if (soon) soon.title = soon.querySelector("em")?.textContent ?? "";
    const live = tabs.filter((t) => t !== soon);
    const pick = (app, videos) => {
      if (!live.some((t) => t.dataset.app === app)) return;
      live.forEach((t) => { const on = t.dataset.app === app; t.setAttribute("aria-selected", String(on)); t.tabIndex = on ? 0 : -1; });
      if (soon) soon.tabIndex = -1;
      sheet.dataset.app = app;
      if (videos) document.querySelectorAll(`.wg-seg button[data-app="${app}"]:not(.on)`).forEach((b) => b.click());
    };
    live.forEach((t) => t.addEventListener("click", () => {
      pick(t.dataset.app, true);
      const u = new URL(location.href);
      if (t.dataset.app === "word") u.searchParams.delete("app"); else u.searchParams.set("app", t.dataset.app);
      history.replaceState(history.state, "", u);
    }));
    tabs[0].parentElement.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
      const i = live.indexOf(document.activeElement);
      if (i < 0) return;
      const n = live[(i + (e.key === "ArrowRight" ? 1 : live.length - 1)) % live.length];
      n.focus(); n.click();
    });
    // A video switched to the other app: the tabs follow, the other videos stay as they are.
    document.querySelectorAll(".wg-seg button").forEach((b) => b.addEventListener("click", () => pick(b.dataset.app, false)));
    pick(new URLSearchParams(location.search).get("app") || "word", true);
  }

  /* ───────── a click on a path copies it ───────── */
  const say = (k) => document.querySelector(`.p-say [data-k="${k}"]`)?.textContent ?? "";
  let toast, hide;
  article.querySelectorAll("code").forEach((c) => {
    if (!/[\\/~%]/.test(c.textContent) || !navigator.clipboard) return;
    c.classList.add("p-copy");
    c.title = say("copy");
    c.addEventListener("click", async () => {
      try { await navigator.clipboard.writeText(c.textContent); } catch { return; }
      if (!toast) {
        toast = document.createElement("div");
        toast.className = "p-toast";
        toast.setAttribute("role", "status");
        toast.innerHTML = '<svg aria-hidden="true"><use href="#i-check"/></svg><span></span>';
        page.append(toast);
      }
      toast.lastChild.textContent = say("copied");
      requestAnimationFrame(() => toast.classList.add("on"));
      clearTimeout(hide);
      hide = setTimeout(() => toast.classList.remove("on"), 1800);
    });
  });
})();
