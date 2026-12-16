// qalamly landing — the Excel stage (#excel). Plays the demo: each step shows a request in the
// chat, the answer, then the change in the sheet (1 totals and styling, 2 a chart, 3 the top three
// in green). Classes s1…s3 on #xd are cumulative; data-step is the step on show. The step buttons
// jump; the demo runs only while it is on screen. The tool cards light up under the pointer.

(() => {
  const xd = document.getElementById("xd");
  if (!xd) return;
  const still = matchMedia("(prefers-reduced-motion: reduce)").matches;
  const turns = [...xd.querySelectorAll(".xd-turn")];
  const btns = [...xd.querySelectorAll(".xd-steps [data-go]")];
  const STEP = 5200;   // one step on screen
  const ANSWER = 1500; // typing dots, then the answer and the change
  let timers = [];
  let step = 0;
  let visible = false;
  const later = (fn, ms) => timers.push(setTimeout(fn, ms));
  const stop = () => { timers.forEach(clearTimeout); timers = []; };

  function set(k, animate) {
    stop();
    step = k;
    xd.dataset.step = String(k);
    for (let i = 1; i <= 3; i++) xd.classList.toggle(`s${i}`, i < k || (!animate && i <= k));
    turns.forEach((t) => t.classList.remove("on", "ans"));
    btns.forEach((b) => b.classList.toggle("on", Number(b.dataset.go) === k));
    btns.forEach((b) => b.classList.remove("run"));
    const turn = turns[k - 1];
    if (!turn) return;
    turn.classList.add("on");
    if (!animate) { turn.classList.add("ans"); return; }
    const btn = btns[k - 1];
    btn.style.setProperty("--dur", `${STEP}ms`);
    void btn.offsetWidth;
    btn.classList.add("run");
    later(() => { turn.classList.add("ans"); xd.classList.add(`s${k}`); }, ANSWER);
    later(() => (k < 3 ? set(k + 1, true) : reset()), STEP);
  }
  // After the last step the sheet goes back to its raw state, then the demo starts again.
  function reset() {
    stop();
    xd.classList.remove("s1", "s2", "s3");
    turns.forEach((t) => t.classList.remove("on", "ans"));
    btns.forEach((b) => b.classList.remove("on", "run"));
    xd.dataset.step = "0";
    later(() => set(1, true), 1200);
  }

  btns.forEach((b) => b.addEventListener("click", () => set(Number(b.dataset.go), !still && visible)));

  if (still || !("IntersectionObserver" in window)) set(3, false);
  else {
    new IntersectionObserver(([e]) => {
      visible = e.isIntersecting;
      if (visible) { if (!timers.length) (step ? set(step, true) : later(() => set(1, true), 500)); }
      else stop();
    }, { threshold: 0.3 }).observe(xd);
  }

  // A soft light that follows the pointer over the tool cards.
  document.querySelectorAll(".xk-c").forEach((c) => c.addEventListener("pointermove", (e) => {
    const r = c.getBoundingClientRect();
    c.style.setProperty("--mx", `${e.clientX - r.left}px`);
    c.style.setProperty("--my", `${e.clientY - r.top}px`);
  }));
})();
