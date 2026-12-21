// The glossary card under Translate in the Office 2016/2019 pane, in Word and Excel:
// src/modules/translation/GlossaryCard.tsx, the same markup, class names and server calls.

import { firstLanguages, TERM_CHARS, type GlossaryState, type GlossaryTerm } from "../modules/translation/glossary";
import { TRANSLATION_LANGUAGES, type TranslationLanguage } from "../modules/translation/languages";
import type { Ctx } from "./kit";

let open = false;
let state: GlossaryState | null = null;
let error: string | null = null;
let busy = false;
let langs: [TranslationLanguage, TranslationLanguage] | null = null;
let words: [string, string] = ["", ""];
/** Grows at sign-out: an answer for the account before is dropped. */
let round = 0;

const chosen = (c: Ctx) => langs || firstLanguages(c.lang());
const canAdd = (c: Ctx) => !busy && !!state && chosen(c)[0] !== chosen(c)[1] && /\S/.test(words[0]) && /\S/.test(words[1]);

function field(c: Ctx, side: 0 | 1): string {
  let h = '<div class="gl-row"><select id="ql-gllang' + side + '" aria-label="' + c.esc(c.t("gl.lang")) + '">';
  for (let i = 0; i < TRANSLATION_LANGUAGES.length; i++) {
    const l = TRANSLATION_LANGUAGES[i] as TranslationLanguage;
    h += '<option value="' + l + '"' + (chosen(c)[side] === l ? " selected" : "") + ">" + c.esc(c.t("lang." + l)) + "</option>";
  }
  return h + '</select><input type="text" id="ql-glword' + side + '" maxlength="' + TERM_CHARS + '" aria-label="' + c.esc(c.t(side === 0 ? "gl.source" : "gl.target")) +
    '" placeholder="' + c.esc(c.t(side === 0 ? "gl.sourcePh" : "gl.targetPh")) + '" value="' + c.esc(words[side]) + '"></div>';
}

export function glossaryCard(c: Ctx): string {
  let h = '<section class="tr-card"><button type="button" class="gl-head" id="ql-glopen" aria-expanded="' + open + '"><span class="gl-ic">' + c.icon("BookBookmark", 18, true) + "</span>" +
    '<span class="gl-title">' + c.esc(c.t("gl.title")) + "</span>" +
    (state ? '<span class="gl-count">' + state.terms.length + " / " + state.limit + "</span>" : "") +
    '<span class="gl-caret' + (open ? " on" : "") + '">' + c.icon("CaretDown", 14, "bold") + "</span></button>";
  if (!open) return h + "</section>";
  h += '<p class="gl-sub">' + c.esc(c.t("gl.sub")) + "</p>";
  if (!c.signedIn()) return h + '<p class="tr-hint">' + c.esc(c.t("gl.signIn")) + "</p></section>";
  h += '<div class="tr-card">' + field(c, 0) + field(c, 1) +
    '<button type="button" class="tr-chip gl-add" id="ql-gladd"' + (canAdd(c) ? "" : " disabled") + ">" + c.icon("Plus", 13, "bold") + c.esc(c.t("gl.add")) + "</button></div>";
  if (chosen(c)[0] === chosen(c)[1]) h += '<p class="tr-hint">' + c.esc(c.t("gl.sameLang")) + "</p>";
  if (error) h += '<p class="tr-hint" role="alert">' + c.esc(error) + "</p>";
  if (!state && error) h += '<button type="button" class="tr-chip gl-add" id="ql-glretry">' + c.esc(c.t("gl.retry")) + "</button>";
  if (!state) h += error ? "" : '<p class="sp-hint">' + c.esc(c.t("gl.loading")) + "</p>";
  else if (!state.terms.length) h += '<p class="sp-hint">' + c.esc(c.t("gl.empty")) + "</p>";
  else {
    h += '<ul class="gl-list">';
    for (let i = 0; i < state.terms.length; i++) {
      const x = state.terms[i] as GlossaryTerm;
      h += '<li><span class="gl-pair"><small>' + x.sourceLang.toUpperCase() + "</small><b>" + c.esc(x.source) + "</b> \u2194 <small>" + x.targetLang.toUpperCase() + "</small>" + c.esc(x.target) + "</span>" +
        '<button type="button" class="gl-del"' + (busy ? " disabled" : "") + ' aria-label="' + c.esc(c.t("gl.remove") + ": " + x.source) + '" data-gldel="' + c.esc(x.id) + '">' + c.icon("Trash", 15) + "</button></li>";
    }
    h += "</ul>";
  }
  return h + '<p class="sp-hint">' + c.esc(c.t("gl.note")) + "</p></section>";
}

function call(c: Ctx, method: string, path: string, body: unknown, done?: () => void) {
  const mine = round;
  busy = true;
  error = null;
  c.api<GlossaryState>(method, path, body, (err, res) => {
    if (mine !== round) return;
    busy = false;
    if (err || !res || !res.terms) error = (err && err.code && err.message) || c.t("gl.error");
    else {
      state = res;
      if (done) done();
    }
    c.rerenderKeep();
  });
}

function add(c: Ctx) {
  if (!canAdd(c)) return;
  const l = chosen(c);
  call(c, "POST", "me/glossary", { source: words[0], sourceLang: l[0], target: words[1], targetLang: l[1] }, () => {
    words = ["", ""];
    // rerenderKeep would put the typed words back.
    for (let i = 0; i < 2; i++) {
      const el = document.getElementById("ql-glword" + i) as HTMLInputElement | null;
      if (el) el.value = "";
    }
  });
  c.rerenderKeep();
}

export function bindGlossary(c: Ctx) {
  c.on("ql-glopen", "click", () => {
    open = !open;
    if (open && c.signedIn()) call(c, "GET", "me/glossary", null);
    c.rerenderKeep();
  });
  c.on("ql-glretry", "click", () => {
    call(c, "GET", "me/glossary", null);
    c.rerenderKeep();
  });
  c.on("ql-gladd", "click", () => add(c));
  c.onEach("data-gldel", (id) => {
    call(c, "DELETE", "me/glossary/" + id, null);
    c.rerenderKeep();
  });
  const bindSide = (side: 0 | 1) => {
    const sel = document.getElementById("ql-gllang" + side) as HTMLSelectElement | null;
    if (sel) sel.onchange = () => {
      const l = chosen(c);
      const v = sel.value as TranslationLanguage;
      langs = side === 0 ? [v, l[1]] : [l[0], v];
      c.rerenderKeep();
    };
    const box = document.getElementById("ql-glword" + side) as HTMLInputElement | null;
    if (!box) return;
    const changed = () => {
      words[side] = box.value;
      const btn = document.getElementById("ql-gladd") as HTMLButtonElement | null;
      if (btn) btn.disabled = !canAdd(c);
    };
    box.oninput = changed;
    box.onkeyup = (e) => {
      changed(); // IE11 misses input after a paste from the context menu
      if (e.keyCode === 13) add(c);
    };
  };
  bindSide(0);
  bindSide(1);
}

/** Signed out: the next account has its own terms. */
export function resetGlossary() {
  round++;
  open = false;
  state = null;
  error = null;
  busy = false;
  words = ["", ""];
}
