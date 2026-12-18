// Settings in the Office 2016/2019 pane, as the main app has them (src/modules/settings/SettingsView.tsx
// and src/components/ConnectionTiles.tsx): same markup.

import type { Ctx } from "./kit";

declare const __APP_VERSION__: string;
type Lang = "uz" | "ru" | "en";
const LANGS: Lang[] = ["uz", "en", "ru"];
/** Shown under each language name, written in that language. */
const GREETING: Record<Lang, string> = { uz: "Salom! Qalaysiz?", en: "Hello! How are you?", ru: "Привет! Как дела?" };
const NAMES: Record<Lang, string> = { uz: "Özbekça", ru: "Русский", en: "English" };

/** Word (or Excel) and the qalamly server, in Settings and in the header's status window. */
export function connectionTiles(c: Ctx): string {
  const x = c.app() === "excel";
  const srv = c.online();
  const tone = srv === "ok" ? "ok" : srv === "off" ? "warn" : "busy";
  return '<div class="st-conn"><div class="st-tile ok"><div class="st-tile-head"><span class="st-tile-ic ' + (x ? "excel" : "word") + '">' + (x ? c.icon("MicrosoftExcelLogo", 20, "fill") : c.icon("MicrosoftWordLogo", 20, "fill")) + "</span>" +
    '<span class="st-tile-text"><span class="st-tile-name">' + c.esc(c.t(x ? "set.excel" : "set.word")) + '</span><span class="st-pill ok"><i></i>' + c.esc(c.t("set.ok")) + "</span></span></div></div>" +
    '<div class="st-tile ' + tone + '"><div class="st-tile-head"><span class="st-tile-ic server">' + (srv === "ok" ? c.icon("Cloud", 20, "fill") : c.icon("CloudSlash", 20, "fill")) + "</span>" +
    '<span class="st-tile-text"><span class="st-tile-name">' + c.esc(c.t("set.server")) + '</span><span class="st-pill ' + tone + '"><i></i>' + c.esc(c.t(srv === "ok" ? "set.ok" : srv === "off" ? "set.unreachable" : "set.checking")) + "</span></span></div>" +
    (srv === "ok" ? "" : '<p class="st-tile-note">' + c.esc(c.t("conn.body")) + '</p><button type="button" class="tr-chip st-recheck" data-recheck="1"' + (srv === "off" ? "" : " disabled") + ">" + c.icon("ArrowClockwise", 13, "bold") + c.esc(c.t("set.recheck")) + "</button>") +
    "</div></div>";
}

export function settingsView(c: Ctx): string {
  let h = '<div class="tr"><section class="tr-head"><div class="tr-wash" aria-hidden="true"></div><div class="tr-paper" aria-hidden="true"></div><span class="st-gear" aria-hidden="true">' + c.icon("GearSix", 30, true) + "</span>" +
    '<span class="tr-greet">' + c.icon("GearSix", 15, true) + c.esc(c.t("set.eyebrow")) + '</span><h2 class="tr-title st-title">' + c.esc(c.t("set.title")) + " <em>" + c.esc(c.t("set.titleEm")) + "</em> " + c.esc(c.t("set.titleEnd")) + "</h2>" +
    '<p class="tr-sub">' + c.esc(c.t("set.sub")) + "</p></section>";

  h += '<section class="st-section"><h3 class="fm-card-title">' + c.icon("Globe", 15, "bold") + c.esc(c.t("set.language")) + '</h3><div class="st-langs" role="radiogroup" aria-label="' + c.esc(c.t("set.language")) + '">';
  for (let i = 0; i < LANGS.length; i++) {
    const l = LANGS[i] as Lang;
    const on = l === c.lang();
    h += '<button type="button" role="radio" aria-checked="' + on + '" class="st-lang' + (on ? " on" : "") + '" data-lang="' + l + '" lang="' + l + '"><span class="tr-code c-' + l + '">' + l.toUpperCase() + "</span>" +
      '<span class="st-lang-text"><b>' + c.esc(NAMES[l]) + "</b><span>" + c.esc(GREETING[l]) + '</span></span><span class="st-radio">' + (on ? c.icon("Check", 12, "bold") : "") + "</span></button>";
  }
  h += "</div></section>";

  h += '<section class="st-section"><h3 class="fm-card-title">' + c.icon("ShieldCheck", 15, "bold") + c.esc(c.t("set.connection")) + "</h3>" + connectionTiles(c) + "</section>";

  const li = (ic: string, key: string) => "<li><span>" + ic + "</span>" + c.esc(c.t(key)) + "</li>";
  h += '<section class="st-section"><h3 class="fm-card-title">' + c.icon("LockSimple", 15, "bold") + c.esc(c.t("set.privacy")) + '</h3><ul class="st-privacy">' +
    li(c.icon("Key", 16, true), "set.p.keys") + li(c.icon("PaperPlaneTilt", 16, true), "set.p.send") + li(c.icon("FloppyDiskBack", 16, true), "set.p.store") + li(c.icon("Eye", 16, true), "set.p.confirm") + "</ul></section>";
  // The main app turns the nib light with a CSS filter, which IE11 lacks: a light drawing here.
  return h + '<section class="st-about"><div class="st-about-mark"><span class="wordmark" style="font-size:24px" role="img" aria-label="qalamly">' + c.nib(30, true) +
    '<span class="wm-qalam" aria-hidden="true">qalam</span><span class="wm-ly" aria-hidden="true">ly</span></span></div>' +
    '<span class="st-about-sub">' + c.esc(c.t("set.addin")) + '</span><span class="st-about-ver">' + c.esc(c.t("set.version")) + " " + c.esc(__APP_VERSION__) + "</span></section></div>";
}

export function bindSettings(c: Ctx) {
  c.onEach("data-lang", (l) => c.setLang(l as Lang));
}

export const SETTINGS_CSS = ".st-about .st-about-mark svg{filter:none}";
