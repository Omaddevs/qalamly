// "Mass documents" (mail merge) in the Office 2016/2019 pane, as the main app has it
// (src/modules/merge/MergeView.tsx): the open document is the template, its {{Field}} marks are
// filled from each row of an Excel/CSV file or a pasted table, and the copies open as one new
// document. The work is the main app's own (src/modules/merge/merge.ts, table.ts; the Office File
// API in src/services/office/documentFile.ts); the files are unzipped by this pane's reader.

import { fieldsInText, key, mergePackage } from "../modules/merge/merge";
import { parseDelimited, toTable, xlsxPartWanted, xlsxRowsOf, type Table } from "../modules/merge/table";
import { readDocumentFile, typeAtCursor } from "../services/office/documentFile";
import { openDocxAsNewDocument } from "../services/office/docxFile";
import { toBase64 } from "../modules/templates/docx/zip";
import type { Ctx } from "./kit";
import { unzip, utf8 } from "./files";

/** Most copies in one merged document. */
const MAX_ROWS = 1000;

let fields: string[] | null = null;
let table: Table | null = null;
let source = "";
let pasting = false;
let pasted = "";
let busy = false;
let error = "";
let done: number | null = null;
let scanned = false;

const ex = (c: Ctx) => ({ f1: "{{" + c.t("mm.exName") + "}}", f2: "{{" + c.t("mm.exDate") + "}}" });

/** Which column fills each field (by its key), first column wins. */
function columns(): Record<string, number> {
  const m: Record<string, number> = Object.create(null) as Record<string, number>;
  if (table) for (let i = 0; i < table.columns.length; i++) if (!(key(table.columns[i] as string) in m)) m[key(table.columns[i] as string)] = i;
  return m;
}

function scan(c: Ctx) {
  if (!c.hasWordApi()) return;
  Word.run((ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    return ctx.sync().then(() => {
      const out: string[] = [];
      for (let i = 0; i < ps.items.length; i++) out.push((ps.items[i] as Word.Paragraph).text || "");
      return out;
    });
  }).then((list) => {
    fields = fieldsInText(list.join("\n"));
    c.rerender();
  }, () => {
    error = c.t("ai.err.word");
    c.rerender();
  });
}

export function mergeView(c: Ctx): string {
  if (!scanned) {
    scanned = true;
    scan(c);
  }
  const inWord = c.hasWordApi();
  const col = columns();
  const x = ex(c);
  const rows = table ? table.rows.slice(0, MAX_ROWS) : [];
  let h = '<div class="tr tc"><div class="tc-head"><button type="button" class="tc-back" id="ql-mmback">' + c.icon("ArrowLeft", 15, "bold") + c.esc(c.t("tpl.back")) + "</button>" +
    '<span class="tp-cat">' + c.icon("Files", 12, "fill") + c.esc(c.t("mm.badge")) + '</span><h2 class="tc-title">' + c.esc(c.t("mm.title")) + '</h2><p class="tc-desc">' + c.esc(c.t("mm.sub", x)) + "</p></div>";
  if (!inWord) h += '<p class="tr-hint">' + c.esc(c.t("tl.notInWord")) + "</p>";

  // 1. The template
  h += '<section class="tr-card"><div class="mm-step-head"><span class="mm-n">1</span><span class="tc-label">' + c.esc(c.t("mm.s1")) + "</span>" +
    '<button type="button" class="tr-chip" id="ql-mmscan"' + (inWord ? "" : " disabled") + ">" + c.icon("ArrowClockwise", 13, "bold") + c.esc(c.t("mm.refresh")) + "</button></div>" +
    '<div class="cm-chosen">' + c.icon("FileText", 16, true) + "<span>" + c.esc(c.t("cmp.current")) + "</span></div>";
  if (fields && fields.length) {
    h += '<div class="mm-fields">';
    for (let i = 0; i < fields.length; i++) {
      const f = fields[i] as string;
      const has = key(f) in col;
      h += '<span class="mm-field' + (table ? (has ? " ok" : " miss") : "") + '">' + (table ? (has ? c.icon("CheckCircle", 12, "fill") : c.icon("WarningCircle", 12, "fill")) : "") + c.esc("{{" + f + "}}") + "</span>";
    }
    h += "</div>";
  } else if (fields) h += '<p class="tc-hint">' + c.esc(c.t("mm.noFields", x)) + "</p>";
  h += "</section>";

  // 2. The list
  h += '<section class="tr-card"><div class="mm-step-head"><span class="mm-n">2</span><span class="tc-label">' + c.esc(c.t("mm.s2")) + "</span></div>";
  if (table) {
    h += '<div class="cm-chosen">' + c.icon("Table", 16, true) + '<span title="' + c.esc(source) + '">' + c.esc(source) + '</span><i class="mm-count">' + c.esc(c.t("mm.rows", { count: table.rows.length })) + "</i>" +
      '<button type="button" class="cm-x" id="ql-mmclear" aria-label="' + c.esc(c.t("scan.remove")) + '">' + c.icon("X", 12, "bold") + "</button></div>" +
      '<div class="mm-preview"><table><thead><tr>';
    for (let i = 0; i < table.columns.length; i++) h += "<th>" + c.esc(table.columns[i] as string) + "</th>";
    h += "</tr></thead><tbody>";
    for (let k = 0; k < Math.min(3, table.rows.length); k++) {
      const r = table.rows[k] as string[];
      h += "<tr>";
      for (let i = 0; i < r.length; i++) h += "<td>" + c.esc(r[i] as string) + "</td>";
      h += "</tr>";
    }
    h += '</tbody></table></div><p class="tc-hint">' + c.esc(c.t("mm.insertHint")) + '</p><div class="mm-cols">';
    for (let i = 0; i < table.columns.length; i++) {
      h += '<button type="button" class="tr-chip" data-mmcol="' + i + '"' + (inWord ? "" : " disabled") + ">" + c.icon("Plus", 12, "bold") + c.esc(table.columns[i] as string) + "</button>";
    }
    h += "</div>";
  } else if (pasting) {
    h += '<textarea class="tc-input mm-paste" id="ql-mmpaste" rows="6" placeholder="' + c.esc(c.t("mm.pastePh")) + '">' + c.esc(pasted) + "</textarea>" +
      '<div class="tc-row"><button type="button" class="btn primary sm" id="ql-mmuse"' + (/\S/.test(pasted) ? "" : " disabled") + ">" + c.esc(c.t("mm.usePaste")) + "</button>" +
      '<button type="button" class="tr-chip" id="ql-mmcancel">' + c.esc(c.t("mm.cancel")) + "</button></div>";
  } else {
    h += '<div class="mm-sources"><button type="button" class="cm-pick" id="ql-mmpick">' + c.icon("Paperclip", 16, "bold") + c.esc(c.t("mm.pick")) + "</button>" +
      '<button type="button" class="cm-pick" id="ql-mmpastebtn">' + c.icon("ClipboardText", 16, "bold") + c.esc(c.t("mm.paste")) + "</button></div>";
  }
  h += '<input type="file" id="ql-mmfile" accept=".xlsx,.csv,.txt,.tsv" style="display:none"></section>';

  // 3. Make
  h += '<section class="tr-card">';
  const missing: string[] = [];
  if (fields) for (let i = 0; i < fields.length; i++) if (!(key(fields[i] as string) in col)) missing.push("{{" + fields[i] + "}}");
  if (table && fields && fields.length && missing.length) h += '<div class="tl-notice warn" role="status">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(c.t("mm.missing", { fields: missing.join(", ") })) + "</span></div>";
  if (table && table.rows.length > MAX_ROWS) h += '<p class="tr-hint">' + c.esc(c.t("mm.tooMany", { max: MAX_ROWS })) + "</p>";
  if (error) h += '<div class="tl-notice error" role="alert">' + c.icon("WarningCircle", 16, "fill") + "<span>" + c.esc(error) + "</span></div>";
  h += '<button type="button" class="tr-go" id="ql-mmmake"' + (!inWord || !table || !fields || !fields.length || busy ? " disabled" : "") + ">" +
    (busy ? c.icon("CircleNotch", 18, "bold").replace('class="ql-ic"', 'class="ql-ic au-spin"') : c.icon("FilePlus", 18, "fill")) + c.esc(c.t("mm.make", { count: rows.length })) + "</button>";
  if (done !== null) h += '<div class="tl-notice ok" role="status">' + c.icon("CheckCircle", 16, "fill") + "<span>" + c.esc(c.t("mm.done", { count: done })) + "</span></div>";
  return h + '<p class="sp-hint">' + c.esc(c.t("mm.note")) + "</p></section></div>";
}

export function bindMerge(c: Ctx, back: () => void) {
  c.on("ql-mmback", "click", back);
  c.on("ql-mmscan", "click", () => scan(c));
  c.on("ql-mmclear", "click", () => {
    table = null;
    done = null;
    c.rerender();
  });
  const input = document.getElementById("ql-mmfile") as HTMLInputElement | null;
  c.on("ql-mmpick", "click", () => {
    if (input) input.click();
  });
  if (input) input.onchange = () => {
    const file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    error = "";
    done = null;
    const isX = /\.xlsx$/i.test(file.name);
    const reader = new FileReader();
    const fail = () => {
      error = c.t("mm.err.table", { name: file.name });
      c.rerender();
    };
    reader.onerror = fail;
    reader.onload = () => {
      try {
        let tab: Table;
        if (isX) {
          const raw = unzip(new Uint8Array(reader.result as ArrayBuffer), xlsxPartWanted);
          const parts: Record<string, string> = {};
          for (const k in raw) parts[k] = utf8(raw[k] as Uint8Array);
          tab = toTable(xlsxRowsOf(parts));
        } else tab = parseDelimited(String(reader.result || ""));
        if (!tab.rows.length) return fail();
        table = tab;
        source = file.name;
        c.rerender();
      } catch (e) {
        fail();
      }
    };
    if (isX) reader.readAsArrayBuffer(file);
    else reader.readAsText(file);
  };
  c.on("ql-mmpastebtn", "click", () => {
    pasting = true;
    c.rerender();
  });
  c.on("ql-mmcancel", "click", () => {
    pasting = false;
    c.rerender();
  });
  const box = document.getElementById("ql-mmpaste") as HTMLTextAreaElement | null;
  if (box) box.oninput = () => {
    pasted = box.value;
    const use = document.getElementById("ql-mmuse") as HTMLButtonElement | null;
    if (use) use.disabled = !/\S/.test(pasted);
  };
  c.on("ql-mmuse", "click", () => {
    const tab = parseDelimited(pasted);
    if (!tab.rows.length) {
      error = c.t("mm.err.paste");
      return c.rerender();
    }
    error = "";
    table = tab;
    source = c.t("mm.pasted");
    pasting = false;
    c.rerender();
  });
  c.onEach("data-mmcol", (i) => {
    const name = table && table.columns[Number(i)];
    if (!name) return;
    typeAtCursor("{{" + name + "}}").then(() => scan(c), () => {
      error = c.t("ai.err.word");
      c.rerender();
    });
  });
  c.on("ql-mmmake", "click", () => {
    const tab = table;
    const fl = fields;
    if (!tab || !fl || !fl.length) return;
    busy = true;
    error = "";
    done = null;
    c.rerender();
    const col = columns();
    const rows = tab.rows.slice(0, MAX_ROWS);
    readDocumentFile().then((template) => {
      const raw = unzip(template, () => true);
      const parts: Array<[string, Uint8Array]> = [];
      for (const k in raw) parts.push([k, raw[k] as Uint8Array]);
      const values = rows.map((r) => (f: string) => {
        const i = col[key(f)];
        return i === undefined ? undefined : r[i] ?? "";
      });
      return openDocxAsNewDocument(toBase64(mergePackage(parts, values)));
    }).then(() => {
      busy = false;
      done = rows.length;
      c.rerender();
    }, () => {
      busy = false;
      error = c.t("mm.err.make");
      c.rerender();
    });
  });
}

export function resetMerge() {
  scanned = false;
  fields = null;
  table = null;
  done = null;
  error = "";
  pasting = false;
}
