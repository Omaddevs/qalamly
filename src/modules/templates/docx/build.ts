// Builds a real Word document (.docx) from a template's content, typeset the way a careful
// Word expert would: named styles (Heading 1–3, Title, TOC), the document language set for
// proofing, A4 with the margins of Uzbek office-work standards, Times New Roman 14 with a
// 1.25 cm first-line indent, sections of long documents on new pages, a cover page, a
// table of contents field, real Word lists, tables with a repeating header row and page numbers.

import { blueprintOf, TITLE_WORDS, type Blueprint, type DocLang, type Profile } from "../blueprints";
import { blocksLength, spansText, type DocBlock, type Span } from "./blocks";
import { zip } from "./zip";

/** Cover page details: the organisation, the author and the city. */
export interface TitleInfo {
  institution?: string;
  author?: string;
  city?: string;
  year: number;
}

export interface BuiltSection {
  heading: string;
  blocks: DocBlock[];
}

export interface BuildInput {
  templateId: string;
  lang: DocLang;
  /** Title of the work (the refined topic). */
  title: string;
  info: TitleInfo;
  /** Long works: sections under Heading 1. */
  sections?: BuiltSection[];
  /** Short documents: the whole body. */
  blocks?: DocBlock[];
}

// ── Measures (twentieths of a point; half-points for font sizes) ──────────────
const MM = 56.7;
const A4 = { w: 11906, h: 16838 };
const INDENT = 709; // 1.25 cm

interface Look {
  font: string;
  size: number; // half-points
  line: number; // 240 = single
  after: number;
  firstLine: number;
  jc: "both" | "left";
  margins: { top: number; right: number; bottom: number; left: number };
  pageNumbers: "all" | "fromSecond" | "none";
}

const OFFICIAL_MARGINS = { top: Math.round(20 * MM), right: Math.round(15 * MM), bottom: Math.round(20 * MM), left: Math.round(30 * MM) };

const LOOKS: Record<Profile, Look> = {
  article: { font: "Times New Roman", size: 28, line: 276, after: 0, firstLine: INDENT, jc: "both", margins: { top: 1134, right: 1134, bottom: 1134, left: 1134 }, pageNumbers: "all" },
  business: { font: "Times New Roman", size: 28, line: 276, after: 0, firstLine: INDENT, jc: "both", margins: OFFICIAL_MARGINS, pageNumbers: "fromSecond" },
  cv: { font: "Calibri", size: 22, line: 264, after: 60, firstLine: 0, jc: "left", margins: { top: 1020, right: 1020, bottom: 1020, left: 1020 }, pageNumbers: "none" },
};

const LANG_TAG: Record<DocLang, string> = { uz: "uz-Latn-UZ", ru: "ru-RU", en: "en-US" };
const textWidth = (look: Look) => A4.w - look.margins.left - look.margins.right;

// ── XML helpers ──────────────────────────────────────────────────────────────
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c] as string)
  // Characters XML 1.0 does not allow.
  // eslint-disable-next-line no-control-regex
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");

interface RunLook { b?: boolean; i?: boolean; caps?: boolean; sz?: number; color?: string }

function run(text: string, r: RunLook = {}): string {
  const pr = [
    r.b ? "<w:b/><w:bCs/>" : "",
    r.i ? "<w:i/><w:iCs/>" : "",
    r.caps ? "<w:caps/>" : "",
    r.color ? `<w:color w:val="${r.color}"/>` : "",
    r.sz ? `<w:sz w:val="${r.sz}"/><w:szCs w:val="${r.sz}"/>` : "",
  ].join("");
  // Tabs inside text become real tab characters.
  const parts = text.split("\t").map((t) => (t ? `<w:t xml:space="preserve">${esc(t)}</w:t>` : ""));
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ""}${parts.join("<w:tab/>")}</w:r>`;
}

const spanRuns = (spans: readonly Span[], base: RunLook = {}) =>
  spans.map((s) => run(s.text, { ...base, b: base.b || s.bold, i: base.i || s.italic })).join("");

const br = "<w:r><w:br/></w:r>";

function para(runs: string, pPr = ""): string {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${runs}</w:p>`;
}

const style = (id: string) => `<w:pStyle w:val="${id}"/>`;
const jc = (v: string) => `<w:jc w:val="${v}"/>`;
const noIndent = `<w:ind w:firstLine="0"/>`;

// ── Lists ────────────────────────────────────────────────────────────────────
class Numbering {
  /** w:num ids: 1 is the shared bullet list; each numbered list gets its own, so it restarts at 1. */
  private ordered: number[] = [];
  bullet = 1;
  next(): number {
    const id = this.ordered.length + 2;
    this.ordered.push(id);
    return id;
  }
  xml(look: Look): string {
    const left = look.firstLine + 360;
    const level = (fmt: string, text: string, font?: string) =>
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
      `<w:pPr><w:tabs><w:tab w:val="num" w:pos="${left}"/></w:tabs><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
      (font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : "") + "</w:lvl>";
    const bulletChar = look.font === "Calibri" ? "•" : "–";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>${level("bullet", bulletChar, look.font)}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>${level("decimal", "%1.")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
      this.ordered.map((id) =>
        `<w:num w:numId="${id}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`).join("") +
      "</w:numbering>";
  }
}

// ── Body blocks ──────────────────────────────────────────────────────────────
const HEADING_STYLE = ["Title", "Heading1", "Heading2", "Heading3"] as const;

/** Blocks in order; a caption line keeps with the table under it. */
function blocksXml(blocks: readonly DocBlock[], look: Look, num: Numbering): string {
  return blocks.map((b, i) => {
    const next = blocks[i + 1];
    const prev = blocks[i - 1];
    if (b.type === "paragraph" && b.align === "center") {
      if (next?.type === "table") return para(spanRuns(b.spans), `<w:keepNext/><w:spacing w:before="120" w:after="60"/>${noIndent}${jc("center")}`);
      // A bold centered line on its own is a document title such as "ARIZA": give it air.
      if (b.spans.every((sp) => sp.bold || !sp.text.trim())) {
        return para(spanRuns(b.spans), `<w:keepNext/><w:spacing w:before="240" w:after="240"/>${noIndent}${jc("center")}`);
      }
    }
    if (b.type === "paragraph" && b.align === "right" && !(prev?.type === "paragraph" && prev.align === "right") && i > 0) {
      // The first line of an address or signature block stands apart from the text above.
      return para(spanRuns(b.spans), `<w:keepNext/><w:spacing w:before="240"/>${noIndent}${jc("right")}`);
    }
    return blockXml(b, look, num);
  }).join("");
}

function blockXml(b: DocBlock, look: Look, num: Numbering): string {
  if (b.type === "heading") {
    // Headings carry their weight in the style: drop the AI's own bold marks.
    return para(spanRuns(b.spans.map((s) => ({ ...s, bold: undefined }))), style(HEADING_STYLE[b.level]));
  }
  if (b.type === "paragraph") {
    if (b.align) return para(spanRuns(b.spans), `${noIndent}${jc(b.align)}`);
    return para(spanRuns(b.spans));
  }
  if (b.type === "list") {
    const id = b.ordered ? num.next() : num.bullet;
    const left = look.firstLine + 360;
    return b.items.map((item) =>
      para(spanRuns(item), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr><w:ind w:left="${left}" w:hanging="360"/>`)).join("");
  }
  const cols = b.rows[0]?.length ?? 1;
  const width = textWidth(look);
  const col = Math.floor(width / cols);
  const rows = b.rows.map((r, ri) => {
    const head = ri === 0;
    const cellsXml = r.map((c) =>
      `<w:tc><w:tcPr><w:tcW w:w="${col}" w:type="dxa"/>${head ? `<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>` : ""}<w:vAlign w:val="center"/></w:tcPr>` +
      para(spanRuns(c, { b: head }), `${style("TableText")}${head ? jc("center") : ""}`) + "</w:tc>").join("");
    return `<w:tr>${head ? "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" : "<w:trPr><w:cantSplit/></w:trPr>"}${cellsXml}</w:tr>`;
  }).join("");
  return `<w:tbl><w:tblPr>${style("TableGrid").replace("pStyle", "tblStyle")}<w:tblW w:w="${width}" w:type="dxa"/><w:jc w:val="center"/>` +
    `<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>` +
    `<w:tblGrid>${`<w:gridCol w:w="${col}"/>`.repeat(cols)}</w:tblGrid>${rows}</w:tbl>` +
    para("", `${style("TableText")}<w:spacing w:after="120"/>`);
}

// ── Title page ───────────────────────────────────────────────────────────────
const BLANK = "________________________";

function titlePageXml(bp: Blueprint, input: BuildInput, sectPr: string): string {
  const { lang, info } = input;
  const single = `<w:spacing w:line="240" w:lineRule="auto" w:after="0"/>${noIndent}`;
  const top = run(info.institution?.trim() || BLANK, { b: true, caps: true });
  const middle = [run(bp.workType?.[lang] ?? "", { b: true, sz: 40 }), br, br, run(input.title, { b: true, caps: true, sz: 32 })].join("");
  const people = bp.authorLabel ? run(`${bp.authorLabel[lang]} `, { b: true }) + run(info.author?.trim() || BLANK) : "";
  const bottom = `${info.city?.trim() || TITLE_WORDS.city[lang]} – ${info.year}`;
  return [
    para(top, `${single}${jc("center")}`),
    para(middle, `${single}${jc("center")}`),
    para(people, `<w:spacing w:line="360" w:lineRule="auto" w:after="0"/><w:ind w:left="${Math.round(90 * MM)}" w:firstLine="0"/>${jc("left")}`),
    para(run(bottom, { b: true }), `${single}${jc("center")}${sectPr}`),
  ].join("");
}

// ── Table of contents ────────────────────────────────────────────────────────
/** Characters on one full page, by profile, for the page numbers shown before Word updates the field. */
const PAGE_CHARS = 1900;

function tocXml(bp: Blueprint, input: BuildInput, sections: BuiltSection[]): string {
  const entries: { text: string; level: 1 | 2; page: number }[] = [];
  // Page 1 is the title page, the contents take one or two pages.
  let page = 2 + Math.ceil(sections.reduce((n, s) => n + 1 + s.blocks.filter((b) => b.type === "heading").length, 0) / 26);
  for (const s of sections) {
    page += 1; // Heading 1 starts a page
    entries.push({ text: s.heading, level: 1, page });
    let chars = 0;
    for (const b of s.blocks) {
      if (b.type === "heading" && b.level === 2) entries.push({ text: spansText(b.spans), level: 2, page: page + Math.floor(chars / PAGE_CHARS) });
      chars += blocksLength([b]);
    }
    page += Math.max(0, Math.ceil(chars / PAGE_CHARS) - 1);
  }
  const heading = para(run(bp.tocHeading?.[input.lang] ?? "", {}), style("TOCHeading"));
  if (!entries.length) return heading;
  const fieldStart = `<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
  const lines = entries.map((e, i) =>
    para((i === 0 ? fieldStart : "") + run(e.text) + run("\t") + run(String(e.page)), style(e.level === 1 ? "TOC1" : "TOC2")));
  return heading + lines.join("") + para(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`, style("TOC1"));
}

// ── Package parts ────────────────────────────────────────────────────────────
function sectPr(look: Look, opts: { footer: boolean; titlePg?: boolean; vAlign?: string; start?: number }): string {
  const m = look.margins;
  return `<w:sectPr>${opts.footer ? `<w:footerReference w:type="default" r:id="rIdFooter"/>` : ""}` +
    `<w:pgSz w:w="${A4.w}" w:h="${A4.h}"/>` +
    `<w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}" w:header="709" w:footer="567" w:gutter="0"/>` +
    (opts.start ? `<w:pgNumType w:start="${opts.start}"/>` : "") +
    `<w:cols w:space="708"/>${opts.vAlign ? `<w:vAlign w:val="${opts.vAlign}"/>` : ""}${opts.titlePg ? "<w:titlePg/>" : ""}` +
    `<w:docGrid w:linePitch="360"/></w:sectPr>`;
}

/** With `chapters` (long documents) each section (Heading 1) starts a page, in capitals, centered. */
function stylesXml(look: Look, profile: Profile, lang: DocLang, chapters: boolean): string {
  const lt = LANG_TAG[lang];
  const f = look.font;
  const width = textWidth(look);
  const cv = profile === "cv";
  const pStyle = (id: string, name: string, pPr: string, rPr = "", extra = "") =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>${extra}<w:qFormat/>` +
    `<w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
  const headingP = (before: number, after: number, align: string, outline: number, pageBreak = false) =>
    `<w:keepNext/><w:keepLines/>${pageBreak ? "<w:pageBreakBefore/>" : ""}<w:spacing w:before="${before}" w:after="${after}"/>` +
    `<w:ind w:firstLine="${align === "center" ? 0 : look.firstLine}"/>${jc(align)}<w:outlineLvl w:val="${outline}"/>`;

  const h1 = cv
    ? pStyle("Heading1", "heading 1", `<w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="2" w:color="2F5496"/></w:pBdr><w:spacing w:before="240" w:after="80"/>${noIndent}${jc("left")}<w:outlineLvl w:val="0"/>`,
      `<w:b/><w:bCs/><w:caps/><w:color w:val="2F5496"/><w:sz w:val="24"/><w:szCs w:val="24"/>`, `<w:uiPriority w:val="9"/>`)
    : pStyle("Heading1", "heading 1", headingP(chapters ? 0 : 240, chapters ? 360 : 120, "center", 0, chapters),
      `<w:b/><w:bCs/>${chapters ? "<w:caps/>" : ""}`, `<w:uiPriority w:val="9"/>`);
  const h2 = pStyle("Heading2", "heading 2", cv
    ? `<w:keepNext/><w:spacing w:before="120" w:after="40"/>${noIndent}${jc("left")}<w:outlineLvl w:val="1"/>`
    : headingP(chapters ? 240 : 180, chapters ? 240 : 60, chapters ? "center" : "left", 1), `<w:b/><w:bCs/>`, `<w:uiPriority w:val="9"/>`);
  const h3 = pStyle("Heading3", "heading 3", cv
    ? `<w:keepNext/><w:spacing w:before="80" w:after="20"/>${noIndent}<w:outlineLvl w:val="2"/>`
    : headingP(120, 60, "left", 2), `<w:b/><w:bCs/><w:i/><w:iCs/>`, `<w:uiPriority w:val="9"/>`);
  const title = pStyle("Title", "Title", cv
    ? `<w:spacing w:after="40"/>${noIndent}${jc("center")}`
    : `<w:keepNext/><w:spacing w:before="0" w:after="240"/>${noIndent}${jc("center")}`,
    cv ? `<w:b/><w:bCs/><w:color w:val="1F2937"/><w:sz w:val="44"/><w:szCs w:val="44"/>` : `<w:b/><w:bCs/><w:caps/><w:sz w:val="${look.size + 2}"/><w:szCs w:val="${look.size + 2}"/>`);
  const tocHeading = pStyle("TOCHeading", "TOC Heading", `<w:keepNext/><w:spacing w:after="240"/>${noIndent}${jc("center")}`, `<w:b/><w:bCs/><w:caps/>`);
  const toc = (n: 1 | 2) => pStyle(`TOC${n}`, `toc ${n}`,
    `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${width}"/></w:tabs><w:spacing w:after="${n === 1 ? 60 : 0}"/>` +
    `<w:ind w:left="${n === 1 ? 0 : 425}" w:right="567" w:firstLine="0"/>${jc("left")}`, n === 1 ? "" : "", `<w:uiPriority w:val="39"/>`);
  const tableText = pStyle("TableText", "Table Text", `<w:spacing w:before="20" w:after="20" w:line="240" w:lineRule="auto"/>${noIndent}${jc("left")}`,
    cv ? "" : `<w:sz w:val="24"/><w:szCs w:val="24"/>`);
  const footer = pStyle("Footer", "footer", `<w:tabs><w:tab w:val="center" w:pos="${Math.round(width / 2)}"/><w:tab w:val="right" w:pos="${width}"/></w:tabs><w:spacing w:line="240" w:lineRule="auto"/>${noIndent}${jc("center")}`,
    `<w:sz w:val="24"/><w:szCs w:val="24"/>`);

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${f}" w:eastAsia="${f}" w:hAnsi="${f}" w:cs="${f}"/>` +
    `<w:sz w:val="${look.size}"/><w:szCs w:val="${look.size}"/><w:lang w:val="${lt}" w:eastAsia="${lt}" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="${look.after}" w:line="${look.line}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>` +
    `<w:pPr><w:widowControl/><w:spacing w:after="${look.after}" w:line="${look.line}" w:lineRule="auto"/><w:ind w:firstLine="${look.firstLine}"/>${jc(look.jc)}</w:pPr>` +
    `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/><w:sz w:val="${look.size}"/><w:szCs w:val="${look.size}"/><w:lang w:val="${lt}"/></w:rPr></w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:semiHidden/>` +
    `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="59"/>` +
    `<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/></w:pPr><w:tblPr><w:tblBorders>` +
    ["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("") +
    `</w:tblBorders><w:tblCellMar><w:top w:w="28" w:type="dxa"/><w:left w:w="85" w:type="dxa"/><w:bottom w:w="28" w:type="dxa"/><w:right w:w="85" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:semiHidden/></w:style>` +
    title + h1 + h2 + h3 + tocHeading + toc(1) + toc(2) + tableText + footer +
    `</w:styles>`;
}

const FOOTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
  `<w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>`;

function settingsXml(updateFields: boolean, lang: DocLang): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:defaultTabStop w:val="${INDENT}"/><w:characterSpacingControl w:val="doNotCompress"/>` +
    (updateFields ? `<w:updateFields w:val="true"/>` : "") +
    `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>` +
    `<w:themeFontLang w:val="${LANG_TAG[lang]}"/>` +
    `</w:settings>`;
}

function coreXml(title: string, author: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${esc(title)}</dc:title><dc:creator>${esc(author)}</dc:creator></cp:coreProperties>`;
}

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
  `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
  `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
  `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
  `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` +
  `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>` +
  `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
  `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;

const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
  `<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>` +
  `<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>` +
  `<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>`;

/** The document body XML (exported for tests). */
export function documentXml(input: BuildInput, num = new Numbering()): string {
  const bp = blueprintOf(input.templateId);
  const look = LOOKS[bp.profile];
  const footer = look.pageNumbers !== "none";
  const parts: string[] = [];

  if (bp.titlePage) parts.push(titlePageXml(bp, input, sectPr(look, { footer, titlePg: true, vAlign: "both" })));
  if (input.sections) {
    if (bp.tocHeading) parts.push(tocXml(bp, input, input.sections));
    for (const s of input.sections) {
      parts.push(para(run(s.heading), style("Heading1")));
      parts.push(blocksXml(s.blocks, look, num));
    }
  }
  if (input.blocks) parts.push(blocksXml(input.blocks, look, num));

  const last = sectPr(look, { footer, titlePg: !bp.titlePage && look.pageNumbers === "fromSecond" });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<w:body>${parts.join("")}${last}</w:body></w:document>`;
}

export function buildDocx(input: BuildInput): Uint8Array {
  const bp = blueprintOf(input.templateId);
  const look = LOOKS[bp.profile];
  const num = new Numbering();
  const doc = documentXml(input, num);
  return zip([
    { name: "[Content_Types].xml", data: CONTENT_TYPES },
    { name: "_rels/.rels", data: ROOT_RELS },
    { name: "docProps/core.xml", data: coreXml(input.title, input.info.author?.trim() || "qalamly") },
    { name: "word/document.xml", data: doc },
    { name: "word/_rels/document.xml.rels", data: DOC_RELS },
    { name: "word/styles.xml", data: stylesXml(look, bp.profile, input.lang, bp.long) },
    { name: "word/settings.xml", data: settingsXml(!!(input.sections && bp.tocHeading), input.lang) },
    { name: "word/numbering.xml", data: num.xml(look) },
    { name: "word/footer1.xml", data: FOOTER },
  ]);
}

/** File name for a downloaded document. */
export function docxFileName(title: string): string {
  const base = title.replace(/[\\/:*?"<>|\n\r\t]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80);
  return `${base || "qalamly"}.docx`;
}
