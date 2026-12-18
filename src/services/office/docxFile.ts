// Putting a .docx (base64) into Word: as a new document, or into this one. Kept apart from
// document.ts so the Office 2016/2019 pane (src/legacy, IE11) can share it.

import { guardWrite } from "./writeGuard";

export class WordUnavailableError extends Error {
  constructor() {
    super("Word is not available");
    this.name = "WordUnavailableError";
  }
}

const wordReady = () => typeof Word !== "undefined" && typeof Word.run === "function";

export function ensureWord() {
  if (!wordReady()) throw new WordUnavailableError();
}

/** Open a .docx (base64) as a new Word document in its own window (WordApi 1.3). */
export async function openDocxAsNewDocument(base64: string): Promise<void> {
  ensureWord();
  await Word.run(async (context) => {
    context.application.createDocument(base64).open();
    await context.sync();
  });
}

const apiAtLeast = (v: string) =>
  typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("WordApi", v) === true;

/**
 * Put a .docx (base64) into this document: it replaces an empty document, otherwise it goes
 * at the end after a page break. Then the table of contents is brought up to date where Word
 * allows it (WordApi 1.5), so its page numbers are exact.
 */
export async function insertDocxIntoDocument(base64: string): Promise<void> {
  ensureWord();
  await guardWrite(() => Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    const empty = !body.text?.trim();
    let whole = false;
    if (empty && apiAtLeast("1.5")) {
      // An empty document takes the template whole: its styles (otherwise Word keeps its own
      // Normal and Heading styles, so the font and spacing come out wrong), margins and footer.
      try {
        context.document.insertFileFromBase64(base64, Word.InsertLocation.replace, {
          importStyles: true,
          importParagraphSpacing: true,
          importTheme: false,
          importPageColor: false,
        });
        await context.sync();
        whole = true;
      } catch {
        // Falls back to inserting the body below.
      }
    }
    if (!whole) {
      if (!empty) body.insertBreak(Word.BreakType.page, Word.InsertLocation.end);
      body.insertFileFromBase64(base64, empty ? Word.InsertLocation.replace : Word.InsertLocation.end);
      await context.sync();
    }

    if (!apiAtLeast("1.5")) return;
    try {
      const fields = body.fields;
      fields.load("items/code");
      await context.sync();
      const tocs = fields.items.filter((f) => /^\s*TOC\b/i.test(f.code ?? ""));
      for (const f of tocs) f.updateResult();
      if (tocs.length) await context.sync();
    } catch {
      // The contents stay as written; Word updates them on request (right click → Update field).
    }
  }));
}

