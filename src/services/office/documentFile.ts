// The open document as a .docx file (Office's File API), for features that work on the package
// itself, like mail merge.

import { guardWrite } from "./writeGuard";

const SLICE = 4 * 1024 * 1024;

/** The whole open document as .docx bytes, as last kept by Word (unsaved edits included). */
export function readDocumentFile(): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: SLICE }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        reject(res.error);
        return;
      }
      const file = res.value;
      const parts: Uint8Array[] = [];
      const close = () => file.closeAsync();
      const next = (i: number) => {
        if (i >= file.sliceCount) {
          close();
          const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
          let at = 0;
          for (const p of parts) {
            out.set(p, at);
            at += p.length;
          }
          resolve(out);
          return;
        }
        file.getSliceAsync(i, (s) => {
          if (s.status !== Office.AsyncResultStatus.Succeeded) {
            close();
            reject(s.error);
            return;
          }
          parts.push(new Uint8Array(s.value.data as ArrayLike<number>));
          next(i + 1);
        });
      };
      next(0);
    });
  });
}

/** Type text where the cursor is (replacing a selection). */
export async function typeAtCursor(text: string): Promise<void> {
  await guardWrite(() => Word.run(async (context) => {
    context.document.getSelection().insertText(text, "Replace").select("End");
    await context.sync();
  }));
}
