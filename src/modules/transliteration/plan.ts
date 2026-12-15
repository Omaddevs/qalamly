import { convert, detectScript, type Script } from "./alifbo";

export type FromScript = Script | "auto";

export interface Replacement {
  index: number;
  text: string;
}

/**
 * Which word-sized pieces of a document need new text. Pieces are small (Word's text
 * ranges split at spaces), so replacing only them keeps bold/italic/font of every word.
 * With "auto", each piece's script is detected on its own, so mixed documents convert fully.
 */
export function planReplacements(pieces: readonly string[], from: FromScript, to: Script): Replacement[] {
  const out: Replacement[] = [];
  pieces.forEach((text, index) => {
    if (!text || !/\p{L}/u.test(text)) return;
    const source = from === "auto" ? detectScript(text) : from;
    const next = convert(text, source, to);
    if (next !== text) out.push({ index, text: next });
  });
  return out;
}
