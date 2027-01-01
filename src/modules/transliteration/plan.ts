import { convert, detectScript, LETTERS_FALLBACK, propRegex, type Script } from "./alifbo";

/** Any letter (no /\p{L}/u literal: the Office 2016/2019 pane shares this module, in IE11). */
const LETTER = propRegex("\\p{L}", `[${LETTERS_FALLBACK}]`);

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
    if (!text || !LETTER.test(text)) return;
    const source = from === "auto" ? detectScript(text) : from;
    const next = convert(text, source, to);
    if (next !== text) out.push({ index, text: next });
  });
  return out;
}

/** For rewriting Word text: each piece's conversion, with "auto" detected per piece. */
export function converterFor(from: FromScript, to: Script): (pieceText: string) => ((s: string) => string) | null {
  return (pieceText) => {
    const source = from === "auto" ? detectScript(pieceText) : from;
    return (s: string) => convert(s, source, to);
  };
}
