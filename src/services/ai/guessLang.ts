// The language of a document's text, for Word's proofing. Shared with the Office 2016/2019 pane
// (src/legacy, IE11): no \p{…} literals, no network code.

import { propRegex } from "../../modules/transliteration/alifbo";

/** An apostrophe before a letter, or a letter only Uzbek uses, or a common Uzbek word. */
const UZ_MARK = propRegex(
  "[ʻʼ‘’'`](?=\\p{L})|[öğşçÖĞŞÇ]|\\b(va|bilan|uchun|boʻyicha|yil|raqam)\\b",
  "[ʻʼ‘’'`](?=[A-Za-zÀ-ɏЀ-ӿ])|[öğşçÖĞŞÇ]|\\b(va|bilan|uchun|boʻyicha|yil|raqam)\\b",
  "i",
);

/** Uzbek unless it is clearly Russian or English. */
export function guessLang(text: string): "uz" | "ru" | "en" {
  const cyr = (text.match(/[Ѐ-ӿ]/g) ?? []).length;
  const lat = (text.match(/[A-Za-z]/g) ?? []).length;
  if (cyr > lat) return /[ўқғҳЎҚҒҲ]/.test(text) ? "uz" : "ru";
  if (UZ_MARK.test(text)) return "uz";
  return /\b(the|and|of|to|is|for)\b/i.test(text) ? "en" : "uz";
}
