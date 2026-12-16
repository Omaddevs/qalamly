import { parseMarkdown, toHtml, toPlainText } from "./markdown";

/** Copy Markdown-ish text as clean text, plus HTML so pasting into Word keeps bold, headings and lists. */
export async function copyRich(markdown: string): Promise<boolean> {
  const blocks = parseMarkdown(markdown);
  const text = toPlainText(blocks);
  try {
    if (typeof ClipboardItem !== "undefined" && navigator.clipboard?.write) {
      await navigator.clipboard.write([new ClipboardItem({
        "text/plain": new Blob([text], { type: "text/plain" }),
        "text/html": new Blob([toHtml(blocks)], { type: "text/html" }),
      })]);
    } else {
      await navigator.clipboard.writeText(text);
    }
    return true;
  } catch {
    // Some Office webviews refuse the clipboard API: fall back to a selection copy.
    const area = document.createElement("textarea");
    area.value = text;
    area.style.position = "fixed";
    area.style.opacity = "0";
    document.body.appendChild(area);
    area.select();
    const ok = document.execCommand("copy");
    area.remove();
    return ok;
  }
}
