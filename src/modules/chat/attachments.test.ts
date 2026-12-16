import { describe, expect, it } from "vitest";
import { zip } from "../templates/docx/zip";
import { AttachmentError, officeToText, readAttachment, unzip, wordXmlToText } from "./attachments";

const deflated = async (text: string) => {
  const stream = new Blob([text]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
};

describe("attachments", () => {
  it("reads Word paragraphs, tabs and entities", () => {
    const xml = '<w:body><w:p><w:r><w:t>Salom</w:t></w:r><w:r><w:tab/><w:t xml:space="preserve"> &amp; dunyo</w:t></w:r></w:p><w:p><w:r><w:t>Ikki</w:t></w:r></w:p></w:body>';
    expect(wordXmlToText(xml)).toBe("Salom\t & dunyo\nIkki");
  });

  it("reads a stored .docx built by the template module", async () => {
    const bytes = zip([{ name: "word/document.xml", data: '<w:p><w:r><w:t>Kurs ishi</w:t></w:r></w:p>' }]);
    expect(await officeToText(bytes, "docx")).toBe("Kurs ishi");
  });

  it("inflates deflated entries", async () => {
    // Build a one-entry zip with method 8 by patching a stored one.
    const data = await deflated("<a:p><a:t>Slayd</a:t></a:p>");
    const stored = zip([{ name: "ppt/slides/slide1.xml", data }]);
    const view = new DataView(stored.buffer);
    view.setUint16(8, 8, true); // local header method
    const cd = view.getUint32(stored.length - 6, true);
    view.setUint16(cd + 10, 8, true); // central directory method
    const files = await unzip(stored, () => true);
    expect(new TextDecoder().decode(files.get("ppt/slides/slide1.xml"))).toContain("Slayd");
    expect(await officeToText(stored, "pptx")).toBe("# Slide 1\nSlayd");
  });

  it("reads xlsx shared strings and numbers", async () => {
    const bytes = zip([
      { name: "xl/sharedStrings.xml", data: "<sst><si><t>Ism</t></si><si><t>Ball</t></si></sst>" },
      { name: "xl/worksheets/sheet1.xml", data: '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Ali</t></is></c><c r="B2"><v>95</v></c></row></sheetData>' },
    ]);
    expect(await officeToText(bytes, "xlsx")).toBe("# Sheet 1\nIsm\tBall\nAli\t95");
  });

  it("reads text and PDFs, refuses unknown files", async () => {
    expect(await readAttachment(new File(["a,b"], "t.csv"))).toEqual({ kind: "text", name: "t.csv", text: "a,b" });
    expect(await readAttachment(new File(["%PDF"], "d.pdf", { type: "application/pdf" }))).toMatchObject({ kind: "pdf", data: btoa("%PDF") });
    await expect(readAttachment(new File(["x"], "a.exe"))).rejects.toBeInstanceOf(AttachmentError);
    await expect(readAttachment(new File([], "e.txt"))).rejects.toMatchObject({ code: "empty" });
  });
});
