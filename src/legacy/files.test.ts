import { describe, expect, it } from "vitest";
import { deflateRawSync } from "node:zlib";
import { inflate, unzip, utf8 } from "./files";
import { officePartWanted, officeXmlToText } from "../modules/chat/officeText";

const enc = (s: string) => new Uint8Array(Buffer.from(s, "utf8"));

/** A ZIP archive with the given entries, deflated (or stored). */
function zip(entries: Array<[string, string, boolean]>): Uint8Array {
  const parts: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const [name, text, deflate] of entries) {
    const raw = Buffer.from(text, "utf8");
    const data = deflate ? deflateRawSync(raw) : raw;
    const nameBuf = Buffer.from(name, "utf8");
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(deflate ? 8 : 0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    const cen = Buffer.alloc(46);
    cen.writeUInt32LE(0x02014b50, 0);
    cen.writeUInt16LE(deflate ? 8 : 0, 10);
    cen.writeUInt32LE(data.length, 20);
    cen.writeUInt32LE(raw.length, 24);
    cen.writeUInt16LE(nameBuf.length, 28);
    cen.writeUInt32LE(offset, 42);
    parts.push(local, nameBuf, data);
    central.push(cen, nameBuf);
    offset += local.length + nameBuf.length + data.length;
  }
  const cd = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(cd.length, 12);
  end.writeUInt32LE(offset, 16);
  return new Uint8Array(Buffer.concat([...parts, cd, end]));
}

describe("legacy files", () => {
  it("inflates what zlib deflates (fixed, dynamic and stored blocks)", () => {
    const samples = [
      "a",
      "Salom dunyo! Привет мир. Öğ şç — ўзбек тили 😀".repeat(50),
      Array.from({ length: 20000 }, (_, i) => String.fromCharCode(32 + ((i * 7919) % 90))).join(""),
    ];
    for (const s of samples) {
      for (const level of [0, 1, 9]) {
        const packed = new Uint8Array(deflateRawSync(Buffer.from(s, "utf8"), { level }));
        expect(utf8(inflate(packed))).toBe(s);
      }
    }
  });

  it("decodes UTF-8 with a BOM and astral characters", () => {
    expect(utf8(new Uint8Array([0xef, 0xbb, 0xbf, ...enc("Oʻzbek 😀")]))).toBe("Oʻzbek 😀");
  });

  it("reads a .docx's words like the main app", () => {
    const doc = '<w:document><w:body><w:p><w:r><w:t>Birinchi</w:t></w:r><w:r><w:tab/><w:t xml:space="preserve"> qator &amp; &#1179;</w:t></w:r></w:p><w:p><w:r><w:t>Ikkinchi</w:t></w:r></w:p></w:body></w:document>';
    const bytes = zip([["word/document.xml", doc, true], ["word/styles.xml", "<x/>", false], ["[Content_Types].xml", "<Types/>", false]]);
    const raw = unzip(bytes, (n) => officePartWanted("docx", n));
    expect(Object.keys(raw)).toEqual(["word/document.xml"]);
    const parts: Record<string, string> = {};
    for (const k in raw) parts[k] = utf8(raw[k] as Uint8Array);
    expect(officeXmlToText(parts, "docx")).toBe("Birinchi\t qator & қ\nIkkinchi");
  });
});
