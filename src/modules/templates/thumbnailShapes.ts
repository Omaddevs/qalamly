// The schematic page preview of a template, as plain shapes: drawn by TemplateThumbnail.tsx in the
// main app and as an SVG string in the Office 2016/2019 pane (src/legacy), so both look the same.

import type { TemplateLayout } from "./catalog";

export interface Shape {
  tag: "rect" | "circle" | "path";
  attrs: Record<string, string | number>;
}

const LINE = "#e2e4e8";

/** The shapes inside a 52×72 page, for one layout. */
export function thumbnailShapes(layout: TemplateLayout, accent: string, soft: string): Shape[] {
  const out: Shape[] = [];
  const rect = (x: number, y: number, width: number, height: number, fill: string, extra?: Record<string, string | number>) => {
    const attrs: Record<string, string | number> = { x, y, width, height, fill };
    if (extra) for (const k in extra) attrs[k] = extra[k] as string | number;
    out.push({ tag: "rect", attrs });
  };
  const bar = (x: number, y: number, width: number, height = 1.6, fill = LINE, extra?: Record<string, string | number>) =>
    rect(x, y, width, height, fill, { rx: height >= 2.5 || height === 2 ? 1 : 0.8, ...extra });
  const lines = (y0: number, n: number, gap = 4, widths = [36, 36, 30]) => {
    for (let i = 0; i < n; i++) bar(8, y0 + i * gap, widths[i % widths.length] as number);
  };

  switch (layout) {
    case "titlePage":
      bar(14, 8, 24, 2);
      bar(10, 26, 32, 3.5, accent);
      bar(14, 33, 24, 2);
      bar(26, 50, 18);
      bar(26, 54, 14);
      bar(20, 64, 12);
      break;
    case "article":
      bar(8, 7, 36, 3, accent);
      bar(8, 13, 22);
      lines(19, 3, 3.5);
      for (let col = 0; col < 2; col++) for (let i = 0; i < 8; i++) bar(8 + col * 19, 33 + i * 4.2, 17);
      break;
    case "letter":
      bar(8, 7, 14, 3, accent);
      bar(30, 8, 14);
      bar(30, 11.5, 10);
      bar(8, 20, 18);
      lines(27, 8, 4);
      bar(8, 63, 12);
      out.push({ tag: "path", attrs: { d: "M30 63 q4 -4 8 0 t6 0", stroke: accent, "stroke-width": 0.9, fill: "none" } });
      break;
    case "report":
      bar(8, 7, 28, 3, accent);
      lines(14, 3, 3.5);
      rect(8, 27, 36, 16, soft, { rx: 1, stroke: LINE, "stroke-width": 0.5 });
      for (let i = 0; i < 3; i++) rect(12 + i * 10, 39 - (i + 1) * 3.5, 6, (i + 1) * 3.5, accent, { opacity: 0.6 + i * 0.15 });
      rect(8, 48, 18, 2.2, accent, { rx: 1, opacity: 0.7 });
      lines(54, 4, 3.5);
      break;
    case "minutes":
      bar(14, 7, 24, 3, accent);
      for (let i = 0; i < 6; i++) {
        rect(8, 17 + i * 8, 9, 1.8, accent, { rx: 0.8, opacity: 0.6 });
        bar(20, 17 + i * 8, 24);
        bar(20, 20.5 + i * 8, 18);
      }
      break;
    case "contract":
      bar(12, 7, 28, 3, accent);
      for (let i = 0; i < 5; i++) {
        rect(8, 16 + i * 9, 3, 1.8, accent, { rx: 0.8 });
        bar(13, 16 + i * 9, 31);
        bar(13, 19.5 + i * 9, 26);
      }
      bar(8, 64, 14);
      bar(30, 64, 14);
      break;
    case "cv":
      out.push({ tag: "circle", attrs: { cx: 14, cy: 13, r: 5, fill: soft, stroke: accent, "stroke-width": 0.6 } });
      bar(22, 9, 20, 3, accent);
      bar(22, 15, 14);
      rect(8, 24, 36, 0.6, accent, { opacity: 0.5 });
      for (let s = 0; s < 3; s++) {
        rect(8, 29 + s * 14, 14, 2, accent, { rx: 1, opacity: 0.7 });
        bar(8, 34 + s * 14, 36);
        bar(8, 37.5 + s * 14, 28);
      }
      break;
    case "slides":
      for (let i = 0; i < 3; i++) {
        rect(8, 7 + i * 21, 18, 12, soft, { rx: 1, stroke: accent, "stroke-width": 0.7 });
        rect(10, 9.5 + i * 21, 10, 1.8, accent, { rx: 0.8 });
        bar(29, 8 + i * 21, 15);
        bar(29, 11.5 + i * 21, 13);
        bar(29, 15 + i * 21, 10);
      }
      break;
  }
  return out;
}

/** The whole preview as an SVG string (the Office 2016/2019 pane). */
export function thumbnailSvg(layout: TemplateLayout, accent: string, soft: string, width: number): string {
  let h = '<svg width="' + width + '" height="' + (width * 72) / 52 + '" viewBox="0 0 52 72" aria-hidden="true" focusable="false">' +
    '<rect x="0.5" y="0.5" width="51" height="71" rx="3" fill="#fff" stroke="#dfe2e6" stroke-width="0.6"/>';
  const shapes = thumbnailShapes(layout, accent, soft);
  for (let i = 0; i < shapes.length; i++) {
    const s = shapes[i] as Shape;
    h += "<" + s.tag;
    for (const k in s.attrs) h += " " + k + '="' + s.attrs[k] + '"';
    h += "/>";
  }
  return h + "</svg>";
}
