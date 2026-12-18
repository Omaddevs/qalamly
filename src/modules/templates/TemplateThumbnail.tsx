import type { TemplateLayout } from "./catalog";
import { thumbnailShapes } from "./thumbnailShapes";

/** "stroke-width" → "strokeWidth", for React's SVG props. */
const prop = (k: string) => k.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());

/** Schematic page preview drawn per layout type (no template text needed). The shapes are shared with the Office 2016/2019 pane. */
export function TemplateThumbnail({ layout, accent = "#8db310", soft = "#f4fcdb", width = 52 }: {
  layout: TemplateLayout; accent?: string; soft?: string; width?: number;
}) {
  return (
    <svg width={width} height={(width * 72) / 52} viewBox="0 0 52 72" aria-hidden focusable="false">
      <rect x={0.5} y={0.5} width={51} height={71} rx={3} fill="#fff" stroke="#dfe2e6" strokeWidth={0.6} />
      {thumbnailShapes(layout, accent, soft).map((s, i) => {
        const p: Record<string, string | number> = {};
        for (const k in s.attrs) p[prop(k)] = s.attrs[k] as string | number;
        const Tag = s.tag;
        return <Tag key={i} {...p} />;
      })}
    </svg>
  );
}
