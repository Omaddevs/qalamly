// Reading the open presentation as a template: its layouts with their placeholders, and the designed
// slides already in it (a downloaded template usually brings a dozen such samples). Each box becomes
// a slot with its size and room for text; the add-in keeps where each one is, so the slides it
// builds can find their boxes again. Nothing here changes the presentation.

import { estimateRoom, kindOfPlaceholder, kindOfPlaceholderName, type Slot, type SlotKind, type TemplateDesc } from "./text";

/** Which PowerPointApi sets this PowerPoint has, by what they add. */
export interface PptApi {
  /** Slides from layouts, placeholders (1.3): the minimum. */
  layouts: boolean;
  /** Text formatting, adding text boxes, shape fills (1.4). */
  format: boolean;
  /** Selecting slides (1.5). */
  select: boolean;
  /** Placeholder types, tables, pictures inside shapes, z-order, groups (1.8). */
  rich: boolean;
  /** Table styles (1.9). */
  tableStyle: boolean;
  /** Indent levels, alternative text, slide size (1.10). */
  latest: boolean;
}

const supports = (v: string) => typeof Office !== "undefined" && Office.context?.requirements?.isSetSupported("PowerPointApi", v) === true;

export function pptApi(): PptApi {
  return {
    layouts: supports("1.3"),
    format: supports("1.4"),
    select: supports("1.5"),
    rich: supports("1.8"),
    tableStyle: supports("1.9"),
    latest: supports("1.10"),
  };
}

/** Where a slot's box is, so a slide built from its layout or sample can find it again. */
export interface SlotRef extends Slot {
  /** The shape's id on its layout or sample slide. */
  shapeId: string;
  /** On a sample slide: the shape's index among the slide's shapes, and inside its group. */
  path: number[];
  name: string;
  /** The shape's type: Placeholder, TextBox, GeometricShape, Image… */
  shapeType: string;
  left: number;
  top: number;
}

export interface LayoutRef {
  key: string;
  id: string;
  masterId: string;
  name: string;
  slots: SlotRef[];
}

export interface SampleRef {
  key: string;
  slideId: string;
  layoutName: string;
  slots: SlotRef[];
}

export interface TemplateRead {
  desc: TemplateDesc;
  layouts: Map<string, LayoutRef>;
  samples: Map<string, SampleRef>;
  /** The slides there are now, in order: a sample, an empty slide (only empty placeholders), or the user's own. */
  slides: { id: string; sample: string | null; empty: boolean }[];
  api: PptApi;
}

const SLOT_LETTER: Record<SlotKind, string> = { title: "a", body: "b", subtitle: "c", table: "g", picture: "p", text: "t" };
const MAX_LAYOUTS = 40;
const MAX_SAMPLES = 40;
const MAX_SLOTS = 24;
/** Shapes a slide may hold for it to be a sample: what the add-in can refill or leave as design. */
const UNFILLABLE = new Set(["Table", "Chart", "SmartArt", "Diagram", "Media", "Ole", "ContentApp", "Model3D", "Ink"]);
const TEXT_TYPES = new Set(["Placeholder", "TextBox", "GeometricShape", "Callout"]);

interface RawShape {
  shape: PowerPoint.Shape;
  id: string;
  name: string;
  type: string;
  left: number;
  top: number;
  width: number;
  height: number;
  path: number[];
  phType?: string;
  /** What a placeholder holds now (1.8): "Image" for a picture put in it. */
  contained?: string;
  text?: string;
  font?: number | null;
  fillType?: string;
}

/** Load the properties every shape has. */
function loadShapes(shapes: PowerPoint.ShapeCollection | PowerPoint.ShapeScopedCollection) {
  shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
}

/**
 * Run a batch that may fail on some hosts (a property one shape does not have): on failure, each part
 * runs alone, so one bad shape costs only its own details.
 */
async function syncEach(ctx: PowerPoint.RequestContext, parts: (() => void)[]): Promise<void> {
  if (!parts.length) return;
  parts.forEach((p) => p());
  try {
    await ctx.sync();
    return;
  } catch {
    // fall through: one by one
  }
  for (const p of parts) {
    try {
      p();
      await ctx.sync();
    } catch {
      // that shape keeps what is known about it
    }
  }
}

/** Placeholder types and text (with its font size) of these shapes, as far as this PowerPoint tells. */
async function loadDetails(ctx: PowerPoint.RequestContext, raws: RawShape[], api: PptApi): Promise<void> {
  const ph = raws.map((r) => (r.type === "Placeholder" && api.rich ? r.shape.placeholderFormat : null));
  const tf = raws.map((r) => (TEXT_TYPES.has(r.type) && api.format ? r.shape.textFrame.textRange : null));
  const fills = raws.map((r) => (r.type === "GeometricShape" && api.format ? r.shape.fill : null));
  const queue = (i: number) => {
    ph[i]?.load("type,containedType");
    tf[i]?.load("text");
    tf[i]?.font.load("size");
    fills[i]?.load("type");
  };
  await syncEach(ctx, raws.map((_, i) => () => queue(i)));
  raws.forEach((r, i) => {
    try { if (ph[i]) r.phType = String(ph[i]?.type); } catch { /* not loaded */ }
    try { if (ph[i]?.containedType) r.contained = String(ph[i]?.containedType); } catch { /* not loaded */ }
    try { if (tf[i]) r.text = tf[i]?.text ?? ""; } catch { /* not loaded */ }
    try { if (tf[i]) r.font = tf[i]?.font.size ?? null; } catch { /* not loaded */ }
    try { if (fills[i]) r.fillType = String(fills[i]?.type); } catch { /* not loaded */ }
  });
}

function rawOf(shape: PowerPoint.Shape, path: number[]): RawShape {
  return {
    shape, id: shape.id, name: shape.name ?? "", type: String(shape.type), path,
    left: shape.left, top: shape.top, width: shape.width, height: shape.height,
  };
}

/** A shape's kind as a slot, or null when it is not one (footer, decoration, small logo…). */
function kindOf(r: RawShape, onSample: boolean, slideArea: number): SlotKind | null {
  const area = r.width * r.height;
  if (r.type === "Placeholder") {
    const byType = r.phType ? kindOfPlaceholder(r.phType) : undefined;
    const kind = byType !== undefined ? byType : kindOfPlaceholderName(r.name) ?? "body";
    if (!kind) return null;
    // A placeholder on a sample slide with a picture in it already is a picture slot.
    return onSample && r.contained === "Image" ? "picture" : kind;
  }
  if (!onSample) return null;
  if (r.type === "Image") return area >= slideArea * 0.05 ? "picture" : null;
  if (r.type === "GeometricShape" && r.fillType === "PictureAndTexture" && area >= slideArea * 0.05) return "picture";
  if (TEXT_TYPES.has(r.type) && r.text?.trim()) return "text";
  return null;
}

function slotsOf(raws: RawShape[], onSample: boolean, slideArea: number): SlotRef[] {
  const count: Partial<Record<SlotKind, number>> = {};
  const slots: SlotRef[] = [];
  // Reading order: top to bottom, then left to right, so the keys follow the slide.
  const ordered = [...raws].sort((a, b) => (Math.abs(a.top - b.top) > 8 ? a.top - b.top : a.left - b.left));
  for (const r of ordered) {
    const kind = kindOf(r, onSample, slideArea);
    if (!kind || slots.length >= MAX_SLOTS) continue;
    // Text in a placeholder of a sample is a sample text; an empty placeholder's prompt is not.
    const sample = onSample && kind !== "picture" ? r.text?.trim().slice(0, 200) || undefined : undefined;
    const font = r.font && r.font > 0 ? r.font : undefined;
    const est = estimateRoom(kind, r.width, r.height, font);
    const room = { chars: Math.min(20_000, est.chars), lines: Math.min(200, est.lines) };
    const n = (count[kind] = (count[kind] ?? 0) + 1);
    slots.push({
      key: `${SLOT_LETTER[kind]}${n}`, kind, w: r.width, h: r.height, ...(font ? { font } : {}), ...room,
      ...(sample ? { sample } : {}),
      shapeId: r.id, path: r.path, name: r.name, shapeType: r.type, left: r.left, top: r.top,
    });
  }
  return slots;
}

/** The public part of a slot, as the server takes it. */
const publicSlot = (s: SlotRef): Slot => ({
  key: s.key, kind: s.kind, w: Math.round(s.w), h: Math.round(s.h), ...(s.font ? { font: Math.round(s.font) } : {}),
  chars: s.chars, lines: s.lines, ...(s.sample ? { sample: s.sample } : {}),
});

/** Read the open presentation as a template. */
export async function readTemplate(): Promise<TemplateRead> {
  const api = pptApi();
  // Shapes' types, places and sizes come with 1.4.
  if (!api.layouts || !api.format) throw new Error("PowerPointApi 1.4 is required");
  return PowerPoint.run(async (ctx) => {
    const pres = ctx.presentation;
    const masters = pres.slideMasters;
    masters.load("items/id,items/name");
    const slides = pres.slides;
    slides.load("items/id");
    await ctx.sync();

    const layoutLists = masters.items.map((m) => {
      const l = m.layouts;
      l.load(api.rich ? "items/id,items/name,items/type" : "items/id,items/name");
      return l;
    });
    const slideList = slides.items.slice(0, MAX_SAMPLES);
    const slideLayouts = slideList.map((s) => s.layout.load("name"));
    const slideMasters = slideList.map((s) => s.slideMaster.load("id"));
    await ctx.sync();

    // The master the slides use comes first; the same layout name in another master is not repeated.
    const usedMaster = slideMasters[0]?.id;
    const order = masters.items.map((m, i) => ({ m, layouts: layoutLists[i] as PowerPoint.SlideLayoutCollection }))
      .sort((a, b) => Number(b.m.id === usedMaster) - Number(a.m.id === usedMaster));
    const picked: { layout: PowerPoint.SlideLayout; masterId: string }[] = [];
    const names = new Set<string>();
    for (const { m, layouts } of order) {
      for (const l of layouts.items) {
        if (picked.length >= MAX_LAYOUTS || names.has(l.name)) continue;
        names.add(l.name);
        picked.push({ layout: l, masterId: m.id });
      }
    }

    const layoutShapes = picked.map(({ layout }) => {
      loadShapes(layout.shapes);
      return layout.shapes;
    });
    const slideShapes = slideList.map((s) => {
      loadShapes(s.shapes);
      return s.shapes;
    });
    await ctx.sync();

    // Groups on slides (1.8): their shapes can hold text of their own.
    const rawSlides: RawShape[][] = slideShapes.map((c) => c.items.map((sh, i) => rawOf(sh, [i])));
    if (api.rich) {
      const groups: { list: RawShape[]; at: number; shapes: PowerPoint.ShapeScopedCollection }[] = [];
      rawSlides.forEach((list) => list.forEach((r, at) => {
        if (r.type === "Group") {
          const inner = r.shape.group.shapes;
          loadShapes(inner);
          groups.push({ list, at, shapes: inner });
        }
      }));
      if (groups.length) {
        try {
          await ctx.sync();
          for (const g of groups) g.list.push(...g.shapes.items.map((sh, j) => rawOf(sh, [g.at, j])));
        } catch {
          // groups stay as design
        }
      }
    }
    const rawLayouts: RawShape[][] = layoutShapes.map((c) => c.items.map((sh, i) => rawOf(sh, [i])));
    await loadDetails(ctx, [...rawLayouts.flat(), ...rawSlides.flat()], api);

    // Slide size: PowerPoint says it from 1.10; before that, a title placeholder is centred across.
    let width = 960;
    let height = 540;
    if (api.latest) {
      try {
        const ps = pres.pageSetup.load("slideWidth,slideHeight");
        await ctx.sync();
        width = ps.slideWidth;
        height = ps.slideHeight;
      } catch {
        // the estimate below
      }
    }
    if (!api.latest || width <= 0) {
      const title = rawLayouts.flat().find((r) => r.type === "Placeholder" && /title|заголовок|sarlavha/i.test(r.name));
      if (title) {
        width = Math.round(title.left * 2 + title.width);
        height = Math.round(width / (Math.abs(width - 720) < 30 ? 4 / 3 : 16 / 9));
      }
    }
    const slideArea = width * height;

    const layouts = new Map<string, LayoutRef>();
    const layoutType = new Map<string, string>();
    picked.forEach(({ layout, masterId }, i) => {
      const slots = slotsOf(rawLayouts[i] ?? [], false, slideArea);
      if (!slots.length) return;
      const key = `L${layouts.size + 1}`;
      layouts.set(key, { key, id: layout.id, masterId, name: layout.name, slots });
      if (api.rich) {
        try {
          if (layout.type) layoutType.set(key, String(layout.type));
        } catch {
          // this host does not tell layout types
        }
      }
    });

    const samples = new Map<string, SampleRef>();
    const slideInfo: TemplateRead["slides"] = [];
    slideList.forEach((s, i) => {
      const raws = rawSlides[i] ?? [];
      const hasContent = raws.some((r) => (r.text?.trim() && r.type !== "Group") || r.type === "Image" || UNFILLABLE.has(r.type));
      const fillable = !raws.some((r) => UNFILLABLE.has(r.type));
      const slots = hasContent && fillable ? slotsOf(raws, true, slideArea) : [];
      const usable = slots.some((x) => x.kind !== "picture");
      let key: string | null = null;
      if (usable) {
        key = `S${samples.size + 1}`;
        samples.set(key, { key, slideId: s.id, layoutName: slideLayouts[i]?.name ?? "", slots });
      }
      slideInfo.push({ id: s.id, sample: key, empty: !hasContent });
    });
    for (const s of slides.items.slice(MAX_SAMPLES)) slideInfo.push({ id: s.id, sample: null, empty: false });

    const desc: TemplateDesc = {
      width, height,
      layouts: [...layouts.values()].map((l) => ({
        key: l.key, name: l.name.slice(0, 80),
        ...(layoutType.get(l.key) ? { type: layoutType.get(l.key) } : {}),
        slots: l.slots.map(publicSlot),
      })),
      samples: [...samples.values()].map((s) => ({ key: s.key, ...(s.layoutName ? { layout: s.layoutName.slice(0, 80) } : {}), slots: s.slots.map(publicSlot) })),
    };
    return { desc, layouts, samples, slides: slideInfo, api };
  });
}
