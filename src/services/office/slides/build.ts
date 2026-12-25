// Building the deck in PowerPoint from the template itself. A slide is added from the template's
// layout, or copied from one of its designed sample slides (from a copy of the file taken first), and
// only its boxes are filled: text keeps the template's fonts, colours and bullets; pictures take a
// picture box's place and size; tables take the theme's own style. The design is never touched.
//
// The copy of the file taken at the start also undoes the whole build: restorePresentation puts the
// slides back as they were.

import { toBase64 } from "../../../modules/chat/attachments";
import type { LayoutRef, PptApi, SampleRef, SlotRef, TemplateRead } from "./template";
import { flattenLevels, joinParagraphs, overflows, parseSlotText, tableAsText, tableFont, type Deck, type DeckFill } from "./text";

/** A picture ready for a box: JPEG, already cut to the box's shape. */
export interface PictureData {
  base64: string;
  /** Width / height of the picture as cut. */
  aspect: number;
  /** The credit written in the picture's alternative text. */
  credit?: string;
}

/** Key of a slide's picture: the slide's index in the deck and the slot. */
export const pictureKey = (slide: number, slot: string) => `${slide}:${slot}`;

export interface BuildOptions {
  /** Remove the template's sample slides and empty slides once the deck is built. */
  removeSamples: boolean;
  pictures: ReadonlyMap<string, PictureData>;
  onProgress?: (done: number, total: number) => void;
  /** Checked between slides: stop when it says so. */
  stopped?: () => boolean;
}

export interface BuildResult {
  /** Ids of the slides made. */
  created: string[];
  /** Slides that could not be made or filled fully (their index in the deck). */
  failed: number[];
  removed: number;
}

// ── The file ────────────────────────────────────────────────────────────────

/** The open presentation as a .pptx file in base64 (Office's own copy, not saved anywhere). */
export function snapshotPresentation(): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4 * 1024 * 1024 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(res.error);
      const file = res.value;
      const parts: Uint8Array[] = [];
      const next = (i: number) => {
        if (i >= file.sliceCount) {
          file.closeAsync(() => undefined);
          const total = parts.reduce((n, p) => n + p.length, 0);
          const all = new Uint8Array(total);
          let at = 0;
          for (const p of parts) {
            all.set(p, at);
            at += p.length;
          }
          return resolve(toBase64(all));
        }
        file.getSliceAsync(i, (slice) => {
          if (slice.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync(() => undefined);
            return reject(slice.error);
          }
          parts.push(new Uint8Array(slice.value.data as ArrayLike<number>));
          next(i + 1);
        });
      };
      next(0);
    });
  });
}

// ── Slides ──────────────────────────────────────────────────────────────────

async function slideIds(ctx: PowerPoint.RequestContext): Promise<string[]> {
  const slides = ctx.presentation.slides;
  slides.load("items/id");
  await ctx.sync();
  return slides.items.map((s) => s.id);
}

/** Add a slide from a layout at the end; its id. */
function addFromLayout(l: Pick<LayoutRef, "id" | "masterId">): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    ctx.presentation.slides.add({ layoutId: l.id, slideMasterId: l.masterId });
    await ctx.sync();
    const ids = await slideIds(ctx);
    return ids[ids.length - 1] as string;
  });
}

/** Copy a sample slide from the file's copy to the end; its id. */
function addFromSample(s: SampleRef, file: string): Promise<string> {
  return PowerPoint.run(async (ctx) => {
    const before = await slideIds(ctx);
    const target = before[before.length - 1];
    ctx.presentation.insertSlidesFromBase64(file, {
      formatting: "UseDestinationTheme",
      sourceSlideIds: [s.slideId],
      ...(target ? { targetSlideId: target } : {}),
    });
    await ctx.sync();
    const after = await slideIds(ctx);
    const known = new Set(before);
    const made = after.find((id) => !known.has(id));
    if (!made) throw new Error("the sample slide was not copied");
    return made;
  });
}

// ── Boxes ───────────────────────────────────────────────────────────────────

interface Box {
  shape: PowerPoint.Shape;
  id: string;
  name: string;
  type: string;
  left: number;
  top: number;
  width: number;
  height: number;
}

const boxOf = (shape: PowerPoint.Shape): Box => ({
  shape, id: shape.id, name: shape.name ?? "", type: String(shape.type),
  left: shape.left, top: shape.top, width: shape.width, height: shape.height,
});

const distance = (a: Pick<Box, "left" | "top" | "width" | "height">, b: Pick<SlotRef, "left" | "top" | "w" | "h">) =>
  Math.abs(a.left - b.left) + Math.abs(a.top - b.top) + Math.abs(a.width - b.w) + Math.abs(a.height - b.h);

/**
 * The boxes of a new slide for each slot. A copied sample keeps its shapes in the same order (and the
 * same names); a slide from a layout has the layout's placeholders where the layout has them.
 */
async function findBoxes(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, slots: SlotRef[], sample: boolean): Promise<Map<string, Box>> {
  const shapes = slide.shapes;
  shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
  await ctx.sync();
  const top = shapes.items.map(boxOf);
  const out = new Map<string, Box>();
  const used = new Set<string>();

  if (sample) {
    // Shapes inside groups: load the groups that slots point into.
    const groups = new Map<number, Box[]>();
    const inner = [...new Set(slots.filter((s) => s.path.length > 1).map((s) => s.path[0] as number))];
    if (inner.length) {
      const lists = inner.map((g) => {
        const c = top[g]?.shape.group.shapes;
        c?.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
        return c;
      });
      try {
        await ctx.sync();
        inner.forEach((g, i) => groups.set(g, lists[i]?.items.map(boxOf) ?? []));
      } catch {
        // a group that cannot be read keeps its text
      }
    }
    for (const s of slots) {
      const [a, b] = s.path;
      const box = s.path.length > 1 ? groups.get(a as number)?.[b as number] : top[a as number];
      if (box && box.name === s.name && box.type === s.shapeType) {
        out.set(s.key, box);
        used.add(box.id);
      }
    }
  }
  // By place: the nearest unused shape of the same size and position.
  for (const s of slots) {
    if (out.has(s.key)) continue;
    let best: Box | null = null;
    let bestD = Infinity;
    for (const box of top) {
      if (used.has(box.id) || (!sample && box.type !== "Placeholder")) continue;
      const d = distance(box, s);
      if (d < bestD) {
        best = box;
        bestD = d;
      }
    }
    if (best && bestD < 24) {
      out.set(s.key, best);
      used.add(best.id);
    }
  }
  return out;
}

// ── Filling ─────────────────────────────────────────────────────────────────

/** Write slot text into a box: paragraphs, bullets where they belong, sub-bullets, bold terms. */
async function writeText(ctx: PowerPoint.RequestContext, box: Box, slot: SlotRef, text: string, api: PptApi): Promise<void> {
  let paras = parseSlotText(text, slot.kind);
  if (!paras.length) return;
  if (!api.latest) paras = flattenLevels(paras);
  const joined = joinParagraphs(paras);
  const range = box.shape.textFrame.textRange;
  range.text = joined.text;
  if (!api.format) {
    await ctx.sync();
    return;
  }
  // A content box puts a bullet before every paragraph: plain lines go without; in a plain text box
  // the "- " lines get the box's own bullets.
  for (const p of joined.paragraphs) {
    const part = range.getSubstring(p.start, Math.max(1, p.length));
    if (slot.kind === "body" && !p.bullet) part.paragraphFormat.bulletFormat.visible = false;
    if (slot.kind === "text" && p.bullet) part.paragraphFormat.bulletFormat.visible = true;
  }
  for (const [start, length] of joined.bold) if (length > 0) range.getSubstring(start, length).font.bold = true;
  if (slot.kind !== "title" && overflows(paras, slot)) box.shape.textFrame.autoSizeSetting = "AutoSizeTextToFitShape";
  await ctx.sync();

  // Sub-bullets one level below their bullets (whatever number PowerPoint counts levels from).
  const subs = joined.paragraphs.filter((p) => p.level > 0);
  if (api.latest && subs.length) {
    const first = joined.paragraphs.find((p) => p.level === 0);
    const base = range.getSubstring(first?.start ?? 0, Math.max(1, first?.length ?? 1)).paragraphFormat;
    base.load("indentLevel");
    await ctx.sync();
    const level = (typeof base.indentLevel === "number" ? base.indentLevel : 0) + 1;
    for (const p of subs) range.getSubstring(p.start, Math.max(1, p.length)).paragraphFormat.indentLevel = level;
    await ctx.sync();
  }
}

/** A table in place of a box (PowerPointApi 1.8), in the theme's own table style; the box goes. */
async function writeTable(ctx: PowerPoint.RequestContext, slide: PowerPoint.Slide, box: Box, table: NonNullable<DeckFill["table"]>, api: PptApi): Promise<void> {
  const values = [table.header, ...table.rows];
  const size = tableFont(values.length, box.height);
  slide.shapes.addTable(values.length, table.header.length, {
    values,
    left: box.left,
    top: box.top,
    width: box.width,
    uniformCellProperties: { font: { size }, verticalAlignment: "Middle" },
    specificCellProperties: values.map((_, r) => table.header.map(() => (r === 0 ? { font: { bold: true, size } } : {}))),
    ...(api.tableStyle ? { style: "MediumStyle2Accent1" as const } : {}),
  });
  box.shape.delete();
  await ctx.sync();
}

/** Show a slide, so that a picture put in through the common API lands on it. */
async function showSlide(slideId: string, api: PptApi): Promise<void> {
  if (api.select) {
    await PowerPoint.run(async (ctx) => {
      ctx.presentation.setSelectedSlides([slideId]);
      await ctx.sync();
    });
    return;
  }
  const n = Number.parseInt(slideId, 10);
  await new Promise<void>((resolve, reject) => {
    Office.context.document.goToByIdAsync(n, Office.GoToType.Slide, (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)));
  });
}

function insertImage(base64: string, box: Pick<Box, "left" | "top" | "width" | "height">): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.document.setSelectedDataAsync(base64, {
      coercionType: Office.CoercionType.Image,
      imageLeft: box.left, imageTop: box.top, imageWidth: box.width, imageHeight: box.height,
    }, (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)));
  });
}

/**
 * A picture in a box's place. A drawn frame (a circle, a rounded card) takes the picture as its fill,
 * so the shape stays; a picture or picture box is replaced by the new picture, at its size and depth.
 */
async function placePicture(slideId: string, boxId: string, picture: PictureData, api: PptApi): Promise<void> {
  const located = await PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes;
    shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
    await ctx.sync();
    const found = shapes.items.find((x) => x.id === boxId);
    if (!found) return null;
    const box = boxOf(found);
    if (api.rich && box.type === "GeometricShape") {
      box.shape.fill.setImage(picture.base64);
      await ctx.sync();
      return "filled" as const;
    }
    let z = -1;
    if (api.rich) {
      box.shape.load("zOrderPosition");
      await ctx.sync();
      z = box.shape.zOrderPosition;
    }
    // A picture cut for another box shape is fitted inside this one, never stretched.
    let { left, top, width, height } = box;
    const ratio = width / height;
    if (picture.aspect > 0 && Math.abs(picture.aspect - ratio) / ratio > 0.02) {
      if (picture.aspect > ratio) {
        const h = width / picture.aspect;
        top += (height - h) / 2;
        height = h;
      } else {
        const w = height * picture.aspect;
        left += (width - w) / 2;
        width = w;
      }
    }
    return { box: { left, top, width, height }, id: box.id, z };
  });
  if (!located || located === "filled") return;

  await showSlide(slideId, api);
  await insertImage(picture.base64, located.box);

  await PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes;
    shapes.load("items/id,items/type");
    await ctx.sync();
    const added = shapes.items[shapes.items.length - 1];
    const old = shapes.items.find((s) => s.id === located.id);
    if (added && added.id !== located.id) {
      added.name = "qalamly picture";
      if (api.latest && picture.credit) added.altTextDescription = picture.credit;
      // The new picture goes where the old one was in depth, under any frame drawn over it.
      if (api.rich && located.z >= 0) for (let i = shapes.items.length - 1; i > located.z; i--) added.setZOrder("SendBackward");
    }
    old?.delete();
    await ctx.sync();
  });
}

/** Fill a new slide's boxes; boxes the deck leaves empty are removed from a layout's slide. */
async function fillSlide(slideId: string, slots: SlotRef[], fills: DeckFill[], sample: boolean, index: number, opts: BuildOptions, api: PptApi): Promise<boolean> {
  let complete = true;
  const pictures: { boxId: string; data: PictureData }[] = [];
  await PowerPoint.run(async (ctx) => {
    const slide = ctx.presentation.slides.getItem(slideId);
    const boxes = await findBoxes(ctx, slide, slots, sample);
    const done = new Set<string>();
    for (const f of fills) {
      const slot = slots.find((s) => s.key === f.slot);
      const box = slot && boxes.get(slot.key);
      if (!slot || !box) {
        complete = false;
        continue;
      }
      try {
        if (f.image) {
          const data = opts.pictures.get(pictureKey(index, (f as Moved).from ?? f.slot));
          if (data) pictures.push({ boxId: box.id, data });
          done.add(slot.key);
        } else if (f.table) {
          if (api.rich) await writeTable(ctx, slide, box, f.table, api);
          else await writeText(ctx, box, { ...slot, kind: "body" }, tableAsText(f.table), api);
          done.add(slot.key);
        } else if (f.text) {
          await writeText(ctx, box, slot, f.text, api);
          done.add(slot.key);
        }
      } catch {
        complete = false;
      }
    }
    // Empty placeholders would show "Click to add text" in the slide: they go. Sample texts left
    // unfilled are emptied rather than left as sample text.
    for (const s of slots) {
      const box = boxes.get(s.key);
      if (!box || done.has(s.key)) continue;
      const pictureKept = s.kind === "picture" && sample;
      if (pictureKept) continue;
      try {
        if (box.type === "Placeholder") box.shape.delete();
        else if (s.kind === "text") box.shape.textFrame.textRange.text = "";
        await ctx.sync();
      } catch {
        // left as it is
      }
    }
  });
  for (const p of pictures) {
    try {
      await placePicture(slideId, p.boxId, p.data, api);
    } catch {
      complete = false;
    }
  }
  return complete;
}

// ── The deck ────────────────────────────────────────────────────────────────

/** Build the deck at the end of the presentation, then (if asked) remove the template's samples. */
export async function buildDeck(deck: Deck, tpl: TemplateRead, file: string | null, opts: BuildOptions): Promise<BuildResult> {
  const api = tpl.api;
  const created: string[] = [];
  const failed: number[] = [];
  const total = deck.slides.length;
  opts.onProgress?.(0, total);
  for (let i = 0; i < total; i++) {
    if (opts.stopped?.()) break;
    const s = deck.slides[i];
    if (!s) continue;
    const sample = tpl.samples.get(s.use);
    const layout = tpl.layouts.get(s.use);
    try {
      let id: string | null = null;
      let slots: SlotRef[] = [];
      let fills = s.fills;
      let fromSample = false;
      if (sample) {
        if (file) {
          try {
            id = await addFromSample(sample, file);
            slots = sample.slots;
            fromSample = true;
          } catch {
            // the sample's own layout below
          }
        }
        if (!id) {
          // No copy of the file, or the copy failed (a very large file on the web): the sample's own
          // layout, with the fills moved to its boxes by kind.
          const all = [...tpl.layouts.values()];
          const own = all.find((l) => l.name === sample.layoutName) ?? all.find((l) => l.slots.some((x) => x.kind === "body")) ?? all[0];
          if (!own) throw new Error("no layout");
          id = await addFromLayout(own);
          slots = own.slots;
          fills = refit(s.fills, sample.slots, slots);
        }
      } else if (layout) {
        id = await addFromLayout(layout);
        slots = layout.slots;
      } else {
        failed.push(i);
        continue;
      }
      created.push(id);
      const ok = await fillSlide(id, slots, fills, fromSample, i, opts, api);
      if (!ok) failed.push(i);
    } catch {
      failed.push(i);
    }
    opts.onProgress?.(i + 1, total);
  }

  let removed = 0;
  if (opts.removeSamples && created.length && !opts.stopped?.()) {
    const gone = tpl.slides.filter((s) => s.sample || s.empty).map((s) => s.id);
    if (gone.length) {
      removed = await PowerPoint.run(async (ctx) => {
        for (const id of gone) ctx.presentation.slides.getItem(id).delete();
        await ctx.sync();
        return gone.length;
      }).catch(() => 0);
    }
  }
  if (created[0]) await showSlide(created[0], api).catch(() => undefined);
  return { created, failed, removed };
}

/** A fill moved to another slot; `from` is the slot it was written for (its picture's key). */
type Moved = DeckFill & { from?: string };

/** Fills meant for one slide's slots, moved to another's of the same kinds, in order. */
function refit(fills: DeckFill[], from: SlotRef[], to: SlotRef[]): Moved[] {
  const taken = new Set<string>();
  const kindOf = (key: string) => from.find((s) => s.key === key)?.kind;
  const out: Moved[] = [];
  for (const f of fills) {
    const want = kindOf(f.slot);
    const match = to.find((s) => !taken.has(s.key) && (s.kind === want || (want === "text" && (s.kind === "body" || s.kind === "subtitle"))))
      ?? to.find((s) => !taken.has(s.key) && s.kind === "body");
    if (!match) continue;
    taken.add(match.key);
    out.push({ ...f, slot: match.key, from: f.slot });
  }
  return out;
}

/**
 * Put the presentation's slides back as they were in the copy: the copy's slides go in at the end,
 * then every slide before them goes. The layouts and masters were never changed.
 */
export async function restorePresentation(file: string): Promise<void> {
  await PowerPoint.run(async (ctx) => {
    const before = await slideIds(ctx);
    const target = before[before.length - 1];
    ctx.presentation.insertSlidesFromBase64(file, { formatting: "UseDestinationTheme", ...(target ? { targetSlideId: target } : {}) });
    await ctx.sync();
    for (const id of before) ctx.presentation.slides.getItem(id).delete();
    await ctx.sync();
  });
}
