// Pictures for presentations, from Wikimedia Commons: freely licensed, and each comes with its author
// and licence, so the add-in can credit it. No API key. The pictures themselves come through here
// too, from Wikimedia's own file hosts only, so the task pane gets them without depending on CORS.
// Drawings (SVG diagrams, maps, schemes) come as PNG renderings, which suit academic slides.
//
//   GET /media/images?q=…   → { images: [{ id, title, url, preview, width, height, author, license, page }] }
//   GET /media/image?url=…  → the picture's bytes (JPEG or PNG, at most MAX_BYTES)
//
// Both need a signed-in user: they cost no AI units, but they are not an open proxy.

import type { FastifyInstance } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import { AppError } from "../errors.js";
import { parseBody } from "../lib/validate.js";
import type { Services } from "../services.js";

const API = "https://commons.wikimedia.org/w/api.php";
const WIKIPEDIA = "https://en.wikipedia.org/w/api.php";
/** Where Commons serves files and their renderings. */
const FILE_HOSTS = ["https://upload.wikimedia.org/", "https://thumb.wikimedia.org/"];
const fromCommons = (url: string) => FILE_HOSTS.some((h) => url.startsWith(h));
/** Wikimedia asks every client to name itself (https://meta.wikimedia.org/wiki/User-Agent_policy). */
const USER_AGENT = "qalamly/1.0 (https://qalamly.uz; PowerPoint add-in)";
/** Width the pictures are fetched at: sharp on a full-width slide, small enough to send. */
export const IMAGE_WIDTH = 1600;
const PREVIEW_WIDTH = 360;
const MAX_BYTES = 8 * 1024 * 1024;
const RESULTS = 8;
const CACHE_MS = 60 * 60_000;
const CACHE_SIZE = 500;

export interface CommonsImage {
  /** The file's page title, e.g. "File:Registan square.jpg". */
  id: string;
  title: string;
  /** The picture at IMAGE_WIDTH (or smaller when the original is smaller). */
  url: string;
  preview: string;
  width: number;
  height: number;
  author: string;
  license: string;
  /** The file's page on Commons, for the credit. */
  page: string;
}

interface ImageInfo {
  url?: string;
  thumburl?: string;
  thumbwidth?: number;
  thumbheight?: number;
  width?: number;
  height?: number;
  mime?: string;
  descriptionurl?: string;
  extmetadata?: Record<string, { value?: unknown } | undefined>;
}

const strip = (html: unknown) => String(html ?? "")
  .replace(/<[^>]*>/g, "")
  .replace(/&amp;/g, "&").replace(/&quot;/g, "\"").replace(/&#0?39;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&nbsp;/g, " ")
  .replace(/\s+/g, " ")
  .trim();

/** A thumbnail URL at another width: Commons thumbnails carry the width in the file name ("/1600px-…"). */
export const atWidth = (thumb: string, width: number) => thumb.replace(/\/(\d+)px-([^/]+)$/, `/${width}px-$2`);

/** Commons' answer as pictures: JPEG and PNG photos and drawings big enough for a slide, landscape first. */
export function pickImages(data: unknown): CommonsImage[] {
  const pages = (data as { query?: { pages?: Record<string, { title?: string; index?: number; imageinfo?: ImageInfo[] }> } })?.query?.pages ?? {};
  const out: (CommonsImage & { index: number })[] = [];
  for (const p of Object.values(pages)) {
    const info = p.imageinfo?.[0];
    if (!info || !p.title || !/^image\/(jpeg|png|svg\+xml)$/.test(info.mime ?? "")) continue;
    // A drawing is used through its PNG rendering only.
    if (info.mime === "image/svg+xml" && !info.thumburl) continue;
    const width = info.thumbwidth ?? info.width ?? 0;
    const height = info.thumbheight ?? info.height ?? 0;
    // Commons adds tracking parameters to its links: the bare file address is the same picture.
    const url = (info.thumburl ?? info.url)?.split("?")[0];
    if (!url || !fromCommons(url) || width < 640 || height < 360) continue;
    const meta = info.extmetadata ?? {};
    out.push({
      id: p.title,
      title: strip(meta.ObjectName?.value) || p.title.replace(/^File:/, "").replace(/\.[a-z]+$/i, ""),
      url,
      preview: atWidth(url, PREVIEW_WIDTH),
      width,
      height,
      author: strip(meta.Artist?.value).slice(0, 120) || "Wikimedia Commons",
      license: strip(meta.LicenseShortName?.value).slice(0, 60) || "",
      page: info.descriptionurl ?? `https://commons.wikimedia.org/wiki/${encodeURIComponent(p.title)}`,
      index: p.index ?? 99,
    });
  }
  // Commons' own order, landscape pictures (which fill slides best) ahead of portrait ones.
  return out
    .sort((a, b) => Number(b.width >= b.height) - Number(a.width >= a.height) || a.index - b.index)
    .slice(0, RESULTS)
    .map(({ index: _index, ...img }) => img);
}

const INFO = { prop: "imageinfo", iiprop: "url|size|mime|extmetadata", iiurlwidth: String(IMAGE_WIDTH), iiextmetadatafilter: "Artist|LicenseShortName|ObjectName" };

async function getJson(fetchImpl: typeof fetch, url: string, params: Record<string, string>): Promise<Record<string, unknown>> {
  const res = await fetchImpl(`${url}?${new URLSearchParams({ action: "query", format: "json", formatversion: "1", ...params })}`, {
    headers: { "user-agent": USER_AGENT, accept: "application/json" }, signal: AbortSignal.timeout(15_000),
  });
  if (!res.ok) throw new Error(`${url} ${res.status}`);
  const data = (await res.json()) as Record<string, unknown>;
  // MediaWiki reports errors (search too busy, bad request) with a 200.
  if (data.error) throw new Error(`${url} ${(data.error as { code?: string }).code ?? "error"}`);
  return data;
}

/**
 * Pictures for a query: Commons' own search first. Its search turns anonymous callers away when busy;
 * then the lead pictures of the matching Wikipedia articles, looked up on Commons by file name (no
 * search there), which are usually the very pictures that explain the subject.
 */
export async function searchImages(fetchImpl: typeof fetch, q: string): Promise<CommonsImage[]> {
  try {
    return pickImages(await getJson(fetchImpl, API, { generator: "search", gsrsearch: q, gsrnamespace: "6", gsrlimit: "24", ...INFO }));
  } catch {
    const wiki = await getJson(fetchImpl, WIKIPEDIA, { generator: "search", gsrsearch: q, gsrlimit: "10", prop: "pageimages", piprop: "name" });
    const pages = Object.values((wiki.query as { pages?: Record<string, { index?: number; pageimage?: string }> } | undefined)?.pages ?? {})
      .filter((p) => p.pageimage)
      .sort((a, b) => (a.index ?? 99) - (b.index ?? 99));
    const order = new Map(pages.map((p, i) => [`File:${(p.pageimage as string).replace(/_/g, " ")}`, i]));
    if (!order.size) return [];
    const data = await getJson(fetchImpl, API, { titles: [...order.keys()].join("|"), ...INFO });
    const found = (data.query as { pages?: Record<string, { title?: string; index?: number }> } | undefined)?.pages ?? {};
    for (const p of Object.values(found)) p.index = order.get(p.title ?? "") ?? 99;
    return pickImages(data);
  }
}

const searchQuery = z.object({ q: z.string().trim().min(2).max(120) });
const imageQuery = z.object({ url: z.string().url().max(1000) });

export async function mediaRoutes(app: FastifyInstance, s: Services) {
  const cache = new Map<string, { at: number; images: CommonsImage[] }>();
  const LIMIT = { rateLimit: { max: 120, timeWindow: "1 minute" } };

  app.get("/media/images", { config: LIMIT }, async (req) => {
    await requireUser(s, req);
    const { q } = parseBody(searchQuery, req.query);
    const k = q.toLowerCase();
    const hit = cache.get(k);
    if (hit && Date.now() - hit.at < CACHE_MS) return { images: hit.images };

    let images: CommonsImage[];
    try {
      images = await searchImages(s.fetch, q);
    } catch (err) {
      req.log.warn({ err }, "picture search failed");
      throw new AppError("MEDIA_UNAVAILABLE", 502);
    }
    if (cache.size >= CACHE_SIZE) cache.delete(cache.keys().next().value as string);
    cache.set(k, { at: Date.now(), images });
    return { images };
  });

  app.get("/media/image", { config: LIMIT }, async (req, reply) => {
    await requireUser(s, req);
    const { url } = parseBody(imageQuery, req.query);
    if (!fromCommons(url)) throw new AppError("VALIDATION", 400, { details: "url" });
    let res: Response;
    try {
      res = await s.fetch(url, { headers: { "user-agent": USER_AGENT }, signal: AbortSignal.timeout(30_000) });
    } catch (err) {
      req.log.warn({ err }, "commons image failed");
      throw new AppError("MEDIA_UNAVAILABLE", 502);
    }
    const type = res.headers.get("content-type") ?? "";
    if (!res.ok || !/^image\/(jpeg|png)$/.test(type)) throw new AppError("MEDIA_UNAVAILABLE", 502);
    if (Number(res.headers.get("content-length") ?? 0) > MAX_BYTES) throw new AppError("MEDIA_UNAVAILABLE", 502);
    const bytes = Buffer.from(await res.arrayBuffer());
    if (bytes.length > MAX_BYTES) throw new AppError("MEDIA_UNAVAILABLE", 502);
    return reply.header("content-type", type).header("cache-control", "private, max-age=86400").send(bytes);
  });
}
