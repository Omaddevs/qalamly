// Presentations (backend: POST /ai/slides/stream) and their pictures (GET /media/images, /media/image).
// The deck arrives as JSON written piece by piece: the add-in counts the slides as they come, so the
// person sees the work move, and gets the checked deck at the end.

import { clientApp, clientEnvHeader } from "../api/app";
import { getApiConfig } from "../api/config";
import { authService, getAccessToken } from "../auth/authService";
import type { Attachment } from "../../modules/chat/attachments";
import type { Deck, TemplateDesc } from "../office/slides/text";
import { aiPost, AiRequestError, errorOf, readTextStream } from "./chatApi";

export type DeckLang = "uz" | "ru" | "en";
export type Level = "school" | "college" | "bachelor" | "master" | "conference";

export interface SlidesRequest {
  topic: string;
  details?: string;
  lang: DeckLang;
  level: Level;
  slides: number;
  images: boolean;
  author?: { name?: string; institution?: string; supervisor?: string; city?: string };
  template: TemplateDesc;
  sources?: Attachment[];
  /** Interface language, for error messages. */
  uiLang: string;
  signal?: AbortSignal;
  /** Called as the answer grows, with the number of slides written so far and the titles seen. */
  onProgress?: (slides: number, titles: string[]) => void;
}

/** Slides and their titles in a deck's JSON that is still being written. */
export function progressOf(partial: string): { slides: number; titles: string[] } {
  const slides = (partial.match(/"use"\s*:/g) ?? []).length;
  // The first text of a slide is nearly always its title.
  const titles: string[] = [];
  const re = /"use"\s*:\s*"[^"]*"[\s\S]*?"text"\s*:\s*"((?:[^"\\]|\\.)*)"/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(partial))) {
    try {
      titles.push((JSON.parse(`"${m[1]}"`) as string).split("\n")[0]?.replace(/\*\*/g, "").trim() ?? "");
    } catch {
      // cut in the middle of an escape: the next piece completes it
    }
  }
  return { slides, titles };
}

export async function generateDeck(r: SlidesRequest, fetchImpl?: typeof fetch): Promise<Deck> {
  const author = Object.fromEntries(Object.entries(r.author ?? {}).filter(([, v]) => typeof v === "string" && v.trim()).map(([k, v]) => [k, (v as string).trim()]));
  const body = {
    topic: r.topic.trim(),
    ...(r.details?.trim() ? { details: r.details.trim() } : {}),
    lang: r.lang, level: r.level, slides: r.slides, images: r.images,
    ...(Object.keys(author).length ? { author } : {}),
    template: r.template,
    ...(r.sources?.length ? { sources: r.sources } : {}),
  };
  const res = await aiPost("/ai/slides/stream", body, { lang: r.uiLang, signal: r.signal, accept: "text/event-stream" }, fetchImpl);
  let seen = -1;
  let scanned = 0;
  const { done } = await readTextStream(res, (text) => {
    // The whole answer is scanned again each time: not more often than every few hundred characters.
    if (text.length - scanned < 300) return;
    scanned = text.length;
    const p = progressOf(text);
    if (p.titles.length !== seen) {
      seen = p.titles.length;
      r.onProgress?.(p.slides, p.titles);
    }
  });
  const deck = (done as { deck?: Deck }).deck;
  if (!deck || !Array.isArray(deck.slides) || !deck.slides.length) throw new AiRequestError("AI_BAD_OUTPUT");
  return deck;
}

// ── Pictures ─────────────────────────────────────────────────────────────────

export interface CommonsImage {
  id: string;
  title: string;
  url: string;
  preview: string;
  width: number;
  height: number;
  author: string;
  license: string;
  page: string;
}

/** A GET to the server with the user's session (refreshed once when it has expired). */
async function authedGet(path: string, lang: string, signal?: AbortSignal): Promise<Response> {
  const config = getApiConfig();
  if (!config.ok) throw new AiRequestError("NOT_CONFIGURED");
  const send = (token: string | null) => fetch(`${config.baseUrl}${path}`, {
    headers: {
      "X-Lang": lang, "X-Qalam-App": clientApp(), "X-Qalam-Client": clientEnvHeader(),
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
    },
    signal,
  });
  let res: Response;
  try {
    res = await send(getAccessToken());
    if (res.status === 401) {
      if (!(await authService.restore(lang))) throw new AiRequestError("UNAUTHORIZED");
      res = await send(getAccessToken());
    }
  } catch (err) {
    if (err instanceof AiRequestError || (err instanceof DOMException && err.name === "AbortError")) throw err;
    throw new AiRequestError("NETWORK");
  }
  if (res.status === 401) throw new AiRequestError("UNAUTHORIZED");
  if (!res.ok) throw await errorOf(res);
  return res;
}

/** Freely licensed pictures for a few English words (Wikimedia Commons). */
export async function searchImages(q: string, lang: string, signal?: AbortSignal): Promise<CommonsImage[]> {
  const res = await authedGet(`/media/images?q=${encodeURIComponent(q.trim().slice(0, 120))}`, lang, signal);
  const data = (await res.json().catch(() => null)) as { images?: CommonsImage[] } | null;
  return Array.isArray(data?.images) ? data.images : [];
}

/** A Commons picture's bytes, through the server. */
export async function fetchImage(url: string, lang: string, signal?: AbortSignal): Promise<Blob> {
  const res = await authedGet(`/media/image?url=${encodeURIComponent(url)}`, lang, signal);
  return res.blob();
}
