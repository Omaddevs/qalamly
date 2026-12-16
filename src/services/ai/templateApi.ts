// Writing documents from templates (backend: POST /ai/template/plan, /ai/template/write/stream).
// Long works come in two steps: the plan, then each of its sections; short documents in one go.

import { aiPost, AiRequestError, readTextStream } from "./chatApi";

export type DocLang = "uz" | "ru" | "en";
export type SectionKind = "annotation" | "intro" | "chapter" | "conclusion" | "references" | "glossary" | "appendix";

export interface PlanSection {
  heading: string;
  kind: SectionKind;
  subsections: string[];
  brief: string;
}

export interface TemplatePlan {
  title: string;
  sections: PlanSection[];
}

export interface TemplateRequest {
  template: string;
  topic: string;
  details?: string;
  /** Language the document is written in. */
  lang: DocLang;
  /** Interface language, for error messages. */
  uiLang: string;
  signal?: AbortSignal;
}

const body = (r: TemplateRequest) => ({
  template: r.template, topic: r.topic, lang: r.lang, ...(r.details?.trim() ? { details: r.details.trim() } : {}),
});

export async function planTemplate(r: TemplateRequest, fetchImpl?: typeof fetch): Promise<TemplatePlan> {
  const res = await aiPost("/ai/template/plan", body(r), { lang: r.uiLang, signal: r.signal }, fetchImpl);
  const data = (await res.json().catch(() => null)) as { plan?: TemplatePlan } | null;
  if (!data?.plan || !Array.isArray(data.plan.sections)) throw new AiRequestError("AI_BAD_OUTPUT");
  return data.plan;
}

/** Write one section of a planned work, or (without plan) the whole short document. */
export async function writeTemplate(
  r: TemplateRequest & { plan?: TemplatePlan; section?: number; onText?: (text: string) => void },
  fetchImpl?: typeof fetch,
): Promise<{ text: string; truncated: boolean }> {
  const payload = r.plan ? { ...body(r), plan: r.plan, section: r.section } : body(r);
  const res = await aiPost("/ai/template/write/stream", payload, { lang: r.uiLang, signal: r.signal, accept: "text/event-stream" }, fetchImpl);
  const { text, done } = await readTextStream(res, r.onText);
  const d = done as { text?: unknown; truncated?: unknown };
  return { text: typeof d.text === "string" ? d.text : text, truncated: d.truncated === true };
}
