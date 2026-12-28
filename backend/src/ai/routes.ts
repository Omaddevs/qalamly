// AI endpoints. Each needs a signed-in user and takes the request's units from the allowance of
// the app it comes from (X-Qalam-App; an Excel workbook or a formula is always Excel): that app's
// subscription, else its free units today. They are given back if the AI fails through no fault
// of the user, and a request that cost us more than its units cover takes more (me/quota.ts). Sizes are capped here, so no
// request can ship a huge document to the model.
//
//   POST /ai/chat          { messages: [{ role, text }], document?, selection?, word? }
//                          → { message: { role, text }, truncated, actions }
//   POST /ai/chat/stream   same body → text/event-stream: delta* then done | error
//                          (word: true lets Claude propose Word actions, see wordTools.ts;
//                          workbook: {…} is an Excel snapshot and lets Claude change it, see excelTools.ts)
//   POST /ai/write         { operation, text?, instructions? }        → { text, truncated }
//   POST /translate        { texts: string[], source, target }        → { translations }
//   POST /ai/scan/stream   { files: (image | pdf)[] }                 → text/event-stream: delta* then done { text, truncated }
//   POST /ai/compare/stream { a, b: attachment, lang }                → text/event-stream: delta* then done { text, truncated }
//   POST /ai/spellcheck    { paragraphs: string[] }                   → { issues } (spellcheck.ts)
//   POST /ai/formula       { mode, request? | formula?, cell?, context?, lang } → { formula, explanation } (Excel)
//   POST /ai/slides/outline { topic, details?, lang, level, slides, images, author?, template, sources? } → { outline }
//   POST /ai/slides/stream { …the same, outline? }
//                          → text/event-stream: delta* (the deck's JSON) then done { deck } | error (PowerPoint, slides.ts)
//   POST /ai/slides/slide  { topic, details?, lang, level, images, template, deck, index, slide, instruction? } → { slide }
//   POST /ai/template/plan          { template, topic, details?, lang }  → { plan }   (long templates)
//   POST /ai/template/write/stream  { template, topic, details?, lang, plan?, section? }
//                                   → text/event-stream: delta* then done { text, truncated } | error

import { PassThrough } from "node:stream";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import { z } from "zod";
import { requireUser } from "../auth/guard.js";
import type { UserRow } from "../auth/users.js";
import { productOf, type DailyKind, type Product } from "../billing/products.js";
import { AppError, errorMessage, langOf } from "../errors.js";
import { parseBody } from "../lib/validate.js";
import { pickTerms } from "../me/glossary.js";
import { chatCost, compareCost, COST, scanCost, slidesCost, slidesOutlineCost, spellcheckCost, translateCost, type Ticket } from "../me/quota.js";
import type { Services } from "../services.js";
import { LANGUAGES, WRITER_OPERATIONS } from "./prompts.js";
import type { Ai, AiText, Usage } from "./service.js";
import { DOC_LANGS, isLong, SECTION_KINDS, TEMPLATE_IDS } from "./templates.js";
import { Workbook, workbookChars } from "./workbook.js";
import { Author, LEVELS, Outline, SLIDE_ROLES, SLIDES_LIMITS, TemplateDesc } from "./slides.js";

export const LIMITS = {
  chatMessages: 40,
  messageChars: 8_000,
  /** The whole outline of a Word document; long ones are shown to the AI in parts (longDocument.ts). */
  documentChars: 1_000_000,
  selectionChars: 20_000,
  writeChars: 30_000,
  instructionChars: 2_000,
  translateItems: 100,
  translateChars: 5_000,
  /** One spelling-check request: the add-in sends a long document in batches. */
  spellcheckItems: 200,
  spellcheckChars: 8_000,
  topicChars: 500,
  /** Files attached to chat messages. */
  attachments: 10,
  attachmentTextChars: 120_000,
  /** Base64 characters of all images and PDFs in one request (about 22 MB of files). */
  attachmentDataChars: 30_000_000,
  detailsChars: 3_000,
  formulaChars: 8_000,
  /** The active sheet sent with a formula request. */
  formulaContextChars: 30_000,
};

const BASE64 = /^[A-Za-z0-9+/]+={0,2}$/;
const attachment = z.discriminatedUnion("kind", [
  z.object({
    kind: z.literal("image"),
    name: z.string().trim().min(1).max(200),
    mediaType: z.enum(["image/png", "image/jpeg", "image/gif", "image/webp"]),
    data: z.string().min(1).regex(BASE64, "base64"),
  }),
  z.object({
    kind: z.literal("pdf"),
    name: z.string().trim().min(1).max(200),
    data: z.string().min(1).regex(BASE64, "base64"),
  }),
  z.object({
    kind: z.literal("text"),
    name: z.string().trim().min(1).max(200),
    text: z.string().min(1).max(LIMITS.attachmentTextChars),
  }),
]);

const chatBody = z.object({
  messages: z.array(z.object({
    role: z.enum(["user", "assistant"]),
    // A message may be only files: then the text can be empty.
    text: z.string().trim().max(LIMITS.messageChars),
    attachments: z.array(attachment).max(LIMITS.attachments).optional(),
  }).refine((m) => m.text.length > 0 || (m.role === "user" && !!m.attachments?.length), "text is required"))
    .min(1).max(LIMITS.chatMessages)
    .refine((m) => m.reduce((n, x) => n + (x.attachments?.length ?? 0), 0) <= LIMITS.attachments, `at most ${LIMITS.attachments} files in a conversation`)
    .refine((m) => m.reduce((n, x) => n + (x.attachments ?? []).reduce((k, a) => k + ("data" in a ? a.data.length : 0), 0), 0) <= LIMITS.attachmentDataChars, "files are too large")
    .refine((m) => m[0]?.role === "user" && m[m.length - 1]?.role === "user", "must start and end with a user message"),
  document: z.string().max(LIMITS.documentChars).optional(),
  selection: z.string().max(LIMITS.selectionChars).optional(),
  word: z.boolean().optional(),
  /** In Excel: the workbook snapshot (workbook.ts); Claude may change the workbook (excelTools.ts). */
  workbook: Workbook.optional(),
}).refine((b) => !(b.word && b.workbook), "word and workbook cannot both be given");

/** The app paying for a chat: a workbook is Excel, Word actions are Word, else the header's. */
const chatProduct = (req: FastifyRequest, body: z.infer<typeof chatBody>): Product =>
  body.workbook ? "excel" : body.word ? "word" : productOf(req);

/** A chat request's price: the workbook counts like a document of its size. */
const chatPrice = (body: z.infer<typeof chatBody>) =>
  chatCost({ ...body, workbookChars: body.workbook ? workbookChars(body.workbook) : 0 });

const writeBody = z.object({
  operation: z.enum(WRITER_OPERATIONS),
  text: z.string().max(LIMITS.writeChars).optional(),
  instructions: z.string().trim().max(LIMITS.instructionChars).optional(),
}).refine((b) => (b.operation === "generate" ? !!b.instructions : !!b.text?.trim()), {
  message: "generate needs instructions; other operations need text",
});

const translateBody = z.object({
  texts: z.array(z.string()).min(1).max(LIMITS.translateItems)
    .refine((t) => t.reduce((n, s) => n + s.length, 0) <= LIMITS.translateChars, `at most ${LIMITS.translateChars} characters in total`),
  source: z.enum([...LANGUAGES, "auto"]),
  target: z.enum(LANGUAGES),
});

const scanBody = z.object({
  files: z.array(attachment).min(1).max(LIMITS.attachments)
    .refine((f) => f.every((a) => a.kind !== "text"), "only images and PDFs")
    .refine((f) => f.reduce((n, a) => n + ("data" in a ? a.data.length : 0), 0) <= LIMITS.attachmentDataChars, "files are too large"),
});

const compareBody = z.object({
  a: attachment,
  b: attachment,
  lang: z.enum(["uz", "ru", "en"]),
}).refine((x) => [x.a, x.b].reduce((n, s) => n + ("data" in s ? s.data.length : 0), 0) <= LIMITS.attachmentDataChars, "files are too large");

const spellcheckBody = z.object({
  paragraphs: z.array(z.string()).min(1).max(LIMITS.spellcheckItems)
    .refine((t) => t.reduce((n, s) => n + s.length, 0) <= LIMITS.spellcheckChars, `at most ${LIMITS.spellcheckChars} characters in total`),
});

const formulaBody = z.object({
  mode: z.enum(["write", "explain"]),
  request: z.string().trim().max(LIMITS.instructionChars).optional(),
  formula: z.string().trim().max(LIMITS.formulaChars).optional(),
  cell: z.string().trim().max(300).optional(),
  context: z.string().max(LIMITS.formulaContextChars).optional(),
  lang: z.enum(["uz", "ru", "en"]),
}).refine((b) => (b.mode === "write" ? !!b.request : !!b.formula), { message: "write needs a request; explain needs a formula" });

/** Chat requests may carry files (base64): room for them and the conversation. */
const CHAT_BODY_LIMIT = 36 * 1024 * 1024;

const templateBase = {
  template: z.enum(TEMPLATE_IDS),
  topic: z.string().trim().min(2).max(LIMITS.topicChars),
  details: z.string().trim().max(LIMITS.detailsChars).optional(),
  lang: z.enum(DOC_LANGS),
};

const planShape = z.object({
  title: z.string().trim().min(1).max(500),
  sections: z.array(z.object({
    heading: z.string().trim().min(1).max(300),
    kind: z.enum(SECTION_KINDS),
    subsections: z.array(z.string().trim().min(1).max(300)).max(12),
    brief: z.string().max(1_000),
  })).min(1).max(16),
});

const templatePlanBody = z.object(templateBase)
  .refine((b) => isLong(b.template), { message: "this template is written in one request: use /ai/template/write/stream" });

const templateWriteBody = z.object({
  ...templateBase,
  plan: planShape.optional(),
  section: z.number().int().min(0).max(15).optional(),
}).refine(
  (b) => (isLong(b.template) ? !!b.plan && b.section !== undefined && b.section < b.plan.sections.length : b.plan === undefined),
  { message: "long templates need a plan and a section index inside it; short ones take neither" },
);

const slidesBody = z.object({
  topic: z.string().trim().min(2).max(LIMITS.topicChars),
  details: z.string().trim().max(LIMITS.detailsChars).optional(),
  lang: z.enum(DOC_LANGS),
  level: z.enum(LEVELS).default("bachelor"),
  slides: z.number().int().min(SLIDES_LIMITS.minSlides).max(SLIDES_LIMITS.maxSlides),
  images: z.boolean().default(true),
  author: Author.optional(),
  template: TemplateDesc,
  /** Material to write from: PDFs, texts, pictures (as chat attachments). */
  sources: z.array(attachment).max(5).optional()
    .refine((f) => !f || f.reduce((n, a) => n + ("data" in a ? a.data.length : 0), 0) <= LIMITS.attachmentDataChars, "files are too large"),
  /** The outline the person approved (POST /ai/slides/outline, then changed): the deck follows it. */
  outline: Outline.optional(),
});

const deckFill = z.object({
  slot: z.string().max(8),
  text: z.string().max(4_000).nullable(),
  table: z.object({ header: z.array(z.string().max(300)).max(8), rows: z.array(z.array(z.string().max(300)).max(8)).max(12) }).nullable(),
  image: z.string().max(200).nullable(),
});

const slideBody = z.object({
  topic: z.string().trim().min(2).max(LIMITS.topicChars),
  details: z.string().trim().max(LIMITS.detailsChars).optional(),
  lang: z.enum(DOC_LANGS),
  level: z.enum(LEVELS).default("bachelor"),
  images: z.boolean().default(true),
  template: TemplateDesc,
  deck: z.object({
    title: z.string().max(300),
    titles: z.array(z.string().max(300)).min(1).max(SLIDES_LIMITS.maxSlides),
  }),
  index: z.number().int().min(0).max(SLIDES_LIMITS.maxSlides - 1),
  slide: z.object({
    use: z.string().max(8),
    role: z.enum(SLIDE_ROLES),
    fills: z.array(deckFill).max(SLIDES_LIMITS.slotsPerSlide),
    notes: z.string().max(3_000),
  }),
  instruction: z.string().trim().max(LIMITS.instructionChars).optional(),
}).refine((b) => b.index < b.deck.titles.length, { message: "index is outside the deck" });

/** How often a streamed answer sends a keep-alive comment while the AI thinks. */
const HEARTBEAT_MS = 15_000;

/** Abort the AI call when the client goes away (closed pane, cancelled request) before the answer is sent. */
function abortOnClose(reply: FastifyReply): AbortSignal {
  const ctrl = new AbortController();
  reply.raw.once("close", () => {
    if (!reply.raw.writableFinished) ctrl.abort();
  });
  return ctrl.signal;
}

export async function aiRoutes(app: FastifyInstance, s: Services) {
  const AI_RATE_LIMIT = { rateLimit: { max: 30, timeWindow: "1 minute" } };

  /**
   * Units of a request that did not end well. The user gets them back when the AI failed, and when the
   * connection ended before any of the answer reached them: a dropped network or a stop both look like a
   * closed connection here, and either way they got nothing. Not when the AI declined, or when they
   * stopped an answer they were already reading: those tokens are paid for.
   */
  function giveBack(ticket: Ticket, err: unknown, signal: AbortSignal, gotSome = false) {
    const refused = err instanceof AppError && err.code === "AI_REFUSED";
    const stopped = signal.aborted;
    const paidFor = refused || stopped || (err instanceof AppError && err.code === "AI_BAD_OUTPUT");
    if (paidFor) s.quota.recordEstimate(ticket);
    if (!refused && !(stopped && gotSome)) s.quota.refund(ticket);
  }

  /** Authenticate, check the AI is there, take the request's units, run, record tokens. */
  async function metered<T extends { usage: Usage }>(
    req: FastifyRequest, cost: number, signal: AbortSignal, work: (ai: Ai, user: UserRow) => Promise<T>, product: Product = productOf(req),
    /** Translation and spelling checks: paid first from a subscription's characters of the day. */
    daily?: { kind: DailyKind; chars: number },
  ): Promise<T> {
    const user = await requireUser(s, req);
    if (!s.ai) throw new AppError("AI_NOT_CONFIGURED", 503);
    const ticket = s.quota.take(user, product, cost, daily);
    try {
      const out = await work(s.ai, user);
      s.quota.settle(ticket, out.usage);
      return out;
    } catch (err) {
      giveBack(ticket, err, signal);
      if (err instanceof AppError && err.cause) req.log.error({ err: err.cause }, "AI provider error");
      throw err;
    }
  }

  app.post("/ai/chat", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const body = parseBody(chatBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, chatPrice(body), signal, (ai) => ai.chat(body, { signal }), chatProduct(req, body));
    return { message: { role: "assistant", text: out.text }, truncated: out.truncated, actions: out.actions };
  });

  /** Answer as server-sent events: delta* while the text is written, then done (or error). */
  async function streamed<R extends AiText>(
    req: FastifyRequest,
    reply: FastifyReply,
    cost: number,
    work: (ai: Ai, signal: AbortSignal, onText: (text: string) => void) => Promise<R>,
    done: (res: R) => unknown,
    product: Product = productOf(req),
  ) {
    const user = await requireUser(s, req);
    if (!s.ai) throw new AppError("AI_NOT_CONFIGURED", 503);
    const ticket = s.quota.take(user, product, cost);

    const lang = langOf(req.headers);
    const signal = abortOnClose(reply);
    const out = new PassThrough();
    const send = (event: string, data: unknown) => {
      if (!out.writableEnded) out.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
    };
    // Antivirus web shields, office proxies and some mobile networks cut a connection that stays
    // silent for 30–60 s, and the first words of a long answer can take that long. A comment line
    // (ignored by the pane's parsers) now and then keeps it open; the first one goes out at once,
    // so nothing between holds the answer back until it is complete.
    out.write(": open\n\n");
    const heartbeat = setInterval(() => {
      if (!out.writableEnded) out.write(": ping\n\n");
    }, HEARTBEAT_MS);
    let gotSome = false;
    work(s.ai, signal, (text) => {
      if (signal.aborted) return;
      gotSome = true;
      send("delta", { text });
    })
      .then((res) => {
        s.quota.settle(ticket, res.usage);
        send("done", done(res));
      })
      .catch((err: unknown) => {
        giveBack(ticket, err, signal, gotSome);
        if (signal.aborted) return;
        const code = err instanceof AppError ? err.code : "INTERNAL";
        if (!(err instanceof AppError)) req.log.error({ err }, "AI stream failed");
        else if (err.cause) req.log.error({ err: err.cause }, "AI provider error");
        send("error", { error: { code, message: errorMessage(code, lang) } });
      })
      .finally(() => {
        clearInterval(heartbeat);
        out.end();
      });

    return reply
      .header("content-type", "text/event-stream; charset=utf-8")
      .header("cache-control", "no-cache, no-transform")
      .header("x-accel-buffering", "no")
      .send(out);
  }

  app.post("/ai/chat/stream", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const body = parseBody(chatBody, req.body);
    return streamed(req, reply, chatPrice(body), (ai, signal, onText) => ai.chat(body, { signal, onText }),
      (res) => ({ message: { role: "assistant", text: res.text }, truncated: res.truncated, actions: res.actions }), chatProduct(req, body));
  });

  // A presentation is PowerPoint's, whatever the header says.
  app.post("/ai/slides/outline", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const { outline: _ignored, ...body } = parseBody(slidesBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, slidesOutlineCost(body.sources), signal, (ai) => ai.slidesOutline(body, { signal }), "powerpoint");
    return { outline: out.outline };
  });

  app.post("/ai/slides/slide", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(slideBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, COST.slide, signal, (ai) => ai.slide(body, { signal }), "powerpoint");
    return { slide: out.slide };
  });

  app.post("/ai/slides/stream", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const parsed = parseBody(slidesBody, req.body);
    // With an outline the deck has as many slides as the outline has items.
    const body = parsed.outline ? { ...parsed, slides: parsed.outline.slides.length } : parsed;
    return streamed(req, reply, slidesCost(body.slides, body.sources), (ai, signal, onText) => ai.slides(body, { signal, onText }),
      (res) => ({ deck: res.deck }), "powerpoint");
  });

  app.post("/ai/template/plan", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(templatePlanBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, COST.templatePlan, signal, (ai) => ai.templatePlan(body, { signal }));
    return { plan: out.plan };
  });

  app.post("/ai/template/write/stream", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(templateWriteBody, req.body);
    return streamed(req, reply, COST.templateWrite, (ai, signal, onText) => ai.templateWrite(body, { signal, onText }),
      (res) => ({ text: res.text, truncated: res.truncated }));
  });

  app.post("/ai/write", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(writeBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, COST.write, signal, (ai) => ai.write(body, { signal }));
    return { text: out.text, truncated: out.truncated };
  });

  app.post("/ai/scan/stream", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const body = parseBody(scanBody, req.body);
    const files = body.files.filter((f): f is Exclude<typeof f, { kind: "text" }> => f.kind !== "text");
    return streamed(req, reply, scanCost(files), (ai, signal, onText) => ai.scan({ files }, { signal, onText }),
      (res) => ({ text: res.text, truncated: res.truncated }));
  });

  app.post("/ai/compare/stream", { config: AI_RATE_LIMIT, bodyLimit: CHAT_BODY_LIMIT }, async (req, reply) => {
    const body = parseBody(compareBody, req.body);
    return streamed(req, reply, compareCost([body.a, body.b]), (ai, signal, onText) => ai.compare(body, { signal, onText }),
      (res) => ({ text: res.text, truncated: res.truncated }));
  });

  app.post("/ai/spellcheck", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(spellcheckBody, req.body);
    if (!body.paragraphs.some((p) => /\p{L}/u.test(p))) {
      await requireUser(s, req);
      return { issues: [] };
    }
    const signal = abortOnClose(reply);
    const chars = body.paragraphs.reduce((n, p) => n + p.length, 0);
    const out = await metered(req, spellcheckCost(body.paragraphs), signal, (ai) => ai.spellcheck(body, { signal }), productOf(req),
      { kind: "spellcheck", chars });
    return { issues: out.issues };
  });

  app.post("/ai/formula", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(formulaBody, req.body);
    const signal = abortOnClose(reply);
    const out = await metered(req, COST.formula, signal, (ai) => ai.formula(body, { signal }), "excel");
    return { formula: out.formula, explanation: out.explanation };
  });

  app.post("/translate", { config: AI_RATE_LIMIT }, async (req, reply) => {
    const body = parseBody(translateBody, req.body);
    // Nothing to translate in empty items: keep them, send only the rest.
    const idx = body.texts.flatMap((t, i) => (t.trim() ? [i] : []));
    if (!idx.length) {
      await requireUser(s, req);
      return { translations: body.texts };
    }
    const signal = abortOnClose(reply);
    const texts = idx.map((i) => body.texts[i] as string);
    const chars = texts.reduce((n, t) => n + t.length, 0);
    const out = await metered(req, translateCost(texts), signal, (ai, user) => ai.translate(
      { ...body, texts, glossary: pickTerms(s.glossary.list(user.id), texts, body.source, body.target) }, { signal },
    ), productOf(req),
      { kind: "translate", chars });
    const translations = [...body.texts];
    idx.forEach((i, k) => (translations[i] = out.translations[k] as string));
    return { translations };
  });
}
