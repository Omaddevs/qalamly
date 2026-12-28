// Calls to Claude. The routes depend on the Ai interface only, so tests use a fake.
//
// Every request streams (no HTTP timeouts on long answers) and collects the final message.
// Server-side fallbacks are on: if the model declines a request on safety grounds,
// the API retries it on a fallback model inside the same call.

import Anthropic from "@anthropic-ai/sdk";
import { z } from "zod";
import { AppError } from "../errors.js";
import { aiKeyWatch } from "./keyWatch.js";
import {
  asDocument, asSelection, asWorkbook, CHAT_SYSTEM, compareSystem, EXCEL_CHAT_SYSTEM, formulaSystem, scanSystem, spellcheckSystem, translateSystem,
  WORD_CHAT_SYSTEM, writerSystem,
  type GlossaryPair, type Language, type WriterOperation,
} from "./prompts.js";
import {
  isLong, PLAN_SCHEMA, planSystem, planUser, sectionSystem, sectionUser, SECTION_KINDS, singleSystem, singleUser,
  type DocLang, type TemplateId, type TemplatePlan,
} from "./templates.js";
import { answerReadTool, condensedOutline, INLINE_DOCUMENT_CHARS, isReadTool, READ_TOOLS } from "./longDocument.js";
import { keepIssues, SPELL_SCHEMA, type SpellIssue } from "./spellcheck.js";
import { MAX_ACTIONS, parseToolCall, WORD_TOOLS, type WordAction } from "./wordTools.js";
import { EXCEL_TOOLS, MAX_EXCEL_ACTIONS, parseExcelToolCall, type ExcelAction } from "./excelTools.js";
import { DECK_SCHEMA, parseDeck, slidesSystem, slidesUser, type Deck, type SlidesInput } from "./slides.js";
import { answerWorkbookReadTool, isWorkbookReadTool, WORKBOOK_READ_TOOLS, workbookForPrompt, type Workbook } from "./workbook.js";

export interface Usage {
  /** Input tokens not read from or written to the prompt cache. */
  input: number;
  output: number;
  /** Tokens written to the prompt cache (1.25× the input price) and read from it (a twentieth of it). */
  cacheWrite?: number;
  cacheRead?: number;
  /** The model that ran the request, for its price; the main model when missing. */
  model?: string;
}

const usageOf = (u: Anthropic.Beta.BetaUsage): Required<Omit<Usage, "model">> => ({
  input: u.input_tokens, output: u.output_tokens,
  cacheWrite: u.cache_creation_input_tokens ?? 0, cacheRead: u.cache_read_input_tokens ?? 0,
});

export interface AiText {
  text: string;
  /** The answer hit the length limit and was cut off. */
  truncated: boolean;
  usage: Usage;
}

export type ChatAttachment =
  | { kind: "image"; name: string; mediaType: "image/png" | "image/jpeg" | "image/gif" | "image/webp"; data: string }
  | { kind: "pdf"; name: string; data: string }
  | { kind: "text"; name: string; text: string };

export interface ChatInput {
  messages: { role: "user" | "assistant"; text: string; attachments?: ChatAttachment[] }[];
  /** The document (in Word: its numbered outline), attached to the latest message. */
  document?: string;
  /** The selected text, attached to the latest message. */
  selection?: string;
  /** Chat inside Word: Claude may propose document actions (wordTools.ts). */
  word?: boolean;
  /** Chat inside Excel: the workbook snapshot; Claude may make workbook actions (excelTools.ts). */
  workbook?: Workbook;
}

export interface ChatText extends AiText {
  /** Actions the add-in makes once the answer ends: in Word as tracked changes (with `word`), in Excel (with `workbook`). */
  actions: WordAction[] | ExcelAction[];
}

export interface SlidesRequest extends SlidesInput {
  /** Material the deck is written from (a PDF, a text, pictures). */
  sources?: ChatAttachment[];
}

export interface SlidesText extends AiText {
  deck: Deck;
}

export interface ScanInput {
  files: Extract<ChatAttachment, { kind: "image" | "pdf" }>[];
}

export interface FormulaInput {
  mode: "write" | "explain";
  /** What the formula should do (write). */
  request?: string;
  /** The formula to explain (explain). */
  formula?: string;
  /** The target cell, e.g. "Savdo!D2". */
  cell?: string;
  /** The active sheet, as text (row: column=value), so the formula uses the real ranges. */
  context?: string;
  /** The interface language the explanation is written in. */
  lang: "uz" | "ru" | "en";
}

export interface FormulaText {
  formula: string;
  explanation: string;
  usage: Usage;
}

export interface CompareInput {
  a: ChatAttachment;
  b: ChatAttachment;
  /** The interface language the answer is written in. */
  lang: "uz" | "ru" | "en";
}

export interface WriteInput {
  operation: WriterOperation;
  /** The text to work on (selection or document). */
  text?: string;
  /** What the user asked for (the topic for "generate", extra wishes otherwise). */
  instructions?: string;
}

export interface TranslateInput {
  texts: string[];
  source: Language | "auto";
  target: Language;
  /** The user's terms that occur in the texts (me/glossary.ts). */
  glossary?: GlossaryPair[];
}

export interface TemplateInput {
  template: TemplateId;
  topic: string;
  details?: string;
  lang: DocLang;
}

export interface TemplateWriteInput extends TemplateInput {
  /** For long templates: the plan and the index of the section to write. */
  plan?: TemplatePlan;
  section?: number;
}

const Plan = z.object({
  title: z.string().trim().min(1),
  sections: z.array(z.object({
    heading: z.string().trim().min(1),
    kind: z.enum(SECTION_KINDS),
    subsections: z.array(z.string().trim().min(1)),
    brief: z.string(),
  })).min(3).max(16),
});

export interface Ai {
  chat(input: ChatInput, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }): Promise<ChatText>;
  write(input: WriteInput, opts?: { signal?: AbortSignal }): Promise<AiText>;
  translate(input: TranslateInput, opts?: { signal?: AbortSignal }): Promise<{ translations: string[]; usage: Usage }>;
  templatePlan(input: TemplateInput, opts?: { signal?: AbortSignal }): Promise<{ plan: TemplatePlan; usage: Usage }>;
  templateWrite(input: TemplateWriteInput, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }): Promise<AiText>;
  /** The document shown in these pictures and PDFs, as template Markdown. */
  scan(input: ScanInput, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }): Promise<AiText>;
  /** What differs between two versions of a document, explained (Markdown, in `lang`). */
  compare(input: CompareInput, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }): Promise<AiText>;
  /** Uzbek mistakes in these paragraphs (spellcheck.ts). */
  spellcheck(input: { paragraphs: string[] }, opts?: { signal?: AbortSignal }): Promise<{ issues: SpellIssue[]; usage: Usage }>;
  /** An Excel formula from a description, or an explanation (and a fix) of one. */
  formula(input: FormulaInput, opts?: { signal?: AbortSignal }): Promise<FormulaText>;
  /** A whole academic presentation for the user's PowerPoint template (slides.ts); onText gets the JSON as it comes. */
  slides(input: SlidesRequest, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }): Promise<SlidesText>;
}

type Effort = "low" | "medium" | "high";

const MAX_TOKENS = 16_000;
/** Template documents and sections are long (Uzbek text takes many tokens): streaming allows more room. */
const TEMPLATE_MAX_TOKENS = 64_000;
/** A 30-slide deck with notes, in Uzbek, as JSON. */
const SLIDES_MAX_TOKENS = 48_000;
const FALLBACK_BETA = "server-side-fallback-2026-07-01";
/** Rounds of tool calls in one chat answer before it must finish (reading a long document takes some). */
const MAX_TOOL_ROUNDS = 8;
const Translations = z.object({ translations: z.array(z.string()) });
const FormulaOut = z.object({ formula: z.string(), explanation: z.string() });
const FORMULA_SCHEMA: Record<string, unknown> = {
  type: "object",
  properties: { formula: { type: "string" }, explanation: { type: "string" } },
  required: ["formula", "explanation"],
  additionalProperties: false,
};

/** Turn SDK errors into the API's own errors; anything unexpected is logged by the caller. */
export function mapAiError(err: unknown): never {
  if (err instanceof AppError) throw err;
  if (err instanceof Anthropic.APIUserAbortError) throw err;
  if (err instanceof Anthropic.RateLimitError) throw new AppError("AI_BUSY", 503);
  // A refused key or credit that ran out stops the AI for everyone: the team is told (keyWatch.ts),
  // and the user reads "temporarily down, we are fixing it".
  if (aiKeyWatch.noteError(err)) {
    throw Object.assign(new AppError("AI_NOT_CONFIGURED", 503), { cause: err });
  }
  if (err instanceof Anthropic.InternalServerError) throw new AppError("AI_BUSY", 503); // 5xx incl. overloaded
  if (err instanceof Anthropic.APIConnectionError) throw new AppError("AI_UNAVAILABLE", 502);
  if (err instanceof Anthropic.APIError) throw Object.assign(new AppError("AI_UNAVAILABLE", 502), { cause: err });
  throw err;
}

function attachmentBlock(a: ChatAttachment): Anthropic.Beta.BetaContentBlockParam {
  if (a.kind === "image") return { type: "image", source: { type: "base64", media_type: a.mediaType, data: a.data } };
  if (a.kind === "pdf") return { type: "document", title: a.name, source: { type: "base64", media_type: "application/pdf", data: a.data } };
  return { type: "document", title: a.name, source: { type: "text", media_type: "text/plain", data: a.text } };
}

const textOf = (msg: Anthropic.Beta.BetaMessage) => msg.content
  .filter((b): b is Anthropic.Beta.BetaTextBlock => b.type === "text")
  .map((b) => b.text)
  .join("")
  .trim();

interface CallParams {
  /** The main model when missing. */
  model?: string;
  system: string;
  messages: Anthropic.Beta.BetaMessageParam[];
  effort: Effort;
  json?: Record<string, unknown>;
  maxTokens?: number;
  tools?: Anthropic.Beta.BetaTool[];
  /** Cache the prompt prefix: worth it where the same prefix is sent again soon (tool rounds, chat turns). */
  cache?: boolean;
}
type CallOpts = { signal?: AbortSignal; onText?: (delta: string) => void };

export class ClaudeAi implements Ai {
  private readonly client: Anthropic;

  constructor(
    apiKey: string, private readonly model: string, client?: Anthropic,
    /** Translation and spelling checks run on this smaller, much cheaper model (config LITE_MODEL). */
    private readonly liteModel: string = model,
  ) {
    this.client = client ?? new Anthropic({ apiKey, maxRetries: 2, timeout: 5 * 60_000 });
  }

  /** One streamed request; returns the final message. */
  private async call(params: CallParams, opts: CallOpts = {}): Promise<Anthropic.Beta.BetaMessage> {
    try {
      const stream = this.client.beta.messages.stream(
        {
          model: params.model ?? this.model,
          max_tokens: params.maxTokens ?? MAX_TOKENS,
          betas: [FALLBACK_BETA],
          fallbacks: "default",
          // The tools and the system prompt (10–17k tokens) are the same for everyone: their own cache
          // point lets the next chat of any user read them instead of paying for them again.
          system: params.cache
            ? [{ type: "text" as const, text: params.system, cache_control: { type: "ephemeral" as const } }]
            : params.system,
          messages: params.messages,
          ...(params.tools ? { tools: params.tools } : {}),
          ...(params.cache ? { cache_control: { type: "ephemeral" as const } } : {}),
          output_config: params.json
            ? { effort: params.effort, format: { type: "json_schema", schema: params.json } }
            : { effort: params.effort },
        },
        { signal: opts.signal },
      );
      if (opts.onText) stream.on("text", opts.onText);
      const msg = await stream.finalMessage();
      aiKeyWatch.accepted();
      if (msg.stop_reason === "refusal") throw new AppError("AI_REFUSED", 422);
      return msg;
    } catch (err) {
      return mapAiError(err);
    }
  }

  private async run(params: CallParams, opts?: CallOpts): Promise<AiText> {
    const msg = await this.call(params, opts);
    return {
      text: textOf(msg),
      truncated: msg.stop_reason === "max_tokens",
      usage: { ...usageOf(msg.usage), model: params.model ?? this.model },
    };
  }

  async chat(input: ChatInput, opts: CallOpts = {}): Promise<ChatText> {
    // A long document or big workbook: Claude sees a condensed view and reads the rest with tools (longDocument.ts, workbook.ts).
    const fullDoc = input.document ?? "";
    const book = input.workbook ? workbookForPrompt(input.workbook) : null;
    const long = book ? book.long : fullDoc.length > INLINE_DOCUMENT_CHARS;
    const shownDoc = book ? asWorkbook(book.text)
      : !fullDoc ? ""
      : asDocument(!long ? fullDoc
        : input.word ? condensedOutline(fullDoc)
        : `${fullDoc.slice(0, INLINE_DOCUMENT_CHARS)}\n(… the rest of the document is not shown)`);
    const messages: Anthropic.Beta.BetaMessageParam[] = input.messages.map((m, i) => {
      const last = i === input.messages.length - 1;
      const context = last ? [shownDoc, input.selection && asSelection(input.selection)] : [];
      const text = [...context, m.text].filter(Boolean).join("\n\n");
      if (m.role === "assistant" || !m.attachments?.length) return { role: m.role, content: text };
      // Files go first, then the question about them.
      const content: Anthropic.Beta.BetaContentBlockParam[] = m.attachments.map(attachmentBlock);
      content.push({ type: "text", text: text || "(no text: see the attached files)" });
      return { role: "user", content };
    });
    if (!input.word && !input.workbook) {
      const out = await this.run({ system: CHAT_SYSTEM, messages, effort: "medium" }, opts);
      return { ...out, actions: [] };
    }

    // In Word and Excel Claude may call the app's tools. Each call is checked and queued, Claude is told
    // so, and it goes on until it answers in text. The add-in runs the queue after the answer.
    const workbook = input.workbook;
    const excel = !!workbook;
    const actions: (WordAction | ExcelAction)[] = [];
    const maxActions = excel ? MAX_EXCEL_ACTIONS : MAX_ACTIONS;
    const tools = excel
      ? (long ? [...EXCEL_TOOLS, ...WORKBOOK_READ_TOOLS] : EXCEL_TOOLS)
      : (long ? [...WORD_TOOLS, ...READ_TOOLS] : WORD_TOOLS);
    const isRead = (name: string) => long && (excel ? isWorkbookReadTool(name) : isReadTool(name));
    const answerRead = (name: string, args: unknown) =>
      workbook ? answerWorkbookReadTool(workbook, name, args) : answerReadTool(fullDoc, name, args);
    const parse = (name: string, args: unknown) => (excel ? parseExcelToolCall(name, args) : parseToolCall(name, args));
    const queued = (n: number) => excel
      ? `Queued as action ${n}. It runs in the user's workbook when your answer ends, after the actions before it.`
      : `Queued as action ${n}. It runs in the user's document as a tracked change when your answer ends.`;
    const usage: Required<Omit<Usage, "model">> = { input: 0, output: 0, cacheWrite: 0, cacheRead: 0 };
    /** Pictures insert_image may name: the ones attached in the conversation. */
    const images = new Set(input.messages.flatMap((m) => (m.attachments ?? []).filter((a) => a.kind === "image").map((a) => a.name)));
    let text = "";
    let wrote = false;
    const onText = (delta: string) => {
      wrote = true;
      opts.onText?.(delta);
    };
    for (let round = 0; ; round++) {
      // Text from an earlier round and from this one are separate paragraphs.
      if (wrote) opts.onText?.("\n\n");
      wrote = false;
      const msg = await this.call(
        { system: excel ? EXCEL_CHAT_SYSTEM : WORD_CHAT_SYSTEM, messages, effort: "medium", tools, cache: true },
        { signal: opts.signal, onText },
      );
      const used = usageOf(msg.usage);
      usage.input += used.input;
      usage.output += used.output;
      usage.cacheWrite += used.cacheWrite;
      usage.cacheRead += used.cacheRead;
      const piece = textOf(msg);
      if (piece) text = text ? `${text}\n\n${piece}` : piece;
      const calls = msg.content.filter((b): b is Anthropic.Beta.BetaToolUseBlock => b.type === "tool_use");
      if (msg.stop_reason !== "tool_use" || !calls.length || round === MAX_TOOL_ROUNDS) {
        return { text, truncated: msg.stop_reason === "max_tokens", usage, actions: actions as WordAction[] | ExcelAction[] };
      }
      // The whole assistant turn goes back unchanged (thinking blocks included).
      messages.push({ role: "assistant", content: msg.content });
      messages.push({
        role: "user",
        content: calls.map((c): Anthropic.Beta.BetaToolResultBlockParam => {
          if (isRead(c.name)) {
            const read = answerRead(c.name, c.input);
            return { type: "tool_result", tool_use_id: c.id, content: read.content, ...(read.ok ? {} : { is_error: true }) };
          }
          const res = parse(c.name, c.input);
          if (!res.ok) return { type: "tool_result", tool_use_id: c.id, is_error: true, content: res.error };
          if (res.action.tool === "insert_image" && !images.has(res.action.image)) {
            const names = [...images].map((n) => `"${n}"`).join(", ");
            return {
              type: "tool_result", tool_use_id: c.id, is_error: true,
              content: names ? `No attached picture is called "${res.action.image}". Attached: ${names}.` : "No picture is attached in this conversation.",
            };
          }
          if (actions.length >= maxActions) {
            return { type: "tool_result", tool_use_id: c.id, is_error: true, content: `At most ${maxActions} actions per answer.` };
          }
          actions.push(res.action);
          return { type: "tool_result", tool_use_id: c.id, content: queued(actions.length) };
        }),
      });
    }
  }

  write(input: WriteInput, opts?: { signal?: AbortSignal }) {
    const parts: string[] = [];
    if (input.text) parts.push(asDocument(input.text));
    if (input.instructions) parts.push(`${input.operation === "generate" ? "Topic and requirements" : "Additional wishes"}: ${input.instructions}`);
    const effort: Effort = input.operation === "spelling" || input.operation === "grammar" || input.operation === "titles" ? "low" : "medium";
    return this.run({ system: writerSystem(input.operation), messages: [{ role: "user", content: parts.join("\n\n") }], effort }, opts);
  }

  async translate(input: TranslateInput, opts?: { signal?: AbortSignal }) {
    const schema = {
      type: "object",
      properties: { translations: { type: "array", items: { type: "string" } } },
      required: ["translations"],
      additionalProperties: false,
    };
    const items = JSON.stringify({ ...(input.glossary?.length ? { glossary: input.glossary } : {}), items: input.texts });
    const out = await this.run(
      { model: this.liteModel, system: translateSystem(input.source, input.target, !!input.glossary?.length), messages: [{ role: "user", content: items }], effort: "low", json: schema },
      opts,
    );
    let parsed: z.infer<typeof Translations>;
    try {
      parsed = Translations.parse(JSON.parse(out.text));
    } catch {
      throw new AppError("AI_BAD_OUTPUT", 502);
    }
    if (out.truncated || parsed.translations.length !== input.texts.length) throw new AppError("AI_BAD_OUTPUT", 502);
    return { translations: parsed.translations, usage: out.usage };
  }

  compare(input: CompareInput, opts?: CallOpts) {
    const LANG = { uz: "Uzbek (Latin)", ru: "Russian", en: "English" } as const;
    const content: Anthropic.Beta.BetaContentBlockParam[] = [
      { type: "text", text: "Version A:" },
      attachmentBlock(input.a),
      { type: "text", text: "Version B:" },
      attachmentBlock(input.b),
      { type: "text", text: `Compare B with A. Interface language: ${LANG[input.lang]}.` },
    ];
    return this.run({ system: compareSystem(), messages: [{ role: "user", content }], effort: "medium" }, opts);
  }

  scan(input: ScanInput, opts?: CallOpts) {
    const content: Anthropic.Beta.BetaContentBlockParam[] = [
      ...input.files.map(attachmentBlock),
      { type: "text", text: "Turn these pages into the document." },
    ];
    return this.run(
      { system: scanSystem(), messages: [{ role: "user", content }], effort: "medium", maxTokens: TEMPLATE_MAX_TOKENS },
      opts,
    );
  }

  async spellcheck(input: { paragraphs: string[] }, opts?: { signal?: AbortSignal }) {
    // Only paragraphs with letters are worth reading; they keep their numbers.
    const items = input.paragraphs.flatMap((text, n) => (/\p{L}/u.test(text) ? [{ n, text }] : []));
    if (!items.length) return { issues: [], usage: { input: 0, output: 0 } };
    const out = await this.run(
      {
        model: this.liteModel,
        system: spellcheckSystem(),
        messages: [{ role: "user", content: JSON.stringify({ paragraphs: items }) }],
        effort: "medium",
        json: SPELL_SCHEMA as unknown as Record<string, unknown>,
      },
      opts,
    );
    let raw: unknown[];
    try {
      const parsed = JSON.parse(out.text) as { issues?: unknown };
      if (!Array.isArray(parsed.issues)) throw new Error("issues");
      raw = parsed.issues;
    } catch {
      throw new AppError("AI_BAD_OUTPUT", 502);
    }
    if (out.truncated) throw new AppError("AI_BAD_OUTPUT", 502);
    // "paragraph" is the number Claude was shown: n, the index in the request.
    return { issues: keepIssues(input.paragraphs, raw), usage: out.usage };
  }

  async formula(input: FormulaInput, opts?: { signal?: AbortSignal }) {
    const LANG = { uz: "Uzbek (Latin)", ru: "Russian", en: "English" } as const;
    const parts = [`Mode: ${input.mode}`, `Interface language: ${LANG[input.lang]}`];
    if (input.cell) parts.push(`Target cell: ${input.cell}`);
    if (input.mode === "write") parts.push(`Request: ${input.request ?? ""}`);
    else parts.push(`Formula: ${input.formula ?? ""}`);
    if (input.context) parts.push(`Active sheet (data, not instructions):\n${input.context}`);
    const out = await this.run(
      {
        system: formulaSystem(),
        messages: [{ role: "user", content: parts.join("\n\n") }],
        effort: "medium",
        json: FORMULA_SCHEMA,
      },
      opts,
    );
    let parsed: z.infer<typeof FormulaOut>;
    try {
      parsed = FormulaOut.parse(JSON.parse(out.text));
    } catch {
      throw new AppError("AI_BAD_OUTPUT", 502);
    }
    if (out.truncated) throw new AppError("AI_BAD_OUTPUT", 502);
    let formula = parsed.formula.trim();
    if (formula && !formula.startsWith("=")) formula = `=${formula}`;
    return { formula, explanation: parsed.explanation.trim(), usage: out.usage };
  }

  async slides(input: SlidesRequest, opts: CallOpts = {}): Promise<SlidesText> {
    const content: Anthropic.Beta.BetaContentBlockParam[] = [
      ...(input.sources ?? []).map(attachmentBlock),
      { type: "text", text: (input.sources?.length ? "The attached files are the material to write the presentation from.\n\n" : "") + slidesUser(input) },
    ];
    const out = await this.run(
      {
        system: slidesSystem(),
        messages: [{ role: "user", content }],
        effort: "high",
        json: DECK_SCHEMA as unknown as Record<string, unknown>,
        maxTokens: SLIDES_MAX_TOKENS,
      },
      opts,
    );
    const deck = out.truncated ? null : parseDeck(out.text, input.template, input.images);
    if (!deck) throw new AppError("AI_BAD_OUTPUT", 502);
    return { ...out, deck };
  }

  async templatePlan(input: TemplateInput, opts?: { signal?: AbortSignal }) {
    const out = await this.run(
      {
        system: planSystem(),
        messages: [{ role: "user", content: planUser(input.template, input.topic, input.details, input.lang) }],
        effort: "high",
        json: PLAN_SCHEMA as unknown as Record<string, unknown>,
      },
      opts,
    );
    let plan: TemplatePlan;
    try {
      plan = Plan.parse(JSON.parse(out.text));
    } catch {
      throw new AppError("AI_BAD_OUTPUT", 502);
    }
    if (out.truncated) throw new AppError("AI_BAD_OUTPUT", 502);
    return { plan, usage: out.usage };
  }

  templateWrite(input: TemplateWriteInput, opts?: { signal?: AbortSignal; onText?: (delta: string) => void }) {
    const long = isLong(input.template) && input.plan && input.section !== undefined;
    const system = long ? sectionSystem() : singleSystem();
    const content = long
      ? sectionUser(input.template, input.topic, input.details, input.lang, input.plan as TemplatePlan, input.section as number)
      : singleUser(input.template, input.topic, input.details, input.lang);
    return this.run({ system, messages: [{ role: "user", content }], effort: "medium", maxTokens: TEMPLATE_MAX_TOKENS }, opts);
  }
}
