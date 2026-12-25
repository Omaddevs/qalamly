import type { FastifyInstance } from "fastify";
import { buildApp } from "../src/app.js";
import type { Ai, AiText, ChatInput, CompareInput, FormulaInput, ScanInput, SlidesRequest, TemplateInput, TemplateWriteInput, TranslateInput, WriteInput } from "../src/ai/service.js";
import { parseDeck } from "../src/ai/slides.js";
import { keepIssues } from "../src/ai/spellcheck.js";
import type { TemplatePlan } from "../src/ai/templates.js";
import type { WordAction } from "../src/ai/wordTools.js";
import { TelegramError, type TelegramApi, type TelegramUpdate } from "../src/auth/telegram.js";
import { loadConfig } from "../src/config.js";
import { openDb } from "../src/db.js";
import { makeServices, type Services } from "../src/services.js";

export class FakeAi implements Ai {
  calls: { kind: string; input: unknown }[] = [];
  fail: Error | null = null;
  reply = "Javob";

  private done(kind: string, input: unknown): AiText {
    this.calls.push({ kind, input });
    if (this.fail) throw this.fail;
    return { text: this.reply, truncated: false, usage: { input: 10, output: 5 } };
  }
  /** Word actions the next chat answer proposes. */
  actions: WordAction[] = [];
  async chat(input: ChatInput, opts?: { onText?: (d: string) => void }) {
    const out = this.done("chat", input);
    opts?.onText?.(out.text.slice(0, 2));
    opts?.onText?.(out.text.slice(2));
    return { ...out, actions: input.word ? this.actions : [] };
  }
  async write(input: WriteInput) {
    return this.done("write", input);
  }
  async translate(input: TranslateInput) {
    const out = this.done("translate", input);
    return { translations: input.texts.map((t) => `[${input.target}] ${t}`), usage: out.usage };
  }
  plan: TemplatePlan = {
    title: "Yurak",
    sections: [
      { heading: "KIRISH", kind: "intro", subsections: [], brief: "" },
      { heading: "I BOB. Nazariya", kind: "chapter", subsections: ["1.1. Tuzilishi"], brief: "" },
      { heading: "XULOSA", kind: "conclusion", subsections: [], brief: "" },
    ],
  };
  async templatePlan(input: TemplateInput) {
    const out = this.done("templatePlan", input);
    return { plan: this.plan, usage: out.usage };
  }
  async compare(input: CompareInput, opts?: { onText?: (d: string) => void }) {
    const out = this.done("compare", input);
    opts?.onText?.(out.text);
    return out;
  }
  async scan(input: ScanInput, opts?: { onText?: (d: string) => void }) {
    const out = this.done("scan", input);
    opts?.onText?.(out.text);
    return out;
  }
  /** Mistakes the next spelling check reports (before the server's own checks). */
  spellIssues: unknown[] = [];
  async spellcheck(input: { paragraphs: string[] }) {
    const out = this.done("spellcheck", input);
    return { issues: keepIssues(input.paragraphs, this.spellIssues), usage: out.usage };
  }
  /** The formula the next formula request returns. */
  formulaReply = "=SUM(B2:B10)";
  async formula(input: FormulaInput) {
    const out = this.done("formula", input);
    return { formula: this.formulaReply, explanation: out.text, usage: out.usage };
  }
  /** The JSON the next presentation request answers with. */
  deckJson = JSON.stringify({
    title: "Yurak",
    slides: [
      { use: "L1", role: "title", fills: [{ slot: "a1", text: "Yurak tuzilishi", table: null, image: null }], notes: "" },
      { use: "L2", role: "content", fills: [{ slot: "a1", text: "Kirish", table: null, image: null }, { slot: "b1", text: "- **Yurak** — markaziy aʼzo", table: null, image: null }], notes: "Kirish." },
    ],
  });
  async slides(input: SlidesRequest, opts?: { onText?: (d: string) => void }) {
    const out = this.done("slides", input);
    opts?.onText?.(this.deckJson);
    const deck = parseDeck(this.deckJson, input.template, input.images);
    if (!deck) throw new Error("bad deck");
    return { ...out, deck };
  }
  async templateWrite(input: TemplateWriteInput, opts?: { onText?: (d: string) => void }) {
    const out = this.done("templateWrite", input);
    opts?.onText?.(out.text);
    return out;
  }
}

export class FakeTelegram implements TelegramApi {
  username = "qalam_test_bot";
  sent: { chatId: string; text: string; markup?: unknown }[] = [];
  calls: { method: string; params: Record<string, unknown> }[] = [];
  /** What a file sent to the bot contains. */
  file: Buffer | null = null;
  /** Chats that blocked the bot. */
  gone = new Set<string>();
  async sendMessage(chatId: string, text: string, markup?: unknown) {
    return this.sent.push({ chatId, text, markup });
  }
  async call<T>(method: string, params: object): Promise<T> {
    const p = params as Record<string, unknown>;
    if (/^(copy|forward)Message$/.test(method) && this.gone.has(String(p.chat_id))) throw new TelegramError("Forbidden: bot was blocked by the user", 403);
    this.calls.push({ method, params: p });
    return undefined as T;
  }
  async download() {
    return this.file;
  }
  async getUpdates(): Promise<TelegramUpdate[]> {
    return [];
  }
}

export interface TestApp {
  app: FastifyInstance;
  s: Services;
  ai: FakeAi;
  tg: FakeTelegram;
  telegram: NonNullable<Awaited<ReturnType<typeof buildApp>>["telegram"]>;
}

export async function makeApp(env: Record<string, string> = {}): Promise<TestApp> {
  const config = loadConfig({
    NODE_ENV: "test",
    JWT_SECRET: "test-secret-test-secret-test-secret-123",
    FREE_WEEKLY_UNITS: "6",
    ...env,
  });
  const ai = new FakeAi();
  const tg = new FakeTelegram();
  const s = makeServices(config, openDb(":memory:"), { ai, telegram: tg });
  const { app, telegram } = await buildApp(s, { logger: false });
  return { app, s, ai, tg, telegram: telegram! };
}

/** The refresh cookie from a response, as a Cookie header value. */
export function refreshCookie(res: { cookies: { name: string; value: string }[] }): string {
  const c = res.cookies.find((x) => x.name === "qalam_rt");
  if (!c) throw new Error("no refresh cookie");
  return `qalam_rt=${c.value}`;
}

export async function register(app: FastifyInstance, login = "ali@example.com", password = "parol1234") {
  const res = await app.inject({ method: "POST", url: "/auth/register", payload: { login, password, name: "Ali" } });
  return { res, body: res.json() as { accessToken: string; user: { id: string } } };
}
