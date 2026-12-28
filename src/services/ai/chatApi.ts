// Chat with the qalamly backend (POST /ai/chat/stream). The answer arrives as server-sent
// events: "delta" pieces while it is written, then "done" (or "error"). An expired access
// token is refreshed once from the refresh cookie and the request is retried.

import { clientApp, clientEnvHeader, deviceId } from "../api/app";
import { getApiConfig } from "../api/config";
import { authService, getAccessToken } from "../auth/authService";
import type { Attachment } from "../../modules/chat/attachments";
import { readActions, type WordAction } from "../office/wordActions";
import { readExcelActions, type ExcelAction } from "../office/excelActions";
import type { WorkbookSnapshot } from "../office/excelWorkbook";

export class AiRequestError extends Error {
  constructor(
    /** Server error code (QUOTA_EXCEEDED, AI_BUSY, …), or UNAUTHORIZED / NETWORK / NOT_CONFIGURED. */
    public readonly code: string,
    /** Message from the server, already in the requested language. */
    public readonly serverMessage?: string,
  ) {
    super(code);
    this.name = "AiRequestError";
  }
}

export interface ChatTurn {
  role: "user" | "assistant";
  text: string;
  attachments?: Attachment[];
}

export interface ChatRequest {
  messages: ChatTurn[];
  /** The document: in Word, its numbered outline. */
  document?: string;
  selection?: string;
  /** In Word: the AI may propose document actions. */
  word?: boolean;
  /** In Excel: the workbook snapshot; the AI may change the workbook. */
  workbook?: WorkbookSnapshot;
  lang: string;
  signal?: AbortSignal;
  onDelta?: (text: string) => void;
}

export interface ChatReply {
  text: string;
  truncated: boolean;
  actions: WordAction[];
  /** Workbook actions (chat in Excel). */
  excelActions: ExcelAction[];
}

export async function errorOf(res: Response): Promise<AiRequestError> {
  const body = (await res.json().catch(() => null)) as { error?: { code?: unknown; message?: unknown } } | null;
  const code = typeof body?.error?.code === "string" ? body.error.code : `HTTP_${res.status}`;
  const message = typeof body?.error?.message === "string" ? body.error.message.slice(0, 300) : undefined;
  return new AiRequestError(code, message);
}

/** Read "event: x\ndata: {...}\n\n" blocks from a stream. */
async function* events(body: ReadableStream<Uint8Array>): AsyncGenerator<{ event: string; data: unknown }> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buf = "";
  for (;;) {
    const { done, value } = await reader.read();
    if (value) buf += decoder.decode(value, { stream: true });
    let end: number;
    while ((end = buf.indexOf("\n\n")) !== -1) {
      const block = buf.slice(0, end);
      buf = buf.slice(end + 2);
      let event = "message";
      let data = "";
      for (const line of block.split("\n")) {
        if (line.startsWith("event:")) event = line.slice(6).trim();
        else if (line.startsWith("data:")) data += line.slice(5).trim();
      }
      if (data) yield { event, data: JSON.parse(data) as unknown };
    }
    if (done) return;
  }
}

/**
 * POST to the AI backend with the access token. An expired token is refreshed once from the
 * refresh cookie and the request retried. Errors come out as AiRequestError.
 */
export async function aiPost(
  path: string,
  body: unknown,
  opts: { lang: string; signal?: AbortSignal; accept?: string },
  fetchImpl: typeof fetch = (...a) => fetch(...a),
): Promise<Response> {
  const config = getApiConfig();
  if (!config.ok) throw new AiRequestError("NOT_CONFIGURED");

  const send = (token: string | null) =>
    fetchImpl(`${config.baseUrl}${path}`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Accept: opts.accept ?? "application/json",
        "X-Lang": opts.lang,
        "X-Qalam-App": clientApp(),
        "X-Qalam-Client": clientEnvHeader(),
        "X-Qalam-Device": deviceId(),
        ...(token ? { Authorization: `Bearer ${token}` } : {}),
      },
      body: JSON.stringify(body),
      signal: opts.signal,
    });

  let res: Response;
  try {
    res = await send(getAccessToken());
    if (res.status === 401) {
      // The access token lives 15 minutes: get a new one from the refresh cookie, once.
      const user = await authService.restore(opts.lang);
      if (!user) throw new AiRequestError("UNAUTHORIZED");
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

/** Read a server-sent-event answer: delta pieces, then the done payload (returned) or an error (thrown). */
export async function readTextStream(res: Response, onText?: (text: string) => void): Promise<{ text: string; done: unknown }> {
  if (!res.body) throw new AiRequestError("NETWORK");
  let text = "";
  try {
    for await (const { event, data } of events(res.body)) {
      if (event === "delta") {
        const piece = (data as { text?: unknown }).text;
        if (typeof piece === "string") {
          text += piece;
          onText?.(text);
        }
      } else if (event === "done") {
        return { text, done: data };
      } else if (event === "error") {
        const e = (data as { error?: { code?: unknown; message?: unknown } }).error;
        throw new AiRequestError(typeof e?.code === "string" ? e.code : "AI_UNAVAILABLE", typeof e?.message === "string" ? e.message : undefined);
      }
    }
  } catch (err) {
    // The connection dropped mid-answer (Wi-Fi, a proxy, an antivirus): reading the body throws a
    // TypeError, which the user must see as a network problem, not as "something went wrong".
    if (err instanceof AiRequestError || (err instanceof DOMException && err.name === "AbortError")) throw err;
    if ((err as { name?: unknown } | null)?.name === "AbortError") throw err;
    throw new AiRequestError("NETWORK");
  }
  throw new AiRequestError("NETWORK"); // the stream ended without an answer
}

export async function streamChat(req: ChatRequest, fetchImpl: typeof fetch = (...a) => fetch(...a)): Promise<ChatReply> {
  const res = await aiPost(
    "/ai/chat/stream",
    {
      messages: req.messages,
      ...(req.document ? { document: req.document } : {}),
      ...(req.selection ? { selection: req.selection } : {}),
      ...(req.word ? { word: true } : {}),
      ...(req.workbook ? { workbook: req.workbook } : {}),
    },
    { lang: req.lang, signal: req.signal, accept: "text/event-stream" },
    fetchImpl,
  );
  const { text, done } = await readTextStream(res, req.onDelta);
  const d = done as { message?: { text?: unknown }; truncated?: unknown; actions?: unknown };
  return {
    text: typeof d.message?.text === "string" ? d.message.text : text,
    truncated: d.truncated === true,
    actions: req.workbook ? [] : readActions(d.actions),
    excelActions: req.workbook ? readExcelActions(d.actions) : [],
  };
}
