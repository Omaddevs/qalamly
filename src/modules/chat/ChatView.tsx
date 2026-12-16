import { useEffect, useRef, useState, type CSSProperties } from "react";
import { Body1, Button, makeStyles, mergeClasses, Tooltip } from "@fluentui/react-components";
import { Check, CircleNotch, Copy, FilePlus, MagicWand, ShieldCheck, SignIn, Stop, TextAa, Trash, WarningCircle } from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useBackend } from "../../hooks/useBackend";
import { useAuth } from "../../hooks/useAuth";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, type Problem } from "../../components/AiProblem";
import { AiRequestError, streamChat } from "../../services/ai/chatApi";
import { readDocumentOutline, readSelectionText } from "../../services/office/document";
import { applyWordActions, insertMarkdown, reviewAllChanges } from "../../services/office/wordActions";
import { applyExcelActions, undoExcelActions } from "../../services/office/excelActions";
import { readWorkbook, type WorkbookSnapshot } from "../../services/office/excelWorkbook";
import { ExcelActionsCard } from "./ExcelActionsCard";
import { copyRich } from "./clipboard";
import { ActionsCard } from "./ActionsCard";
import { MarkdownView } from "./MarkdownView";
import { ChatHero } from "./ChatHero";
import { AttachmentIcon, Composer } from "./Composer";
import { AttachmentError, dataSize, MAX_ATTACHMENTS, MAX_DATA_CHARS, readAttachment, type Attachment } from "./attachments";
import { EXCEL_SUGGESTIONS, SUGGESTIONS } from "./suggestions";
import type { ChatContextMode, ChatMessage } from "./types";

/** Matches the server's limits (backend/src/ai/routes.ts). */
const MAX_TURNS = 20;
const MAX_TURN_CHARS = 8000;
/** The whole outline goes to the server; it shows the AI a long document in parts. Matches the server's limit. */
const MAX_DOCUMENT_CHARS = 1_000_000;

const useStyles = makeStyles({
  messages: { display: "flex", flexDirection: "column", gap: "10px" },
  bubble: { padding: "9px 13px", borderRadius: "16px", whiteSpace: "pre-wrap", wordBreak: "break-word" },
  user: { alignSelf: "flex-end", maxWidth: "85%", backgroundColor: "#f4fcdb" },
  assistant: { alignSelf: "flex-start", maxWidth: "95%", backgroundColor: "#fff", border: "1px solid #e6e8ec" },
  bubbleActions: { display: "flex", alignItems: "center", gap: "2px", marginTop: "4px" },
  clear: { alignSelf: "flex-end" },
});

type Note = "copied" | "inserted" | "truncated";

let nextId = 0;
const newId = () => `m${Date.now()}-${nextId++}`;

interface Context {
  /** The document's numbered outline. */
  document?: string;
  selection?: string;
  /** Paragraphs in the outline, to check later that the document is still the same. */
  paragraphs?: number;
  /** Their texts, for the same check. */
  paragraphTexts?: string[];
  /** Top-level tables in the outline, for the same check. */
  tables?: number;
  /** Comments in the outline, for the same check. */
  comments?: number;
  /** In Excel: the workbook. */
  workbook?: WorkbookSnapshot;
}

/**
 * What is attached for the chosen context: the selection, or the whole document as a numbered
 * outline (which the AI needs to name paragraphs). An empty selection falls back to the document.
 * With a picture attached (a screenshot of the page), the whole outline goes too, so the AI can
 * find the place the picture shows.
 */
async function readContext(mode: ChatContextMode, inWord: boolean, withImage = false, inExcel = false): Promise<Context> {
  // In Excel the whole workbook goes (the selection is marked in it): the AI needs addresses to act.
  if (inExcel && mode !== "none") return { workbook: await readWorkbook() };
  if (mode === "none" || !inWord) return {};
  const sel = await readSelectionText().catch(() => ({ text: "" }));
  const selection = sel.text.trim() ? sel.text : undefined;
  if (mode === "selection" && selection && !withImage) return { selection };
  const doc = await readDocumentOutline(MAX_DOCUMENT_CHARS);
  return { ...(doc.text.trim() ? { document: doc.text, paragraphs: doc.paragraphs, paragraphTexts: doc.paragraphTexts, tables: doc.tables, comments: doc.comments } : {}), selection };
}

/** Pictures attached anywhere in the conversation, by name, for actions that insert them. */
function conversationImages(messages: readonly ChatMessage[]): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of messages) for (const a of m.attachments ?? []) if (a.kind === "image") out[a.name] = a.data;
  return out;
}

/** What an earlier answer did to the document, for the AI's memory of the conversation. */
function actionsNote(m: ChatMessage): string {
  if (m.excelActions?.length) {
    const tools = m.excelActions.map((a) => a.tool).join(", ");
    const done = m.excelResults ? `applied (${m.excelResults.filter((r) => r.ok).length} of ${m.excelResults.length} succeeded)` : "not applied";
    return `\n\n(Workbook actions: ${tools}; ${done}${m.undone ? ", then undone by the user (the workbook is back as it was)" : ""}.)`;
  }
  if (!m.actions?.length) return "";
  const tools = m.actions.map((a) => a.tool).join(", ");
  const done = m.results ? `applied (${m.results.filter((r) => r.ok).length} of ${m.results.length} succeeded)` : "not applied";
  const state = m.review === "accepted" ? `${done}, accepted by the user`
    : m.review === "rejected" ? `${done}, then rejected by the user (the document is back as it was)` : done;
  return `\n\n(Proposed document actions: ${tools}; ${state}.)`;
}

export function ChatView({ inWord = false, inExcel = false, onOpenAccount }: { inWord?: boolean; inExcel?: boolean; onOpenAccount?: () => void }) {
  const s = useStyles();
  const { t, locale } = useI18n();
  const { connected } = useBackend();
  const { user, restoring } = useAuth();
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const logEndRef = useRef<HTMLDivElement>(null);
  const abortRef = useRef<AbortController | null>(null);
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [input, setInput] = useState("");
  const [context, setContext] = useState<ChatContextMode>("selection");
  const [busy, setBusy] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [files, setFiles] = useState<Attachment[]>([]);
  const [reading, setReading] = useState(0);
  const [notes, setNotes] = useState<Record<string, Note | undefined>>({});

  useEffect(() => () => abortRef.current?.abort(), []);
  useEffect(() => {
    logEndRef.current?.scrollIntoView({ block: "end", behavior: "smooth" });
  }, [messages]);

  const canSend = connected && !busy && !restoring && reading === 0 && (input.trim().length > 0 || files.length > 0);
  const sentFiles = messages.flatMap((m) => m.attachments ?? []);

  const attach = async (picked: File[]) => {
    setProblem(null);
    const room = MAX_ATTACHMENTS - sentFiles.length - files.length;
    if (picked.length > room) setProblem({ kind: "error", text: t("chat.file.limit", { max: MAX_ATTACHMENTS }) });
    const take = picked.slice(0, Math.max(0, room));
    setReading((n) => n + take.length);
    for (const file of take) {
      try {
        const a = await readAttachment(file);
        setFiles((cur) => {
          if (dataSize([...sentFiles, ...cur, a]) > MAX_DATA_CHARS) {
            setProblem({ kind: "error", text: t("chat.file.total") });
            return cur;
          }
          return [...cur, a];
        });
      } catch (err) {
        const code = err instanceof AttachmentError ? err.code : "unreadable";
        setProblem({ kind: "error", text: t(`chat.file.${code}`, { name: file.name }) });
      } finally {
        setReading((n) => n - 1);
      }
    }
  };

  const describe = (err: unknown): Problem => {
    if (err instanceof AiRequestError) {
      if (err.code === "UNAUTHORIZED") return { kind: "signIn" };
      if (err.code === "NETWORK") return { kind: "error", text: t("chat.err.network") };
      if (err.code === "QUOTA_EXCEEDED" || err.code === "SUB_UNITS_EXCEEDED") return { kind: "quota", text: err.serverMessage ?? t("bl.quota") };
      return { kind: "error", text: err.serverMessage ?? t("chat.err.generic") };
    }
    return { kind: "error", text: t("chat.err.generic") };
  };

  const send = async () => {
    const text = input.trim();
    if ((!text && !files.length) || busy || reading) return;
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    const attached = files;
    const userMsg: ChatMessage = { id: newId(), role: "user", text, ...(attached.length ? { attachments: attached } : {}) };
    const reply: ChatMessage = { id: newId(), role: "assistant", text: "" };
    const history = [...messages, userMsg];
    setMessages([...history, reply]);
    setInput("");
    setFiles([]);
    setBusy(true);
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    const setReply = (value: string) =>
      setMessages((all) => all.map((m) => (m.id === reply.id ? { ...m, text: value } : m)));
    try {
      const withImage = attached.some((f) => f.kind === "image");
      const ctx = await readContext(context, inWord, withImage, inExcel).catch((): Context => ({}));
      const turns = history
        .filter((m) => m.text.trim() || m.attachments?.length || m.actions?.length || m.excelActions?.length)
        .slice(-MAX_TURNS)
        .map((m) => ({
          role: m.role,
          // A message of only files still asks something: say what.
          text: ((m.text || (m.role === "user" ? t("chat.filesOnly") : "")) + actionsNote(m)).trim().slice(0, MAX_TURN_CHARS),
          ...(m.attachments?.length ? { attachments: m.attachments } : {}),
        }));
      // The server wants the conversation to start with the user.
      while (turns[0]?.role === "assistant") turns.shift();
      const out = await streamChat({
        messages: turns, document: ctx.document, selection: ctx.selection, word: inWord, workbook: ctx.workbook,
        lang: locale, signal: ctrl.signal, onDelta: setReply,
      });
      const answer: ChatMessage = {
        ...reply, text: out.text,
        ...(out.actions.length ? { actions: out.actions, outlineParagraphs: ctx.paragraphs, outlineTexts: ctx.paragraphTexts, outlineTables: ctx.tables, outlineComments: ctx.comments } : {}),
        ...(out.excelActions.length ? { excelActions: out.excelActions, activeSheet: ctx.workbook?.activeSheet } : {}),
      };
      setMessages((all) => all.map((m) => (m.id === reply.id ? answer : m)));
      // The changes go straight into the document, marked as tracked changes to accept or reject.
      if (answer.actions?.length && inWord && !ctrl.signal.aborted) await apply(answer, history);
      // In Excel the changes go in straight away too; the card can undo them.
      if (answer.excelActions?.length && inExcel && !ctrl.signal.aborted) await applyExcel(answer, history);
      if (out.truncated) setNotes((n) => ({ ...n, [reply.id]: "truncated" }));
    } catch (err) {
      if (ctrl.signal.aborted) return;
      // Drop the empty answer bubble and give the question back, so nothing is lost.
      setMessages((all) => all.filter((m) => m.id !== reply.id || m.text || m.actions?.length || m.excelActions?.length));
      setInput((cur) => cur || text);
      setFiles((cur) => (cur.length ? cur : attached));
      setProblem(describe(err));
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setBusy(false);
    }
  };

  const stop = () => abortRef.current?.abort();
  const clear = () => {
    stop();
    setMessages([]);
    setFiles([]);
    setNotes({});
    setProblem(null);
  };
  const flash = (id: string, note: "copied" | "inserted") => {
    setNotes((n) => ({ ...n, [id]: note }));
    window.setTimeout(() => setNotes((n) => (n[id] === note ? { ...n, [id]: undefined } : n)), 1800);
  };
  const copy = async (m: ChatMessage) => {
    if (await copyRich(m.text)) flash(m.id, "copied");
  };
  const insert = async (m: ChatMessage) => {
    try {
      await insertMarkdown(m.text);
      flash(m.id, "inserted");
    } catch {
      setProblem({ kind: "error", text: t("chat.err.insert") });
    }
  };
  const apply = async (m: ChatMessage, conversation: readonly ChatMessage[] = messages) => {
    if (!m.actions?.length) return;
    try {
      const out = await applyWordActions(m.actions, {
        outlineParagraphs: m.outlineParagraphs, outlineTexts: m.outlineTexts, outlineTables: m.outlineTables, outlineComments: m.outlineComments,
        images: conversationImages(conversation), tocPlaceholder: t("chat.act.tocPlaceholder"), track: true,
      });
      const changed = out.results.some((r) => r.ok);
      setMessages((all) => all.map((x) => (x.id === m.id ? {
        ...x, results: out.results,
        ...(out.tracked && changed ? { review: "open" as const, reviewOnlyOurs: out.onlyOurs } : {}),
      } : x)));
    } catch {
      setProblem({ kind: "error", text: t("chat.act.err.failed") });
    }
  };
  const applyExcel = async (m: ChatMessage, conversation: readonly ChatMessage[] = messages) => {
    if (!m.excelActions?.length) return;
    try {
      const out = await applyExcelActions(m.excelActions, { activeSheet: m.activeSheet, images: conversationImages(conversation) });
      setMessages((all) => all.map((x) => (x.id === m.id ? { ...x, excelResults: out.results, undo: out.undo } : x)));
    } catch {
      setProblem({ kind: "error", text: t("chat.act.err.failed") });
    }
  };
  const undoExcel = async (m: ChatMessage) => {
    if (!m.undo) return;
    try {
      await undoExcelActions(m.undo);
      setMessages((all) => all.map((x) => (x.id === m.id ? { ...x, undone: true } : x)));
    } catch {
      setProblem({ kind: "error", text: t("chat.xa.err.undo") });
    }
  };
  const review = async (m: ChatMessage, accept: boolean) => {
    try {
      await reviewAllChanges(accept);
      setMessages((all) => all.map((x) => (x.id === m.id ? { ...x, review: accept ? "accepted" : "rejected" } : x)));
    } catch {
      setProblem({ kind: "error", text: t("chat.act.err.failed") });
    }
  };
  const applySuggestion = (text: string) => {
    setInput(text);
    inputRef.current?.focus();
  };

  const composer = (
    <Composer ref={inputRef} excel={inExcel} value={input} onChange={setInput} context={context}
      onContextChange={setContext} canSend={canSend} onSend={() => void send()}
      attachments={files} reading={reading} onAttach={(f) => void attach(f)}
      onRemoveAttachment={(i) => setFiles((cur) => cur.filter((_, k) => k !== i))} />
  );

  const problemBox = problem?.kind === "signIn" ? (
    <div className="tl-notice info chat-problem" role="status">
      <SignIn size={16} weight="bold" />
      <span>{t("chat.signIn")}</span>
      {onOpenAccount ? <button type="button" className="tr-chip" onClick={onOpenAccount}>{t("chat.signInBtn")}</button> : null}
    </div>
  ) : problem?.kind === "quota" ? (
    <div className="chat-problem"><AiProblem problem={problem} onOpenAccount={onOpenAccount} /></div>
  ) : problem?.kind === "error" ? (
    <div className="tl-notice error chat-problem" role="alert">
      <WarningCircle size={16} weight="fill" />
      <span>{problem.text}</span>
    </div>
  ) : null;

  if (messages.length > 0) {
    return (
      <div className="qa-chat">
        <div className="qa-chat-body">
          <div className={s.messages} role="log" aria-live="polite">
            <Button className={s.clear} size="small" appearance="subtle" icon={<Trash size={16} />} onClick={clear}>
              {t("chat.clear")}
            </Button>
            {messages.map((m, i) => {
              const streaming = busy && m.role === "assistant" && i === messages.length - 1;
              return (
                <div key={m.id} className={mergeClasses(s.bubble, m.role === "user" ? s.user : s.assistant)}>
                  {m.attachments?.length ? (
                    <ul className="chat-files">
                      {m.attachments.map((a, k) => <li key={k}><AttachmentIcon a={a} size={13} /><span title={a.name}>{a.name}</span></li>)}
                    </ul>
                  ) : null}
                  {m.text || (m.role === "user" && m.attachments?.length) ? (m.role === "assistant" ? <MarkdownView text={m.text} /> : m.text ? <Body1 className="chat-user-text">{m.text}</Body1> : null) : (
                    m.actions?.length || m.excelActions?.length ? null : <span className="chat-thinking"><CircleNotch size={14} className="au-spin" />{t("chat.thinking")}</span>
                  )}
                  {m.actions?.length ? (
                    <ActionsCard actions={m.actions} results={m.results} inWord={inWord} applying={streaming}
                      review={m.review} reviewOnlyOurs={m.reviewOnlyOurs}
                      onApply={() => apply(m)} onReview={(accept) => review(m, accept)} />
                  ) : null}
                  {m.excelActions?.length ? (
                    <ExcelActionsCard actions={m.excelActions} results={m.excelResults} inExcel={inExcel} applying={streaming}
                      canUndo={!!m.undo} undone={m.undone}
                      onApply={() => applyExcel(m)} onUndo={() => undoExcel(m)} />
                  ) : null}
                  {m.role === "assistant" && streaming ? (
                    <div className={s.bubbleActions}>
                      <button type="button" className="tr-chip" onClick={stop}><Stop size={13} weight="fill" />{t("chat.stop")}</button>
                    </div>
                  ) : m.role === "assistant" && m.text ? (
                    <div className={s.bubbleActions}>
                      <Tooltip content={t("common.copy")} relationship="label">
                        <button type="button" className="icon-btn" onClick={() => void copy(m)}>
                          {notes[m.id] === "copied" ? <Check size={17} /> : <Copy size={17} />}
                        </button>
                      </Tooltip>
                      {m.actions?.length || inExcel ? null : (
                        <Tooltip content={inWord ? t("common.insert") : t("tl.notInWord")} relationship="label">
                          <button type="button" className="icon-btn" disabled={!inWord} onClick={() => void insert(m)}>
                            {notes[m.id] === "inserted" ? <Check size={17} /> : <FilePlus size={17} />}
                          </button>
                        </Tooltip>
                      )}
                      {notes[m.id] === "truncated" ? <span className="chat-note">{t("chat.truncated")}</span> : null}
                    </div>
                  ) : null}
                </div>
              );
            })}
          </div>
        </div>
        <div className="qa-chat-dock">
          {problemBox}
          <ConnectionAlert />
          {composer}
        </div>
        {/* After the dock, so scrolling to it reveals the newest message above the composer. */}
        <div ref={logEndRef} className="qa-chat-end" aria-hidden />
      </div>
    );
  }

  return (
    <div className="qa-chat">
      <ChatHero excel={inExcel}>
        <div style={{ width: "100%", marginTop: 20 }}>{composer}</div>
        {problemBox ? <div style={{ width: "100%", marginTop: 10 }}>{problemBox}</div> : null}
        <div className="hx-below">
          <div className="hx-chips">
            {(inExcel ? EXCEL_SUGGESTIONS : SUGGESTIONS).map(({ id, color, label }, i) => (
              <button key={id} type="button" className="hx-chip" style={{ "--i": i } as CSSProperties} onClick={() => applySuggestion(t(label))}>
                <span className="hx-chip-dot" style={{ background: color }} />
                {t(label)}
              </button>
            ))}
          </div>
        </div>
        <ul className="hx-trust">
          <li><ShieldCheck size={15} weight="duotone" />{t(inExcel ? "chat.x.trustUndo" : "chat.trust.confirm")}</li>
          <li><MagicWand size={15} weight="duotone" />{t(inExcel ? "chat.x.trust" : "chat.trust.word")}</li>
          <li><TextAa size={15} weight="duotone" />{t("chat.trust.alphabet")}</li>
        </ul>
      </ChatHero>
      <div className="qa-chat-body">
        <ConnectionAlert />
      </div>
    </div>
  );
}
