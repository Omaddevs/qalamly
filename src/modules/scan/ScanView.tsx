import { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowLeft, CheckCircle, CircleNotch, DownloadSimple, FileArrowUp, FilePdf, FilePlus, ImageSquare, Paperclip,
  Scan, ShieldCheck, Sparkle, Stop, X,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { useAuth } from "../../hooks/useAuth";
import { historyApp, useActivityLog } from "../../services/history/useHistory";
import { useBackend } from "../../hooks/useBackend";
import { ConnectionAlert } from "../../components/ConnectionAlert";
import { AiProblem, useDescribeProblem, type Problem } from "../../components/AiProblem";
import { guessLang, scanDocument, type ScanFile } from "../../services/ai/scanApi";
import { insertDocxIntoDocument, openDocxAsNewDocument } from "../../services/office/document";
import { isWordForMac } from "../../services/office/officeHost";
import { AttachmentError, MAX_ATTACHMENTS, MAX_DATA_CHARS, dataSize, readAttachment } from "../chat/attachments";
import { MarkdownView } from "../chat/MarkdownView";
import { parseTemplateMarkdown, spansText } from "../templates/docx/blocks";
import { buildDocx, docxFileName, type BuildInput } from "../templates/docx/build";
import { toBase64 } from "../templates/docx/zip";

const ACCEPT = "image/png,image/jpeg,image/gif,image/webp,application/pdf";
/** Alignment marks are for Word; the live preview shows plain lines. */
const previewText = (s: string) => s.replace(/^\s*(\^\^|>>)\s?/gm, "");

/** Photos, scans and PDFs of a document turned into an editable Word document. */
export function ScanView({ inWord, onBack, onOpenAccount }: { inWord: boolean; onBack: () => void; onOpenAccount?: () => void }) {
  const { t, locale } = useI18n();
  const { user } = useAuth();
  const log = useActivityLog(historyApp(inWord));
  const { connected } = useBackend();
  const describe = useDescribeProblem();
  const [files, setFiles] = useState<ScanFile[]>([]);
  const [reading, setReading] = useState(0);
  const [text, setText] = useState("");
  const [stage, setStage] = useState<"pick" | "reading" | "done">("pick");
  const [truncated, setTruncated] = useState(false);
  const [problem, setProblem] = useState<Problem>(null);
  const [acting, setActing] = useState(false);
  const [note, setNote] = useState<"opened" | "inserted" | null>(null);
  const [drag, setDrag] = useState(false);
  const pickRef = useRef<HTMLInputElement>(null);
  const abortRef = useRef<AbortController | null>(null);
  const liveRef = useRef<HTMLDivElement>(null);

  useEffect(() => () => abortRef.current?.abort(), []);
  useEffect(() => {
    if (stage === "reading") liveRef.current?.scrollTo({ top: liveRef.current.scrollHeight });
  }, [text, stage]);

  const add = async (picked: File[]) => {
    setProblem(null);
    const room = MAX_ATTACHMENTS - files.length;
    if (picked.length > room) setProblem({ kind: "error", text: t("chat.file.limit", { max: MAX_ATTACHMENTS }) });
    const take = picked.slice(0, Math.max(0, room));
    setReading((n) => n + take.length);
    for (const file of take) {
      try {
        const a = await readAttachment(file);
        if (a.kind === "text") throw new AttachmentError("unsupported", a.name);
        setFiles((cur) => {
          if (dataSize([...cur, a]) > MAX_DATA_CHARS) {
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

  const run = async () => {
    if (!user) {
      setProblem({ kind: "signIn" });
      return;
    }
    setProblem(null);
    setNote(null);
    setText("");
    setStage("reading");
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    try {
      const out = await scanDocument({ files, lang: locale, signal: ctrl.signal, onText: setText });
      setText(out.text);
      setTruncated(out.truncated);
      log({ kind: "scan", label: files.map((f) => f.name).join(", "), output: out.text });
      setStage("done");
    } catch (err) {
      if (!ctrl.signal.aborted) setProblem(describe(err));
      setStage("pick");
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
    }
  };

  const buildInput = useMemo((): BuildInput | null => {
    if (stage !== "done" || !text.trim()) return null;
    const blocks = parseTemplateMarkdown(text, 0);
    const head = blocks.find((b) => b.type === "heading");
    const title = head && head.type === "heading" ? spansText(head.spans) : (files[0]?.name.replace(/\.[^.]+$/, "") ?? "qalamly");
    return { templateId: "scan", lang: guessLang(text), title, info: { year: new Date().getFullYear() }, blocks };
  }, [stage, text, files]);

  const act = async (kind: "open" | "insert" | "download") => {
    if (!buildInput) return;
    setProblem(null);
    setNote(null);
    const bytes = buildDocx(buildInput);
    if (kind === "download") {
      const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
      const a = document.createElement("a");
      a.href = url;
      a.download = docxFileName(buildInput.title);
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      return;
    }
    setActing(true);
    try {
      if (kind === "open") await openDocxAsNewDocument(toBase64(bytes));
      else await insertDocxIntoDocument(toBase64(bytes));
      setNote(kind === "open" ? "opened" : "inserted");
    } catch {
      setProblem({ kind: "error", text: t(kind === "open" ? "tpl.err.open" : "tpl.err.insert") });
    } finally {
      setActing(false);
    }
  };

  const restart = () => {
    abortRef.current?.abort();
    setFiles([]);
    setText("");
    setNote(null);
    setProblem(null);
    setStage("pick");
  };

  /** Word for Mac cannot save a download from the pane: there the document is opened instead. */
  const canDownload = !(inWord && isWordForMac());

  return (
    <div className="tr tc">
      <div className="tc-head">
        <button type="button" className="tc-back" onClick={() => { abortRef.current?.abort(); onBack(); }}>
          <ArrowLeft size={15} weight="bold" />{t("tpl.back")}
        </button>
        <span className="tp-cat"><Scan size={12} weight="fill" />{t("scan.badge")}</span>
        <h2 className="tc-title">{t("scan.title")}</h2>
        <p className="tc-desc">{t("scan.sub")}</p>
      </div>

      <section className="tr-card">
        {stage === "pick" ? (
          <>
            <button type="button" className={`sc-drop${drag ? " drag" : ""}`} onClick={() => pickRef.current?.click()}
              onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
              onDragLeave={() => setDrag(false)}
              onDrop={(e) => { e.preventDefault(); setDrag(false); void add([...e.dataTransfer.files]); }}>
              <span className="sc-drop-ic"><Paperclip size={22} weight="duotone" /></span>
              <b>{t("scan.pick")}</b>
              <span>{t("scan.pickHint", { max: MAX_ATTACHMENTS })}</span>
            </button>
            <input ref={pickRef} type="file" accept={ACCEPT} multiple hidden
              onChange={(e) => { void add([...(e.target.files ?? [])]); e.target.value = ""; }} />
            {files.length || reading ? (
              <ol className="sc-files">
                {files.map((f, i) => (
                  <li key={i}>
                    {f.kind === "pdf" ? <FilePdf size={16} weight="duotone" /> : <ImageSquare size={16} weight="duotone" />}
                    <span title={f.name}>{f.name}</span>
                    <button type="button" aria-label={t("scan.remove")} onClick={() => setFiles((cur) => cur.filter((_, k) => k !== i))}>
                      <X size={12} weight="bold" />
                    </button>
                  </li>
                ))}
                {reading ? <li className="sc-reading"><CircleNotch size={14} className="au-spin" />{t("scan.loading")}</li> : null}
              </ol>
            ) : null}
            {files.length > 1 ? <p className="tc-hint">{t("scan.orderHint")}</p> : null}
            <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
            <button type="button" className="tr-go" disabled={!connected || !files.length || reading > 0} onClick={() => void run()}>
              <Sparkle size={18} weight="fill" />{t("scan.run")}
            </button>
          </>
        ) : (
          <>
            <span className="tc-label">{stage === "reading" ? t("scan.reading") : t("scan.result")}</span>
            <div className="tc-live" ref={liveRef}>
              {text ? <MarkdownView text={previewText(text)} /> : <div className="tr-skel" aria-hidden><i /><i /><i /></div>}
            </div>
            {stage === "reading" ? (
              <button type="button" className="tr-go" onClick={() => { abortRef.current?.abort(); setStage("pick"); }}>
                <Stop size={18} weight="fill" />{t("tpl.stop")}
              </button>
            ) : (
              <>
                {truncated ? <p className="tr-hint">{t("ai.truncated")}</p> : null}
                {inWord ? (
                  <>
                    <button type="button" className="tr-go" disabled={acting || !buildInput} onClick={() => void act("open")}>
                      {acting ? <CircleNotch size={18} weight="bold" className="au-spin" /> : <FilePlus size={18} weight="fill" />}{t("tpl.open")}
                    </button>
                    <button type="button" className="btn tc-wide" disabled={acting || !buildInput} onClick={() => void act("insert")}>
                      <FileArrowUp size={16} weight="bold" />{t("tpl.insert")}
                    </button>
                  </>
                ) : null}
                {canDownload ? (
                  <button type="button" className={inWord ? "tr-chip tc-wide" : "tr-go"} disabled={!buildInput} onClick={() => void act("download")}>
                    <DownloadSimple size={inWord ? 14 : 18} weight="bold" />{t("tpl.download")}
                  </button>
                ) : null}
                {note ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t(note === "opened" ? "tpl.opened" : "tpl.inserted")}</span></div> : null}
                <AiProblem problem={problem} onOpenAccount={onOpenAccount} />
                <div className="wr-integrity"><ShieldCheck size={16} weight="fill" /><span>{t("scan.verify")}</span></div>
                <div className="tc-row">
                  <button type="button" className="tr-chip" onClick={restart}><FilePlus size={13} weight="bold" />{t("scan.again")}</button>
                </div>
              </>
            )}
          </>
        )}
      </section>
      <ConnectionAlert compact />
    </div>
  );
}
