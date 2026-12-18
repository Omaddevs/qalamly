import { useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowClockwise, ArrowLeft, CheckCircle, CircleNotch, ClipboardText, DownloadSimple, FileText, FilePlus, Files, Paperclip,
  Plus, Table as TableIcon, WarningCircle, X,
} from "@phosphor-icons/react";
import { useI18n } from "../../i18n";
import { readParagraphTexts } from "../../services/office/wordActions";
import { readDocumentFile, typeAtCursor } from "../../services/office/documentFile";
import { openDocxAsNewDocument } from "../../services/office/document";
import { toBase64 } from "../templates/docx/zip";
import { fieldsInText, key } from "./merge";
import { parseDelimited, type Table } from "./table";
import { mergeDocx, parseXlsx } from "./xlsx";

/** Most copies in one merged document. */
const MAX_ROWS = 1000;

/** One document per row of a table: the open document is the template, its {{Field}} marks are filled from the columns. */
export function MergeView({ inWord, onBack }: { inWord: boolean; onBack: () => void }) {
  const { t } = useI18n();
  const [fields, setFields] = useState<string[] | null>(null);
  const [table, setTable] = useState<Table | null>(null);
  const [source, setSource] = useState("");
  const [pasting, setPasting] = useState(false);
  const [pasted, setPasted] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [done, setDone] = useState<number | null>(null);
  const pickRef = useRef<HTMLInputElement>(null);
  const ex = { f1: `{{${t("mm.exName")}}}`, f2: `{{${t("mm.exDate")}}}` };

  const scan = async () => {
    if (!inWord) return;
    try {
      setFields(fieldsInText((await readParagraphTexts()).join("\n")));
    } catch {
      setError(t("ai.err.word"));
    }
  };
  useEffect(() => {
    void scan();
    // Read the fields once when the view opens; the refresh button reads them again.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const load = async (file: File | undefined) => {
    if (!file) return;
    setError("");
    setDone(null);
    try {
      const ext = file.name.toLowerCase().split(".").pop();
      const tab = ext === "xlsx" ? await parseXlsx(new Uint8Array(await file.arrayBuffer())) : parseDelimited(await file.text());
      if (!tab.rows.length) throw new Error("empty");
      setTable(tab);
      setSource(file.name);
    } catch {
      setError(t("mm.err.table", { name: file.name }));
    }
  };
  const usePasted = () => {
    const tab = parseDelimited(pasted);
    if (!tab.rows.length) {
      setError(t("mm.err.paste"));
      return;
    }
    setError("");
    setTable(tab);
    setSource(t("mm.pasted"));
    setPasting(false);
  };

  /** Which column fills each field. */
  const columnOf = useMemo(() => {
    const m = new Map<string, number>();
    table?.columns.forEach((c, i) => {
      if (!m.has(key(c))) m.set(key(c), i);
    });
    return m;
  }, [table]);
  const missing = (fields ?? []).filter((f) => !columnOf.has(key(f)));
  const rows = table?.rows.slice(0, MAX_ROWS) ?? [];

  const insertField = async (name: string) => {
    try {
      await typeAtCursor(`{{${name}}}`);
      await scan();
    } catch {
      setError(t("ai.err.word"));
    }
  };

  const make = async () => {
    if (!table || !fields?.length) return;
    setBusy(true);
    setError("");
    setDone(null);
    try {
      const template = await readDocumentFile();
      const values = rows.map((r) => (f: string) => {
        const i = columnOf.get(key(f));
        return i === undefined ? undefined : r[i] ?? "";
      });
      const bytes = await mergeDocx(template, values);
      if (inWord) {
        await openDocxAsNewDocument(toBase64(bytes));
      } else {
        const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
        const a = document.createElement("a");
        a.href = url;
        a.download = "qalamly-merge.docx";
        a.click();
        window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      }
      setDone(rows.length);
    } catch {
      setError(t("mm.err.make"));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="tr tc">
      <div className="tc-head">
        <button type="button" className="tc-back" onClick={onBack}><ArrowLeft size={15} weight="bold" />{t("tpl.back")}</button>
        <span className="tp-cat"><Files size={12} weight="fill" />{t("mm.badge")}</span>
        <h2 className="tc-title">{t("mm.title")}</h2>
        <p className="tc-desc">{t("mm.sub", ex)}</p>
      </div>

      {!inWord ? <p className="tr-hint">{t("tl.notInWord")}</p> : null}

      {/* 1. The template */}
      <section className="tr-card">
        <div className="mm-step-head">
          <span className="mm-n">1</span>
          <span className="tc-label">{t("mm.s1")}</span>
          <button type="button" className="tr-chip" disabled={!inWord} onClick={() => void scan()}><ArrowClockwise size={13} weight="bold" />{t("mm.refresh")}</button>
        </div>
        <div className="cm-chosen"><FileText size={16} weight="duotone" /><span>{t("cmp.current")}</span></div>
        {fields?.length ? (
          <div className="mm-fields">
            {fields.map((f) => (
              <span key={f} className={`mm-field${table ? (columnOf.has(key(f)) ? " ok" : " miss") : ""}`}>
                {table ? (columnOf.has(key(f)) ? <CheckCircle size={12} weight="fill" /> : <WarningCircle size={12} weight="fill" />) : null}
                {`{{${f}}}`}
              </span>
            ))}
          </div>
        ) : fields ? <p className="tc-hint">{t("mm.noFields", ex)}</p> : null}
      </section>

      {/* 2. The list */}
      <section className="tr-card">
        <div className="mm-step-head">
          <span className="mm-n">2</span>
          <span className="tc-label">{t("mm.s2")}</span>
        </div>
        {table ? (
          <>
            <div className="cm-chosen">
              <TableIcon size={16} weight="duotone" /><span title={source}>{source}</span>
              <i className="mm-count">{t("mm.rows", { count: table.rows.length })}</i>
              <button type="button" className="cm-x" aria-label={t("scan.remove")} onClick={() => { setTable(null); setDone(null); }}><X size={12} weight="bold" /></button>
            </div>
            <div className="mm-preview">
              <table>
                <thead><tr>{table.columns.map((c, i) => <th key={i}>{c}</th>)}</tr></thead>
                <tbody>{table.rows.slice(0, 3).map((r, k) => <tr key={k}>{r.map((v, i) => <td key={i}>{v}</td>)}</tr>)}</tbody>
              </table>
            </div>
            <p className="tc-hint">{t("mm.insertHint")}</p>
            <div className="mm-cols">
              {table.columns.map((c) => (
                <button key={c} type="button" className="tr-chip" disabled={!inWord} onClick={() => void insertField(c)}>
                  <Plus size={12} weight="bold" />{c}
                </button>
              ))}
            </div>
          </>
        ) : pasting ? (
          <>
            <textarea className="tc-input mm-paste" rows={6} value={pasted} placeholder={t("mm.pastePh")} onChange={(e) => setPasted(e.target.value)} />
            <div className="tc-row">
              <button type="button" className="btn primary sm" disabled={!pasted.trim()} onClick={usePasted}>{t("mm.usePaste")}</button>
              <button type="button" className="tr-chip" onClick={() => setPasting(false)}>{t("mm.cancel")}</button>
            </div>
          </>
        ) : (
          <div className="mm-sources">
            <button type="button" className="cm-pick" onClick={() => pickRef.current?.click()}><Paperclip size={16} weight="bold" />{t("mm.pick")}</button>
            <button type="button" className="cm-pick" onClick={() => setPasting(true)}><ClipboardText size={16} weight="bold" />{t("mm.paste")}</button>
          </div>
        )}
        <input ref={pickRef} type="file" accept=".xlsx,.csv,.txt,.tsv" hidden onChange={(e) => { void load(e.target.files?.[0]); e.target.value = ""; }} />
      </section>

      {/* 3. Make */}
      <section className="tr-card">
        {table && fields?.length && missing.length ? (
          <div className="tl-notice warn" role="status"><WarningCircle size={16} weight="fill" /><span>{t("mm.missing", { fields: missing.map((f) => `{{${f}}}`).join(", ") })}</span></div>
        ) : null}
        {table && table.rows.length > MAX_ROWS ? <p className="tr-hint">{t("mm.tooMany", { max: MAX_ROWS })}</p> : null}
        {error ? <div className="tl-notice error" role="alert"><WarningCircle size={16} weight="fill" /><span>{error}</span></div> : null}
        <button type="button" className="tr-go" disabled={!inWord || !table || !fields?.length || busy} onClick={() => void make()}>
          {busy ? <CircleNotch size={18} weight="bold" className="au-spin" /> : inWord ? <FilePlus size={18} weight="fill" /> : <DownloadSimple size={18} weight="bold" />}
          {t("mm.make", { count: rows.length })}
        </button>
        {done !== null ? <div className="tl-notice ok" role="status"><CheckCircle size={16} weight="fill" /><span>{t("mm.done", { count: done })}</span></div> : null}
        <p className="sp-hint">{t("mm.note")}</p>
      </section>
    </div>
  );
}
