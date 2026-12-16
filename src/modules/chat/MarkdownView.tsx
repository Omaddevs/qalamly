import { Fragment, useMemo } from "react";
import type { Span } from "./markdown";
import { parseTemplateMarkdown } from "../templates/docx/blocks";

function Spans({ spans }: { spans: Span[] }) {
  return (
    <>
      {spans.map((s, i) => {
        let node: React.ReactNode = s.text;
        if (s.code) node = <code>{node}</code>;
        if (s.italic) node = <em>{node}</em>;
        if (s.bold) node = <strong>{node}</strong>;
        return <Fragment key={i}>{node}</Fragment>;
      })}
    </>
  );
}

/**
 * An AI answer with its formatting: headings, paragraphs, lists, tables, and centered (^^) or
 * right-aligned (>>) lines, as Word will get them. React elements only: no HTML is injected.
 */
export function MarkdownView({ text }: { text: string }) {
  const blocks = useMemo(() => parseTemplateMarkdown(text, 0), [text]);
  return (
    <div className="md">
      {blocks.map((b, i) => {
        if (b.type === "heading") {
          const H = (`h${Math.min(b.level + 3, 5)}` as "h3" | "h4" | "h5");
          return <H key={i}><Spans spans={b.spans} /></H>;
        }
        if (b.type === "paragraph") {
          return <p key={i} className={b.align}><Spans spans={b.spans} /></p>;
        }
        if (b.type === "table") {
          const [head, ...rows] = b.rows;
          return (
            <table key={i}>
              {head ? <thead><tr>{head.map((c, k) => <th key={k}><Spans spans={c} /></th>)}</tr></thead> : null}
              <tbody>{rows.map((r, j) => <tr key={j}>{r.map((c, k) => <td key={k}><Spans spans={c} /></td>)}</tr>)}</tbody>
            </table>
          );
        }
        const L = b.ordered ? "ol" : "ul";
        return <L key={i}>{b.items.map((it, j) => <li key={j}><Spans spans={it} /></li>)}</L>;
      })}
    </div>
  );
}
