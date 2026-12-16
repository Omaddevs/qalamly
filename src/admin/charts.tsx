// Small SVG charts: one series each (never two scales on one chart), a crosshair tooltip on hover,
// thin marks, recessive grid. Colors come from CSS (--ad-c1, --ad-c2), set per theme in admin.css.

import { useId, useMemo, useRef, useState, type ReactNode } from "react";
import { dayLabel, fmt } from "./format";

export interface Point {
  day: string;
  value: number;
}

const W = 640;
const PAD = { top: 12, right: 8, bottom: 22, left: 36 };

function niceMax(v: number): number {
  if (v <= 4) return 4;
  const p = 10 ** Math.floor(Math.log10(v));
  const n = v / p;
  return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * p;
}

/** Area chart over days. `unit` follows the number in the tooltip ("ta soʻrov"). */
export function AreaChart({ data, unit, color = "c1", height = 220 }: { data: Point[]; unit: string; color?: "c1" | "c2"; height?: number }) {
  const gid = `g${useId().replace(/[^a-zA-Z0-9]/g, "")}`;
  const ref = useRef<SVGSVGElement>(null);
  const [hover, setHover] = useState<number | null>(null);
  const H = height;
  const innerW = W - PAD.left - PAD.right;
  const innerH = H - PAD.top - PAD.bottom;
  const max = niceMax(Math.max(0, ...data.map((d) => d.value)));
  const x = (i: number) => PAD.left + (data.length <= 1 ? innerW / 2 : (i / (data.length - 1)) * innerW);
  const y = (v: number) => PAD.top + innerH - (v / max) * innerH;

  const { line, area } = useMemo(() => {
    const pts = data.map((d, i) => `${x(i).toFixed(1)},${y(d.value).toFixed(1)}`);
    const l = `M${pts.join("L")}`;
    return { line: l, area: `${l}L${x(data.length - 1).toFixed(1)},${PAD.top + innerH}L${x(0).toFixed(1)},${PAD.top + innerH}Z` };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [data, max, H]);

  const ticks = [0, max / 2, max];
  const labelEvery = Math.max(1, Math.ceil(data.length / 7));

  const onMove = (e: React.PointerEvent) => {
    const r = ref.current?.getBoundingClientRect();
    if (!r || !data.length) return;
    const px = ((e.clientX - r.left) / r.width) * W;
    const i = Math.round(((px - PAD.left) / innerW) * (data.length - 1));
    setHover(Math.max(0, Math.min(data.length - 1, i)));
  };

  const h = hover != null ? data[hover] : undefined;
  const total = data.reduce((n, d) => n + d.value, 0);

  return (
    <div className="ad-chart">
      <svg ref={ref} viewBox={`0 0 ${W} ${H}`} preserveAspectRatio="none" style={{ height: H }} onPointerMove={onMove} onPointerLeave={() => setHover(null)}
        role="img" aria-label={`Jami ${fmt(total)} ${unit}`}>
        <defs>
          <linearGradient id={gid} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0" stopColor={`var(--ad-${color})`} stopOpacity="0.28" />
            <stop offset="1" stopColor={`var(--ad-${color})`} stopOpacity="0.02" />
          </linearGradient>
        </defs>
        {ticks.map((t) => (
          <g key={t}>
            <line x1={PAD.left} x2={W - PAD.right} y1={y(t)} y2={y(t)} className="ad-grid" />
            <text x={PAD.left - 6} y={y(t) + 3.5} className="ad-axis" textAnchor="end">{fmt(Math.round(t))}</text>
          </g>
        ))}
        {data.map((d, i) => (i % labelEvery === 0 || i === data.length - 1) && (data.length - 1 - i >= labelEvery / 2 || i === data.length - 1) ? (
          <text key={d.day} x={x(i)} y={H - 6} className="ad-axis" textAnchor={i === 0 ? "start" : i === data.length - 1 ? "end" : "middle"}>{dayLabel(d.day)}</text>
        ) : null)}
        {data.length > 0 && <path d={area} fill={`url(#${gid})`} />}
        {data.length > 0 && <path d={line} fill="none" stroke={`var(--ad-${color})`} strokeWidth="2" vectorEffect="non-scaling-stroke" strokeLinejoin="round" />}
        {h && hover != null && (
          <g>
            <line x1={x(hover)} x2={x(hover)} y1={PAD.top} y2={PAD.top + innerH} className="ad-cross" />
            <circle cx={x(hover)} cy={y(h.value)} r="4.5" fill={`var(--ad-${color})`} stroke="var(--ad-surface)" strokeWidth="2" vectorEffect="non-scaling-stroke" />
          </g>
        )}
      </svg>
      {h && hover != null && (
        <div className="ad-tip" style={{ left: `${(x(hover) / W) * 100}%` }}>
          <span>{dayLabel(h.day)}</span>
          <b>{fmt(h.value)}</b> {unit}
        </div>
      )}
    </div>
  );
}

/** Horizontal bars: a label, a bar to scale, the number. One hue: it shows size, not identity. */
export function BarList({ items, empty = "Maʼlumot yoʻq" }: { items: { key: string; label: ReactNode; n: number; lead?: ReactNode; onClick?: () => void }[]; empty?: string }) {
  const max = Math.max(1, ...items.map((i) => i.n));
  if (!items.length || items.every((i) => !i.n)) return <p className="ad-muted ad-pad">{empty}</p>;
  return (
    <ul className="ad-bars">
      {items.map((it) => (
        <li key={it.key} className={it.onClick ? "clickable" : ""} onClick={it.onClick} title={`${fmt(it.n)}`}>
          <div className="ad-bar-row">
            <span className="ad-bar-label">{it.lead}{it.label}</span>
            <b>{fmt(it.n)}</b>
          </div>
          <div className="ad-bar-track"><div className="ad-bar-fill" style={{ width: `${(it.n / max) * 100}%` }} /></div>
        </li>
      ))}
    </ul>
  );
}

/** Daily bars (a user's usage): each bar has its own tooltip. */
export function DayBars({ data, unit, height = 140 }: { data: Point[]; unit: string; height?: number }) {
  const [hover, setHover] = useState<number | null>(null);
  const max = niceMax(Math.max(0, ...data.map((d) => d.value)));
  const h = hover != null ? data[hover] : undefined;
  return (
    <div className="ad-chart">
      <div className="ad-daybars" style={{ height }} onPointerLeave={() => setHover(null)}>
        {data.map((d, i) => (
          <div key={d.day} className={`ad-daybar ${hover === i ? "on" : ""}`} onPointerEnter={() => setHover(i)}>
            <div className="ad-daybar-fill" style={{ height: `${(d.value / max) * 100}%` }} />
          </div>
        ))}
      </div>
      <div className="ad-daybars-axis">
        <span>{data[0] ? dayLabel(data[0].day) : ""}</span>
        <span>{data.length ? dayLabel(data[data.length - 1]!.day) : ""}</span>
      </div>
      {h && hover != null && (
        <div className="ad-tip" style={{ left: `${((hover + 0.5) / data.length) * 100}%`, top: 0 }}>
          <span>{dayLabel(h.day)}</span>
          <b>{fmt(h.value)}</b> {unit}
        </div>
      )}
    </div>
  );
}

/** 24 bars, one per hour of the day. */
export function HourBars({ values, unit, height = 120 }: { values: number[]; unit: string; height?: number }) {
  const [hover, setHover] = useState<number | null>(null);
  const max = niceMax(Math.max(0, ...values));
  const total = values.reduce((a, b) => a + b, 0);
  if (!total) return <p className="ad-muted ad-pad">Bu davrda maʼlumot yoʻq</p>;
  return (
    <div className="ad-chart">
      <div className="ad-daybars" style={{ height }} onPointerLeave={() => setHover(null)}>
        {values.map((v, i) => (
          <div key={i} className={`ad-daybar ${hover === i ? "on" : ""}`} onPointerEnter={() => setHover(i)}>
            <div className="ad-daybar-fill" style={{ height: `${(v / max) * 100}%` }} />
          </div>
        ))}
      </div>
      <div className="ad-daybars-axis"><span>00:00</span><span>06:00</span><span>12:00</span><span>18:00</span><span>23:00</span></div>
      {hover != null && (
        <div className="ad-tip" style={{ left: `${((hover + 0.5) / values.length) * 100}%`, top: 0 }}>
          <span>{String(hover).padStart(2, "0")}:00–{String(hover).padStart(2, "0")}:59</span>
          <b>{fmt(values[hover] ?? 0)}</b> {unit}
        </div>
      )}
    </div>
  );
}
