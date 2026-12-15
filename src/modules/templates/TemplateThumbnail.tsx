import type { TemplateLayout } from "./catalog";

const LINE = "#e2e4e8";

/** Schematic page preview drawn per layout type (no template text needed). */
export function TemplateThumbnail({ layout, accent = "#8db310", soft = "#f4fcdb", width = 52 }: {
  layout: TemplateLayout; accent?: string; soft?: string; width?: number;
}) {
  const BLUE = accent;
  const lines = (y0: number, n: number, gap = 4, widths = [36, 36, 30]) =>
    Array.from({ length: n }, (_, i) => (
      <rect key={`${y0}-${i}`} x={8} y={y0 + i * gap} width={widths[i % widths.length]} height={1.6} rx={0.8} fill={LINE} />
    ));

  let content;
  switch (layout) {
    case "titlePage":
      content = (<>
        <rect x={14} y={8} width={24} height={2} rx={1} fill={LINE} />
        <rect x={10} y={26} width={32} height={3.5} rx={1} fill={BLUE} />
        <rect x={14} y={33} width={24} height={2} rx={1} fill={LINE} />
        <rect x={26} y={50} width={18} height={1.6} rx={0.8} fill={LINE} />
        <rect x={26} y={54} width={14} height={1.6} rx={0.8} fill={LINE} />
        <rect x={20} y={64} width={12} height={1.6} rx={0.8} fill={LINE} />
      </>);
      break;
    case "article":
      content = (<>
        <rect x={8} y={7} width={36} height={3} rx={1} fill={BLUE} />
        <rect x={8} y={13} width={22} height={1.6} rx={0.8} fill={LINE} />
        {lines(19, 3, 3.5)}
        <rect x={8} y={32} width={16} height={36} rx={1} fill="none" />
        {[0, 1].map((col) => Array.from({ length: 8 }, (_, i) => (
          <rect key={`${col}-${i}`} x={8 + col * 19} y={33 + i * 4.2} width={17} height={1.6} rx={0.8} fill={LINE} />
        )))}
      </>);
      break;
    case "letter":
      content = (<>
        <rect x={8} y={7} width={14} height={3} rx={1} fill={BLUE} />
        <rect x={30} y={8} width={14} height={1.6} rx={0.8} fill={LINE} />
        <rect x={30} y={11.5} width={10} height={1.6} rx={0.8} fill={LINE} />
        <rect x={8} y={20} width={18} height={1.6} rx={0.8} fill={LINE} />
        {lines(27, 8, 4)}
        <rect x={8} y={63} width={12} height={1.6} rx={0.8} fill={LINE} />
        <path d="M30 63 q4 -4 8 0 t6 0" stroke={BLUE} strokeWidth={0.9} fill="none" />
      </>);
      break;
    case "report":
      content = (<>
        <rect x={8} y={7} width={28} height={3} rx={1} fill={BLUE} />
        {lines(14, 3, 3.5)}
        <rect x={8} y={27} width={36} height={16} rx={1} fill={soft} stroke={LINE} strokeWidth={0.5} />
        {[0, 1, 2].map((i) => <rect key={i} x={12 + i * 10} y={39 - (i + 1) * 3.5} width={6} height={(i + 1) * 3.5} fill={BLUE} opacity={0.6 + i * 0.15} />)}
        <rect x={8} y={48} width={18} height={2.2} rx={1} fill={BLUE} opacity={0.7} />
        {lines(54, 4, 3.5)}
      </>);
      break;
    case "minutes":
      content = (<>
        <rect x={14} y={7} width={24} height={3} rx={1} fill={BLUE} />
        {Array.from({ length: 6 }, (_, i) => (
          <g key={i}>
            <rect x={8} y={17 + i * 8} width={9} height={1.8} rx={0.8} fill={BLUE} opacity={0.6} />
            <rect x={20} y={17 + i * 8} width={24} height={1.6} rx={0.8} fill={LINE} />
            <rect x={20} y={20.5 + i * 8} width={18} height={1.6} rx={0.8} fill={LINE} />
          </g>
        ))}
      </>);
      break;
    case "contract":
      content = (<>
        <rect x={12} y={7} width={28} height={3} rx={1} fill={BLUE} />
        {Array.from({ length: 5 }, (_, i) => (
          <g key={i}>
            <rect x={8} y={16 + i * 9} width={3} height={1.8} rx={0.8} fill={BLUE} />
            <rect x={13} y={16 + i * 9} width={31} height={1.6} rx={0.8} fill={LINE} />
            <rect x={13} y={19.5 + i * 9} width={26} height={1.6} rx={0.8} fill={LINE} />
          </g>
        ))}
        <rect x={8} y={64} width={14} height={1.6} rx={0.8} fill={LINE} />
        <rect x={30} y={64} width={14} height={1.6} rx={0.8} fill={LINE} />
      </>);
      break;
    case "cv":
      content = (<>
        <circle cx={14} cy={13} r={5} fill={soft} stroke={BLUE} strokeWidth={0.6} />
        <rect x={22} y={9} width={20} height={3} rx={1} fill={BLUE} />
        <rect x={22} y={15} width={14} height={1.6} rx={0.8} fill={LINE} />
        <rect x={8} y={24} width={36} height={0.6} fill={BLUE} opacity={0.5} />
        {[0, 1, 2].map((s) => (
          <g key={s}>
            <rect x={8} y={29 + s * 14} width={14} height={2} rx={1} fill={BLUE} opacity={0.7} />
            <rect x={8} y={34 + s * 14} width={36} height={1.6} rx={0.8} fill={LINE} />
            <rect x={8} y={37.5 + s * 14} width={28} height={1.6} rx={0.8} fill={LINE} />
          </g>
        ))}
      </>);
      break;
    case "slides":
      content = (<>
        {[0, 1, 2].map((i) => (
          <g key={i}>
            <rect x={8} y={7 + i * 21} width={18} height={12} rx={1} fill={soft} stroke={BLUE} strokeWidth={0.7} />
            <rect x={10} y={9.5 + i * 21} width={10} height={1.8} rx={0.8} fill={BLUE} />
            <rect x={29} y={8 + i * 21} width={15} height={1.6} rx={0.8} fill={LINE} />
            <rect x={29} y={11.5 + i * 21} width={13} height={1.6} rx={0.8} fill={LINE} />
            <rect x={29} y={15 + i * 21} width={10} height={1.6} rx={0.8} fill={LINE} />
          </g>
        ))}
      </>);
      break;
  }

  return (
    <svg width={width} height={(width * 72) / 52} viewBox="0 0 52 72" aria-hidden focusable="false">
      <rect x={0.5} y={0.5} width={51} height={71} rx={3} fill="#fff" stroke="#dfe2e6" strokeWidth={0.6} />
      {content}
    </svg>
  );
}
