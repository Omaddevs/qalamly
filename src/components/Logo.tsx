import { useId } from "react";

/** Qalamly mascot: glossy black pen nib with smiling eyes, ink hole and slit (same SVG as the web app). */
export function QalamNib({ height = 24 }: { height?: number }) {
  // one gradient id per nib: a shared id would leave other nibs unfilled when one is hidden
  const fill = `nib-fill-${useId().replace(/[^a-zA-Z0-9_-]/g, "")}`;
  return (
    <svg height={height} viewBox="-8 -8 216 366" aria-hidden="true" style={{ display: "block", flex: "none", overflow: "visible" }}>
      <defs>
        <linearGradient id={fill} x1="0" y1="0" x2="0.4" y2="1">
          <stop offset="0" stopColor="#2c2d31" />
          <stop offset="1" stopColor="#0b0b0d" />
        </linearGradient>
      </defs>
      <path
        d="M30 12C80 2 140 0 170 6c16 4 20 16 19 34l3 110c0 50-32 130-64 190-4 8-12 8-16 0C80 280 30 220 12 160 2 120 0 70 4 40 7 22 16 15 30 12z"
        fill={`url(#${fill})`} stroke="#5f6168" strokeWidth="7" strokeLinejoin="round"
      />
      <path d="M26 72C24 44 44 24 78 20" fill="none" stroke="#fff" strokeOpacity=".32" strokeWidth="11" strokeLinecap="round" />
      <path d="M40 152q20-24 40 0M114 142q20-24 40 0" fill="none" stroke="#fff" strokeWidth="14" strokeLinecap="round" />
      <circle cx="108" cy="230" r="9" fill="#6b6e75" />
      <path d="M111 250l6 76" stroke="#6b6e75" strokeWidth="5" strokeLinecap="round" />
    </svg>
  );
}

/** Full brand lockup: nib mascot + italic serif "qalam" + bold sans "ly". Size is the font size in px. */
export function Wordmark({ size }: { size?: number }) {
  return (
    <span className="wordmark" style={size ? { fontSize: size } : undefined} role="img" aria-label="qalamly">
      <QalamNib height={Math.round((size ?? 19) * 1.25)} />
      <span className="wm-qalam" aria-hidden>qalam</span>
      <span className="wm-ly" aria-hidden>ly</span>
    </span>
  );
}
