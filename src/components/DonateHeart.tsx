import { useId } from "react";

/** A small glossy heart in the brand lime (the donation button, the page's accents). */
export function DonateHeart({ size = 16 }: { size?: number }) {
  const id = `dnh-${useId().replace(/[^a-zA-Z0-9_-]/g, "")}`;
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" aria-hidden="true" className="dn-heart-ico">
      <defs>
        <linearGradient id={id} x1="0" y1="0" x2="1" y2="1">
          <stop offset="0" stopColor="#e4ff7a" />
          <stop offset=".55" stopColor="#c6f432" />
          <stop offset="1" stopColor="#8fcf12" />
        </linearGradient>
      </defs>
      <path
        d="M12 21.2c-.3 0-.6-.1-.8-.3C6.4 16.9 2.5 13.6 2.5 9.3 2.5 6.4 4.8 4 7.6 4c1.8 0 3.4.9 4.4 2.4C13 4.9 14.6 4 16.4 4c2.8 0 5.1 2.4 5.1 5.3 0 4.3-3.9 7.6-8.7 11.6-.2.2-.5.3-.8.3z"
        fill={`url(#${id})`}
      />
      <path d="M7 7.6c-1 .4-1.8 1.4-1.9 2.6" fill="none" stroke="#fff" strokeOpacity=".75" strokeWidth="1.4" strokeLinecap="round" />
    </svg>
  );
}
