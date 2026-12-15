import { useId } from "react";

/** OfficeAI mark: white sparkles on a lime gradient tile. */
export function Logo({ size = 40 }: { size?: number }) {
  const gid = useId();
  return (
    <svg width={size} height={size} viewBox="0 0 40 40" role="img" aria-label="OfficeAI">
      <defs>
        <linearGradient id={gid} x1="0" y1="0" x2="1" y2="1">
          <stop offset="0" stopColor="#C8F57A" />
          <stop offset="1" stopColor="#86D63A" />
        </linearGradient>
      </defs>
      <rect width="40" height="40" rx="11" fill={`url(#${gid})`} />
      <path
        d="M17.5 9.5c.9 4.6 3.4 7.1 8 8-4.6.9-7.1 3.4-8 8-.9-4.6-3.4-7.1-8-8 4.6-.9 7.1-3.4 8-8Z"
        fill="none" stroke="#fff" strokeWidth="2.2" strokeLinejoin="round"
      />
      <path d="M27.5 8c.4 1.9 1.4 2.9 3.3 3.3-1.9.4-2.9 1.4-3.3 3.3-.4-1.9-1.4-2.9-3.3-3.3 1.9-.4 2.9-1.4 3.3-3.3Z" fill="#fff" />
    </svg>
  );
}
