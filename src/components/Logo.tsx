export function Logo({ size = 28 }: { size?: number }) {
  return (
    <svg width={size} height={size} viewBox="0 0 32 32" role="img" aria-label="OfficeAI">
      <rect width="32" height="32" rx="7" fill="#0F6CBD" />
      <circle cx="14.4" cy="16.6" r="7.8" fill="none" stroke="#fff" strokeWidth="3.5" />
      <path d="M23.7 5.1 27.2 8.6 23.7 12.1 20.2 8.6Z" fill="#fff" />
    </svg>
  );
}
