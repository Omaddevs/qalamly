// OfficeAI design palette (lime / green). Single source for custom-styled parts;
// Fluent components get the same colours through the theme in theme.ts.
export const palette = {
  lime: "#BEF264",
  limeHover: "#B2EA4F",
  limePressed: "#A3DE3A",
  limeStrong: "#9BE15D",
  limeSoft: "#F1FBE2",
  limeSofter: "#F8FDF0",
  limeLine: "#C9F08A",
  green: "#4D8A16",
  greenDark: "#2F5A0B",
  onLime: "#1A2E05",

  text: "#111827",
  textSecondary: "#4B5563",
  textMuted: "#6B7280",
  border: "#E7EBE3",
  borderStrong: "#D9DED3",
  surface: "#FFFFFF",
  surfaceAlt: "#FAFBF8",

  warnBg: "#FFF6EF",
  warnBorder: "#FBDCC6",
  warnIcon: "#F97316",

  dotOk: "#22C55E",
  dotWarn: "#F59E0B",

  fontFamily:
    'Inter, -apple-system, BlinkMacSystemFont, "SF Pro Text", "Segoe UI", "Helvetica Neue", Roboto, Arial, sans-serif',
} as const;
