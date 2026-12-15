import { createLightTheme, type BrandVariants, type Theme } from "@fluentui/react-components";
import { palette } from "./palette";

// Green brand ramp (80 = #4D8A16) for focus rings, links, checked controls.
const brand: BrandVariants = {
  10: "#0B1A03", 20: "#132A06", 30: "#1B3A09", 40: "#224B0C", 50: "#2A5C0F", 60: "#336E12",
  70: "#3E7C14", 80: "#4D8A16", 90: "#5E9E25", 100: "#73B23A", 110: "#89C452", 120: "#A0D56C",
  130: "#B8E58A", 140: "#CFF0AA", 150: "#E3F8CC", 160: "#F3FCE8",
};

const base = createLightTheme(brand);

export const officeAiTheme: Theme = {
  ...base,
  fontFamilyBase: palette.fontFamily,
  // Primary buttons: lime background with dark text (matches the design, keeps contrast).
  colorBrandBackground: palette.lime,
  colorBrandBackgroundHover: palette.limeHover,
  colorBrandBackgroundPressed: palette.limePressed,
  colorBrandBackgroundSelected: palette.limeHover,
  colorNeutralForegroundOnBrand: palette.onLime,
  colorBrandBackground2: palette.limeSoft,
  colorNeutralForeground1: palette.text,
  colorNeutralStroke2: palette.border,
  borderRadiusMedium: "10px",
  borderRadiusLarge: "14px",
  borderRadiusXLarge: "18px",
};
