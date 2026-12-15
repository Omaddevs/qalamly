import { createLightTheme, type BrandVariants, type Theme } from "@fluentui/react-components";
import { palette } from "./palette";

// Lime-family ramp (80 = brand-strong #8db310) for links, focus and tints.
const brand: BrandVariants = {
  10: "#141A02", 20: "#212C04", 30: "#2E3E05", 40: "#3B5006", 50: "#4F6B00", 60: "#5F8005",
  70: "#76990A", 80: "#8DB310", 90: "#A3CC1C", 100: "#B4E21E", 110: "#C6F432", 120: "#D3F75E",
  130: "#DFF58F", 140: "#E9F9AD", 150: "#F4FCDB", 160: "#FAFEEE",
};

const base = createLightTheme(brand);

/** Fluent controls dressed like the qalam ai web app: black primary actions, lime accents, Inter. */
export const qalamTheme: Theme = {
  ...base,
  fontFamilyBase: palette.fontFamily,
  colorNeutralForeground1: palette.text,
  colorNeutralForeground2: palette.text2,
  colorNeutralForeground3: palette.muted,
  colorNeutralStroke1: "#dcdfe4",
  colorNeutralStroke2: palette.line,
  colorNeutralBackground1Hover: palette.hover,
  // primary buttons: black with white text (hover/pressed like the web app)
  colorBrandBackground: palette.black,
  colorBrandBackgroundHover: "#26272b",
  colorBrandBackgroundPressed: "#000000",
  colorBrandBackgroundSelected: "#26272b",
  colorNeutralForegroundOnBrand: "#ffffff",
  // checked radios, checkboxes, switches, tab indicator: black
  colorCompoundBrandBackground: palette.black,
  colorCompoundBrandBackgroundHover: "#26272b",
  colorCompoundBrandBackgroundPressed: "#000000",
  colorCompoundBrandForeground1: palette.black,
  colorCompoundBrandForeground1Hover: "#26272b",
  colorCompoundBrandForeground1Pressed: "#000000",
  colorCompoundBrandStroke: palette.black,
  colorCompoundBrandStrokeHover: "#26272b",
  colorCompoundBrandStrokePressed: "#000000",
  colorBrandForegroundLink: palette.brandFg,
  colorBrandBackground2: palette.brandSoft,
  colorStrokeFocus2: palette.brandStrong,
  borderRadiusMedium: "10px",
  borderRadiusLarge: "14px",
  borderRadiusXLarge: "18px",
};
