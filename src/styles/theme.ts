import { createLightTheme, type BrandVariants, type Theme } from "@fluentui/react-components";

// OfficeAI brand ramp around Office blue (#0F6CBD at 80).
const brand: BrandVariants = {
  10: "#061724", 20: "#082338", 30: "#0A2E4A", 40: "#0C3B5E", 50: "#0E4775",
  60: "#0F548C", 70: "#0F60A4", 80: "#0F6CBD", 90: "#2886DE", 100: "#479EF5",
  110: "#62ABF5", 120: "#77B7F7", 130: "#96C6FA", 140: "#B4D6FA", 150: "#CFE4FA", 160: "#EBF3FC",
};

export const officeAiTheme: Theme = createLightTheme(brand);
