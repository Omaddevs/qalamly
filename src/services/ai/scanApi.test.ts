import { describe, expect, it } from "vitest";
import { guessLang } from "./scanApi";

describe("guessLang", () => {
  it("tells Uzbek, Russian and English apart", () => {
    expect(guessLang("Ариза. Мен ўқитувчи бўлиб ишлайман")).toBe("uz");
    expect(guessLang("Заявление. Прошу принять меня на работу")).toBe("ru");
    expect(guessLang("Ariza. Men oʻqituvchi boʻlib ishlayman")).toBe("uz");
    expect(guessLang("Application for the position of teacher")).toBe("en");
  });
});
