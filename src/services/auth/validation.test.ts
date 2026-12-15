import { describe, expect, it } from "vitest";
import { isUzPhone, loginProblem, normalizeLogin, passwordStrength, passwordTooShort, prettyUzPhone } from "./validation";

describe("auth validation", () => {
  it("accepts an e-mail or an Uzbek phone as the login", () => {
    expect(loginProblem("ali@example.com")).toBeNull();
    expect(loginProblem("+998 90 123 45 67")).toBeNull();
    expect(loginProblem("90 123 45 67")).toBeNull();
  });
  it("explains what is wrong with the login", () => {
    expect(loginProblem("  ")).toBe("empty");
    expect(loginProblem("90 123")).toBe("phone");
    expect(loginProblem("ali@example")).toBe("email");
  });
  it("recognises Uzbek phone numbers", () => {
    expect(isUzPhone("998901234567")).toBe(true);
    expect(isUzPhone("901234567")).toBe(true);
    expect(isUzPhone("+7 901 234 56 78")).toBe(false);
  });
  it("normalises phones to +998 and trims e-mails", () => {
    expect(normalizeLogin("90 123-45-67")).toBe("+998901234567");
    expect(normalizeLogin("+998 (90) 123 45 67")).toBe("+998901234567");
    expect(normalizeLogin("  ali@example.com ")).toBe("ali@example.com");
  });
  it("formats a phone while typing", () => {
    expect(prettyUzPhone("901234567")).toBe("90 123 45 67");
    expect(prettyUzPhone("+998901")).toBe("90 1");
  });
  it("requires 8+ characters and scores strength", () => {
    expect(passwordTooShort("1234567")).toBe(true);
    expect(passwordTooShort("12345678")).toBe(false);
    expect(passwordStrength("")).toBe(0);
    expect(passwordStrength("Ab1!")).toBe(1);
    expect(passwordStrength("abcdefgh")).toBe(1);
    expect(passwordStrength("Abcdefgh12!@xyz")).toBe(4);
  });
});
