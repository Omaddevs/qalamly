// Sign-in / sign-up input rules. Mirrors qalam-ai (and its server): an e-mail or an
// Uzbek phone number as the login, and a password of at least 8 characters.

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const PHONE_LIKE = /^[+\d\s()-]+$/;

export type LoginProblem = "empty" | "phone" | "email";

export const phoneDigits = (v: string) => v.replace(/\D/g, "");

/** True for +998 XX XXX XX XX, with or without the country code. */
export function isUzPhone(v: string): boolean {
  const d = phoneDigits(v);
  return (d.length === 12 && d.startsWith("998")) || d.length === 9;
}

export function loginProblem(value: string): LoginProblem | null {
  const s = value.trim();
  if (!s) return "empty";
  if (PHONE_LIKE.test(s)) return isUzPhone(s) ? null : "phone";
  return EMAIL.test(s) ? null : "email";
}

export const passwordTooShort = (pw: string) => pw.length < 8;

/** The login as the server expects it: phones become +998XXXXXXXXX, e-mails are trimmed. */
export function normalizeLogin(value: string): string {
  const s = value.trim();
  return PHONE_LIKE.test(s) ? `+998${phoneDigits(s).slice(-9)}` : s;
}

/** "901234567" → "90 123 45 67" while typing (the +998 prefix is shown separately). */
export function prettyUzPhone(v: string): string {
  const d = phoneDigits(v).replace(/^998/, "").slice(0, 9);
  return [d.slice(0, 2), d.slice(2, 5), d.slice(5, 7), d.slice(7, 9)].filter(Boolean).join(" ");
}

/** 0–4 password strength for the sign-up meter. Too short is never better than 1. */
export function passwordStrength(p: string): number {
  if (!p) return 0;
  let s = 0;
  if (p.length >= 8) s++;
  if (p.length >= 12) s++;
  if (/[a-z]/.test(p) && /[A-Z]/.test(p)) s++;
  if (/\d/.test(p) && /[^A-Za-z0-9]/.test(p)) s++;
  else if (/\d/.test(p) || /[^A-Za-z0-9]/.test(p)) s += 0.5;
  return p.length < 8 ? Math.min(1, Math.round(s)) : Math.min(4, Math.round(s));
}
