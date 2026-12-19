// Which tab the sign-in page opens on. Someone new sees "Roʻyxatdan oʻtish" first: on the first days,
// people without an account pressed "Kirish" and were told there is no account, and some left there.
// Once any account has been open on this device, "Kirish" comes first again.
// Shared by the main pane and the Office 2016/2019 pane (src/legacy), so it stays ES5-friendly.

import type { AuthMode } from "./authService";

const KEY = "qalamly.signedInBefore";

export function signedInBefore(): boolean {
  try {
    return localStorage.getItem(KEY) === "1";
  } catch (e) {
    return false;
  }
}

/** An account is open on this device. */
export function rememberSignedIn(): void {
  try {
    localStorage.setItem(KEY, "1");
  } catch (e) {
    // storage blocked: the sign-up tab comes first again next time, which is harmless
  }
}

export const firstAuthMode = (): AuthMode => (signedInBefore() ? "login" : "signup");
