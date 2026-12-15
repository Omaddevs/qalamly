// Opening pages outside the task pane. A task pane must not navigate itself away
// (Google refuses sign-in inside embedded frames, and the add-in would be lost), so:
//  - links (the Telegram bot) open in the user's browser;
//  - Google sign-in runs in an Office dialog window that reports back with messageParent.

const officeUi = (): Office.UI | undefined =>
  typeof Office !== "undefined" ? Office.context?.ui : undefined;

/** Open a link in the user's browser (Office API when available, otherwise a new window). */
export function openExternal(url: string): void {
  const ui = officeUi();
  try {
    if (ui?.openBrowserWindow) {
      ui.openBrowserWindow(url);
      return;
    }
  } catch {
    // fall through to window.open
  }
  window.open(url, "_blank", "noopener,noreferrer");
}

export type DialogResult = { ok: true; message: string } | { ok: false; reason: "unsupported" | "closed" | "failed" };

/**
 * Open `url` in an Office dialog and resolve with the first message the page sends back.
 * Messages from any origin other than the dialog's own (our server) are ignored.
 */
export function openAuthDialog(url: string): Promise<DialogResult> {
  const expectedOrigin = new URL(url).origin;
  const ui = officeUi();
  if (!ui?.displayDialogAsync) return Promise.resolve({ ok: false, reason: "unsupported" });
  return new Promise((resolve) => {
    ui.displayDialogAsync(url, { height: 70, width: 35, promptBeforeOpen: false }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return resolve({ ok: false, reason: "failed" });
      const dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
        const origin = "origin" in arg ? (arg as { origin?: string }).origin : undefined;
        if (origin && origin !== expectedOrigin) return;
        dialog.close();
        resolve({ ok: true, message: "message" in arg ? arg.message : "" });
      });
      // 12006: the user closed the dialog window
      dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) =>
        resolve({ ok: false, reason: "error" in arg && arg.error === 12006 ? "closed" : "failed" }));
    });
  });
}
