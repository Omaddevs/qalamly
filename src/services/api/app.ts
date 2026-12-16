// The Office app the add-in runs in, sent with every request (X-Qalam-App): the server charges
// AI use to that app's subscription or free allowance. Word until Office tells us otherwise.

export type ClientApp = "word" | "excel";

let app: ClientApp = "word";

export const setClientApp = (a: string | null | undefined) => {
  app = a === "excel" ? "excel" : "word";
};

export const clientApp = (): ClientApp => app;
