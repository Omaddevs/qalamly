/// <reference types="vitest/config" />
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { resolve } from "node:path";
import { readFileSync } from "node:fs";
import devCerts from "office-addin-dev-certs";
import type { Plugin } from "vite";

// Opt-in (OFFICEAI_LOG_REQUESTS=1): logs every dev-server request, to confirm
// that Word's web view really loads the task pane (TLS + page + scripts).
function requestLogger(): Plugin {
  return {
    name: "officeai-request-logger",
    apply: "serve",
    configureServer(server) {
      if (process.env.OFFICEAI_LOG_REQUESTS !== "1") return;
      server.middlewares.use((req, _res, next) => {
        console.log(`[request] ${new Date().toISOString()} ${req.method} ${req.url} ua=${req.headers["user-agent"] ?? "-"}`);
        next();
      });
    },
  };
}

const DEV_PORT = 3000;
const APP_VERSION: string = JSON.parse(readFileSync(new URL("./package.json", import.meta.url), "utf8")).version;

// Office requires the add-in to be served over HTTPS, even on localhost.
// office-addin-dev-certs creates and trusts a local CA + localhost certificate
// (stored in ~/.office-addin-dev-certs). Only needed for the dev server, not for builds/tests.
export default defineConfig(async ({ command, mode }) => {
  const https =
    command === "serve" && mode !== "test" ? await devCerts.getHttpsServerOptions() : undefined;

  return {
    plugins: [react(), requestLogger()],
    define: { __APP_VERSION__: JSON.stringify(APP_VERSION) },
    server: { port: DEV_PORT, strictPort: true, https },
    preview: { port: DEV_PORT, strictPort: true, https },
    build: {
      outDir: "dist",
      // Maps are written for debugging but not linked from the served files.
      sourcemap: "hidden" as const,
      rollupOptions: {
        input: {
          taskpane: resolve(import.meta.dirname, "taskpane.html"),
          commands: resolve(import.meta.dirname, "commands.html"),
          // The admin panel (addin.qalamly.uz/admin.html): its own small app, not part of the add-in.
          admin: resolve(import.meta.dirname, "admin.html"),
        },
      },
    },
    test: {
      environment: "node",
      include: ["src/**/*.test.ts", "src/**/*.test.tsx"],
    },
  };
});
