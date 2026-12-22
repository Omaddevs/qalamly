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

// The built task pane loads the main app only where it can run. Its <script type="module"> and
// stylesheet leave <head> and go to window.__qalamModern, which taskpane.html's engine check loads
// for a modern engine. Internet Explorer 11 (Office 2016/2019) used to download both (about 1.9 MB) and
// apply the stylesheet under the old pane's own. A modulepreload keeps the early fetch in modern engines;
// IE11 ignores it.
function modernOnly(): Plugin {
  return {
    name: "qalamly-modern-only",
    apply: "build",
    transformIndexHtml: {
      order: "post",
      handler(html, ctx) {
        if (!ctx.filename.endsWith("taskpane.html")) return html;
        let js = "";
        const css: string[] = [];
        let out = html.replace(/\s*<script type="module" crossorigin src="([^"]+)"><\/script>/, (_m, src: string) => {
          js = src;
          return `\n    <link rel="modulepreload" crossorigin href="${src}">`;
        });
        out = out.replace(/\s*<link rel="stylesheet" crossorigin href="([^"]+)">/g, (_m, href: string) => {
          css.push(href);
          return "";
        });
        if (!js) throw new Error("modernOnly: the module script was not found in taskpane.html");
        const list = `<script>window.__qalamModern = ${JSON.stringify({ js, css })};</script>`;
        if (!out.includes("<script>\n      (function () {")) throw new Error("modernOnly: the engine check was not found in taskpane.html");
        return out.replace("<script>\n      (function () {", `${list}\n    <script>\n      (function () {`);
      },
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
    plugins: [react(), requestLogger(), modernOnly()],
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
        },
      },
    },
    test: {
      environment: "node",
      include: ["src/**/*.test.ts", "src/**/*.test.tsx"],
    },
  };
});
