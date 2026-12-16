// The admin panel (src/admin) as its own small site, served from the landing at qalamly.uz/admin/.
// Built apart from the add-in: its own base path and output folder (dist-admin/), no add-in files.
//   npm run admin:dev    → https://localhost:3002/admin/
//   npm run admin:build  → dist-admin/ (deploy/web.Dockerfile copies it to the landing's /admin/)

import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { resolve } from "node:path";
import devCerts from "office-addin-dev-certs";

export default defineConfig(async ({ command }) => ({
  root: resolve(import.meta.dirname, "src/admin"),
  base: "/admin/",
  envDir: import.meta.dirname,
  publicDir: false,
  plugins: [react()],
  server: { port: 3002, strictPort: true, https: command === "serve" ? await devCerts.getHttpsServerOptions() : undefined },
  build: {
    outDir: resolve(import.meta.dirname, "dist-admin"),
    emptyOutDir: true,
    // No source maps: the landing serves every file in its folder.
    sourcemap: false,
  },
}));
