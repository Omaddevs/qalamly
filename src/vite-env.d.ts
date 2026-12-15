/// <reference types="vite/client" />

/** Add-in version from package.json, injected at build time (vite.config.ts). */
declare const __APP_VERSION__: string;

interface ImportMetaEnv {
  readonly VITE_API_BASE_URL?: string;
}
