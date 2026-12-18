// Builds the lite pane for Office 2016/2019 (src/legacy/main.ts) into one ES5 file that Internet
// Explorer 11 can run. No bundler: each module is compiled by TypeScript to ES5/CommonJS and wrapped
// in a tiny require(). The result is parsed as ES5 by acorn, so a modern construct fails the build
// instead of failing on someone's Office 2016.
//
//   node scripts/build-legacy.mjs [--out dist/legacy/qalamly-legacy.js] [--api https://api.qalamly.uz]
// The API base defaults to VITE_API_BASE_URL, like the main app's build.

import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, relative, resolve } from "node:path";
import { parse } from "acorn";
// TypeScript 7 (the project's compiler) no longer emits ES5: TypeScript 5.9 is kept as "typescript-es5" for this.
import ts from "typescript-es5";

const root = resolve(import.meta.dirname, "..");
const arg = (name) => {
  const i = process.argv.indexOf(`--${name}`);
  return i > 0 ? process.argv[i + 1] : undefined;
};
const out = resolve(root, arg("out") ?? "dist/legacy/qalamly-legacy.js");
/** VITE_API_BASE_URL from the environment, else from .env like Vite reads it. */
function envApi() {
  if (process.env.VITE_API_BASE_URL) return process.env.VITE_API_BASE_URL;
  try {
    const m = readFileSync(resolve(root, ".env"), "utf8").match(/^VITE_API_BASE_URL=(.*)$/m);
    return m ? m[1].trim().replace(/^["']|["']$/g, "") : "";
  } catch {
    return "";
  }
}
const api = (arg("api") ?? envApi()).replace(/\/+$/, "");
if (!/^https:\/\/|^http:\/\/localhost/.test(api)) {
  console.error(`build-legacy: the API base must be HTTPS (got "${api}"). Set VITE_API_BASE_URL or pass --api.`);
  process.exit(1);
}
const version = JSON.parse(readFileSync(resolve(root, "package.json"), "utf8")).version;

const modules = new Map(); // absolute path → compiled code
const ids = new Map(); // absolute path → module id

function load(file) {
  if (modules.has(file)) return;
  ids.set(file, ids.size);
  modules.set(file, "");
  const source = readFileSync(file, "utf8");
  const { outputText, diagnostics } = ts.transpileModule(source, {
    fileName: file,
    reportDiagnostics: true,
    compilerOptions: {
      target: ts.ScriptTarget.ES5,
      module: ts.ModuleKind.CommonJS,
      lib: ["es5", "dom"],
      removeComments: true,
      esModuleInterop: false,
      importHelpers: false,
      downlevelIteration: false,
    },
  });
  if (diagnostics?.length) {
    for (const d of diagnostics) console.error(ts.flattenDiagnosticMessageText(d.messageText, "\n"));
    process.exit(1);
  }
  let code = outputText;
  code = code.replace(/require\("(\.[^"]+)"\)/g, (_m, spec) => {
    let dep = resolve(dirname(file), spec.endsWith(".ts") ? spec : `${spec}.ts`);
    // src/i18n is a React context: the main app's text modules get the language from a shim instead.
    // The Excel templates' two helpers come from a small ES5 module instead of the async Office services.
    const shims = {
      "src/i18n.ts": "src/legacy/i18n-shim.ts",
      "src/services/office/excelCells.ts": "src/legacy/xl-shim.ts",
      "src/services/office/excelWorkbook.ts": "src/legacy/xl-shim.ts",
    };
    for (const [from, to] of Object.entries(shims)) if (dep === resolve(root, from)) dep = resolve(root, to);
    load(dep);
    return `__req(${ids.get(dep)})`;
  });
  const bare = /require\("([^".][^"]*)"\)/.exec(code);
  if (bare) {
    console.error(`build-legacy: ${relative(root, file)} needs "${bare[1]}", which the lite pane does not have.`);
    process.exit(1);
  }
  modules.set(file, code);
}

const entry = resolve(root, "src/legacy/main.ts");
load(entry);

let bundle = `/* qalamly lite pane ${version} for Office 2016/2019 (Internet Explorer 11). Built from src/legacy by scripts/build-legacy.mjs. */\n`;
bundle += "(function () {\n\"use strict\";\nvar __mods = {}, __cache = {};\n";
bundle += "function __req(id) { if (__cache[id]) return __cache[id].exports; var m = __cache[id] = { exports: {} }; __mods[id](m, m.exports); return m.exports; }\n";
for (const [file, code] of modules) {
  bundle += `// ${relative(root, file)}\n__mods[${ids.get(file)}] = function (module, exports) {\n${code}\n};\n`;
}
bundle += `__req(${ids.get(entry)});\n})();\n`;
bundle = bundle.replace(/\b__API_BASE__\b/g, JSON.stringify(api)).replace(/\b__APP_VERSION__\b/g, JSON.stringify(version));

// IE11 must be able to parse every byte of it.
try {
  parse(bundle, { ecmaVersion: 5, sourceType: "script" });
} catch (err) {
  const line = bundle.split("\n")[(err.loc?.line ?? 1) - 1] ?? "";
  console.error(`build-legacy: not ES5 (${err.message}):\n  ${line.trim().slice(0, 200)}`);
  process.exit(1);
}
for (const banned of ["Promise", "fetch(", "Object.assign", ".find(", "Symbol", "async ", "await "]) {
  // alifbo's polyfilled String#includes is fine; these are not polyfilled.
  // TypeScript's __assign helper (object spread) falls back to its own loop when Object.assign is missing.
  // Whole names only: "ThreeSymbols" (an Excel icon set's name) is not Symbol.
  const word = /^\w/.test(banned) ? new RegExp("\\b" + banned.replace(/[.(]/g, "\\$&")) : null;
  const text = bundle.replace(/Object\.assign \|\| function/g, "");
  if (word ? word.test(text) : text.includes(banned)) {
    console.error(`build-legacy: "${banned}" is not available in Internet Explorer 11.`);
    process.exit(1);
  }
}

// Not in Internet Explorer 11 and not polyfilled by main.ts either: each would fail only there, at run time.
const missing = [
  [/\bObject\.(entries|fromEntries)\b/, "Object.entries"],
  [/\.(padStart|padEnd|repeat|startsWith|endsWith|normalize|replaceAll|trimStart|trimEnd|flatMap|flat|closest|matches)\(/, "a String/Array/Element method"],
  [/\bnew (Set|Map|WeakMap|WeakSet)\((?!\))/, "new Set/Map(list) (IE11 ignores the list)"],
  [/\b(URLSearchParams|TextEncoder|TextDecoder|structuredClone|CustomEvent)\b|\bnew URL\(/, "a Web API"],
];
for (const [re, what] of missing) {
  const m = re.exec(bundle);
  if (m) {
    const line = bundle.slice(bundle.lastIndexOf("\n", m.index) + 1, bundle.indexOf("\n", m.index)).trim();
    console.error(`build-legacy: ${what} is not available in Internet Explorer 11 ("${m[0]}"):\n  ${line.slice(0, 200)}`);
    process.exit(1);
  }
}

mkdirSync(dirname(out), { recursive: true });
writeFileSync(out, bundle);

// The main app's fonts as woff, which IE11 reads (it can't read woff2). main.ts's fontFaces() names them.
const fonts = [];
for (const w of [400, 600, 800]) for (const s of ["latin", "latin-ext", "cyrillic"]) fonts.push(["inter", `inter-${s}-${w}-normal`]);
for (const s of ["latin", "latin-ext"]) {
  fonts.push(["space-grotesk", `space-grotesk-${s}-600-normal`]);
  fonts.push(["instrument-serif", `instrument-serif-${s}-400-italic`]);
}
mkdirSync(resolve(dirname(out), "fonts"), { recursive: true });
for (const [family, name] of fonts) {
  copyFileSync(resolve(root, `node_modules/@fontsource/${family}/files/${name}.woff`), resolve(dirname(out), "fonts", `${name}.woff`));
}
console.log(`build-legacy: ${relative(root, out)} (${(bundle.length / 1024).toFixed(1)} KB, API ${api})`);
