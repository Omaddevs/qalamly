// Builds the lite pane for Office 2016/2019 (src/legacy/main.ts) into one ES5 file that Internet
// Explorer 11 can run. No bundler: each module is compiled by TypeScript to ES5/CommonJS and wrapped
// in a tiny require(). The result is parsed as ES5 by acorn, so a modern construct fails the build
// instead of failing on someone's Office 2016.
//
//   node scripts/build-legacy.mjs [--out dist/legacy/qalamly-legacy.js] [--api https://api.qalamly.uz]
// The API base defaults to VITE_API_BASE_URL, like the main app's build.

import { createHash } from "node:crypto";
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, relative, resolve } from "node:path";
import { parse } from "acorn";
import { legacyCss } from "./legacy-css.mjs";
import { iconsUsed } from "./legacy-icons.mjs";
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

// src/i18n is a React context: the main app's text modules get the language from a shim instead.
// The Excel templates' two helpers come from a small ES5 module instead of the async Office services.
const SHIMS = {
  "src/i18n.ts": "src/legacy/i18n-shim.ts",
};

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
      lib: ["es5", "dom", "es2015.promise"],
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
    for (const [from, to] of Object.entries(SHIMS)) if (dep === resolve(root, from)) dep = resolve(root, to);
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

// Every icon the pane draws must be in icons.ts, in the weight asked for.
{
  const have = new Set([...readFileSync(resolve(root, "src/legacy/icons.ts"), "utf8").matchAll(/^  "([^"]+)":/gm)].map((m) => m[1]));
  for (const u of iconsUsed(resolve(root, "src/legacy"))) {
    const key = u.weight === "regular" ? u.name : u.weight === "duo" ? u.name + "Duo" : `${u.name}:${u.weight}`;
    if (!have.has(key)) {
      console.error(`build-legacy: icon ${key} (${u.file}) is not in src/legacy/icons.ts: run node scripts/legacy-icons.mjs`);
      process.exit(1);
    }
  }
}

const entry = resolve(root, "src/legacy/main.ts");
load(entry);

// Type-check every module in the pane for ES5 plus exactly what src/legacy/polyfills.ts adds
// (scripts/legacy-lib.d.ts): for…of over a Map, matchAll, Symbol or a /u regex would only fail in
// IE11 at run time. Modules the pane imports for their types only are not part of it.
{
  const shimmed = new Map(Object.entries(SHIMS).map(([from, to]) => [resolve(root, from), resolve(root, to)]));
  const options = {
    target: ts.ScriptTarget.ES5, module: ts.ModuleKind.CommonJS, moduleResolution: ts.ModuleResolutionKind.Node10,
    lib: ["lib.es5.d.ts", "lib.dom.d.ts", "lib.es2015.promise.d.ts", "lib.es2015.collection.d.ts"],
    strict: true, noUncheckedIndexedAccess: true, noEmit: true, skipLibCheck: true,
    types: ["office-js"], typeRoots: [resolve(root, "node_modules/@types")], jsx: ts.JsxEmit.ReactJSX,
  };
  const host = ts.createCompilerHost(options);
  host.resolveModuleNames = (names, containing) => names.map((name) => {
    if (name.startsWith(".")) {
      const base = resolve(dirname(containing), name);
      const asFile = base.endsWith(".ts") ? base : `${base}.ts`;
      const shim = shimmed.get(asFile);
      if (shim) return { resolvedFileName: shim, extension: ts.Extension.Ts };
    }
    return ts.resolveModuleName(name, containing, options, host).resolvedModule;
  });
  const program = ts.createProgram([...modules.keys(), resolve(root, "scripts/legacy-lib.d.ts")], options, host);
  const bundled = new Set(modules.keys());
  const errors = ts.getPreEmitDiagnostics(program).filter((d) => d.file && bundled.has(resolve(d.file.fileName)));
  if (errors.length) {
    for (const d of errors.slice(0, 40)) {
      const { line } = d.file.getLineAndCharacterOfPosition(d.start ?? 0);
      console.error(`${relative(root, d.file.fileName)}:${line + 1}: ${ts.flattenDiagnosticMessageText(d.messageText, " ")}`);
    }
    console.error(`build-legacy: ${errors.length} error(s) in the ES5 type check (IE11). Fix them, or polyfill (src/legacy/polyfills.ts + scripts/legacy-lib.d.ts).`);
    process.exit(1);
  }
}

let bundle = `/* qalamly lite pane ${version} for Office 2016/2019 (Internet Explorer 11). Built from src/legacy by scripts/build-legacy.mjs. */\n`;
bundle += "(function () {\n\"use strict\";\nvar __mods = {}, __cache = {};\n";
bundle += "function __req(id) { if (__cache[id]) return __cache[id].exports; var m = __cache[id] = { exports: {} }; __mods[id](m, m.exports); return m.exports; }\n";
for (const [file, code] of modules) {
  bundle += `// ${relative(root, file)}\n__mods[${ids.get(file)}] = function (module, exports) {\n${code}\n};\n`;
}
bundle += `__req(${ids.get(entry)});\n})();\n`;
// The main app's stylesheets, made readable to IE11 (scripts/legacy-css.mjs): the pane uses the
// React views' class names, so both look the same from one stylesheet. main.ts links it.
const cssReport = new Set();
const css = legacyCss([resolve(root, "src/styles/qalam.css"), resolve(root, "src/styles/donate.css")], cssReport);
const cssHash = createHash("sha256").update(css).digest("hex").slice(0, 10);
if (process.argv.includes("--css-report")) for (const r of cssReport) console.log(`build-legacy: css: ${r}`);

bundle = bundle.replace(/\b__API_BASE__\b/g, JSON.stringify(api)).replace(/\b__APP_VERSION__\b/g, JSON.stringify(version)).replace(/\b__CSS_HASH__\b/g, JSON.stringify(cssHash));

// IE11 must be able to parse every byte of it.
try {
  parse(bundle, { ecmaVersion: 5, sourceType: "script" });
} catch (err) {
  const line = bundle.split("\n")[(err.loc?.line ?? 1) - 1] ?? "";
  console.error(`build-legacy: not ES5 (${err.message}):\n  ${line.trim().slice(0, 200)}`);
  process.exit(1);
}
// fetch is not in IE11 and not polyfilled: the pane calls the server with XMLHttpRequest.
if (/\bfetch\(/.test(bundle)) {
  console.error('build-legacy: "fetch(" is not available in Internet Explorer 11.');
  process.exit(1);
}

// Not in Internet Explorer 11 and not polyfilled (src/legacy/polyfills.ts): each would fail only there, at run time.
const missing = [
  [/\.(normalize|replaceAll|closest|matches)\(/, "a String/Element method"],
  [/\bnew (Set|Map|WeakMap|WeakSet)\((?!\))/, "new Set/Map(list) (IE11 ignores the list)"],
  [/\b(URLSearchParams|structuredClone|CustomEvent)\b|\bnew URL\(/, "a Web API"],
  // A syntax error there: the whole pane would not start.
  [/\(\?<[=!]/, "a lookbehind in a regular expression"],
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
writeFileSync(resolve(dirname(out), "qalamly-legacy.css"), css);

// The main app's fonts as woff, which IE11 reads (it can't read woff2). main.ts's fontFaces() names them.
const fonts = [];
for (const w of [400, 500, 600, 700, 800]) for (const s of ["latin", "latin-ext", "cyrillic"]) fonts.push(["inter", `inter-${s}-${w}-normal`]);
for (const s of ["latin", "latin-ext"]) {
  for (const w of [500, 600, 700]) fonts.push(["space-grotesk", `space-grotesk-${s}-${w}-normal`]);
  fonts.push(["instrument-serif", `instrument-serif-${s}-400-italic`]);
}
mkdirSync(resolve(dirname(out), "fonts"), { recursive: true });
for (const [family, name] of fonts) {
  copyFileSync(resolve(root, `node_modules/@fontsource/${family}/files/${name}.woff`), resolve(dirname(out), "fonts", `${name}.woff`));
}
console.log(`build-legacy: ${relative(root, out)} (${(bundle.length / 1024).toFixed(1)} KB, CSS ${(css.length / 1024).toFixed(1)} KB, API ${api})`);
