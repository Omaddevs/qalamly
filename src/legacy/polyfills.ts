// What Internet Explorer 11 lacks and the main app's shared modules use, so the Office 2016/2019
// pane can run the same code (Office services, converters, catalogs) instead of copies of it.
// main.ts imports this first: it runs before any other module.
//
// The build type-checks the pane for ES5 with exactly these additions (scripts/build-legacy.mjs,
// legacy-lib.d.ts): anything else newer than ES5 fails the build, not someone's Office 2016.
// Not polyfilled, on purpose: Symbol and iterators (so no for…of over a Map or Set, no spread of
// them), matchAll, RegExp's u flag, fetch.

import { utf8 } from "./files";

/* eslint-disable no-extend-native */
type Fn = (...args: never[]) => unknown;
function define(target: object, name: string, value: Fn) {
  if ((target as Record<string, unknown>)[name]) return;
  try {
    Object.defineProperty(target, name, { value, writable: true, configurable: true, enumerable: false });
  } catch (e) {
    (target as Record<string, unknown>)[name] = value;
  }
}

// ── Promise ───────────────────────────────────────────────────────────────
// Office.js brings an ES6 Promise of its own (OfficeExtension.Promise) to IE11; await and the
// shared async services need it as the global one. Without Office.js, a small one of our own.
const W = window as unknown as { Promise?: unknown; OfficeExtension?: { Promise?: unknown } };
if (typeof W.Promise !== "function") {
  const ox = W.OfficeExtension && W.OfficeExtension.Promise;
  W.Promise = typeof ox === "function" ? ox : minimalPromise();
}

function minimalPromise() {
  type Cb = (v: unknown) => void;
  const later = (fn: () => void) => window.setTimeout(fn, 0);
  function P(this: { s: number; v: unknown; q: Array<[Cb | null, Cb | null, Cb, Cb]> }, exec: (res: Cb, rej: Cb) => void) {
    const self = this;
    self.s = 0;
    self.v = undefined;
    self.q = [];
    let done = false;
    const settle = (s: number, v: unknown) => {
      if (self.s) return;
      self.s = s;
      self.v = v;
      for (let i = 0; i < self.q.length; i++) run(self, self.q[i] as [Cb | null, Cb | null, Cb, Cb]);
      self.q = [];
    };
    const resolve: Cb = (v) => {
      if (done) return;
      done = true;
      adopt(v, (x) => settle(1, x), (e) => settle(2, e));
    };
    const reject: Cb = (e) => {
      if (done) return;
      done = true;
      settle(2, e);
    };
    try {
      exec(resolve, reject);
    } catch (e) {
      reject(e);
    }
  }
  function adopt(v: unknown, ok: Cb, fail: Cb) {
    if (v && (typeof v === "object" || typeof v === "function")) {
      let then: unknown;
      try {
        then = (v as { then?: unknown }).then;
      } catch (e) {
        return fail(e);
      }
      if (typeof then === "function") {
        let called = false;
        try {
          (then as (a: Cb, b: Cb) => void).call(v, (x) => {
            if (!called) {
              called = true;
              adopt(x, ok, fail);
            }
          }, (e) => {
            if (!called) {
              called = true;
              fail(e);
            }
          });
        } catch (e) {
          if (!called) fail(e);
        }
        return;
      }
    }
    ok(v);
  }
  function run(p: { s: number; v: unknown }, h: [Cb | null, Cb | null, Cb, Cb]) {
    later(() => {
      const cb = p.s === 1 ? h[0] : h[1];
      if (!cb) return (p.s === 1 ? h[2] : h[3])(p.v);
      try {
        h[2](cb(p.v));
      } catch (e) {
        h[3](e);
      }
    });
  }
  const proto = P.prototype as Record<string, unknown>;
  proto.then = function (this: { s: number; v: unknown; q: Array<[Cb | null, Cb | null, Cb, Cb]> }, a?: Cb, b?: Cb) {
    const self = this;
    return new (P as unknown as new (e: (res: Cb, rej: Cb) => void) => unknown)((res, rej) => {
      const h: [Cb | null, Cb | null, Cb, Cb] = [typeof a === "function" ? a : null, typeof b === "function" ? b : null, res, rej];
      if (self.s) run(self, h);
      else self.q.push(h);
    });
  };
  proto["catch"] = function (this: { then: (a: null, b: Cb) => unknown }, b: Cb) {
    return this.then(null, b);
  };
  proto["finally"] = function (this: { then: (a: Cb, b: Cb) => unknown }, f: () => void) {
    return this.then((v) => {
      f();
      return v;
    }, (e) => {
      f();
      throw e;
    });
  };
  const S = P as unknown as Record<string, unknown> & (new (e: (res: Cb, rej: Cb) => void) => { then: Fn });
  S.resolve = (v: unknown) => new S((res) => res(v));
  S.reject = (e: unknown) => new S((_res, rej) => rej(e));
  S.all = (list: unknown[]) => new S((res, rej) => {
    const out: unknown[] = [];
    let left = list.length;
    if (!left) return res(out);
    for (let i = 0; i < list.length; i++) {
      (S.resolve as (v: unknown) => { then: (a: Cb, b: Cb) => void })(list[i]).then((v) => {
        out[i] = v;
        if (--left === 0) res(out);
      }, rej);
    }
  });
  S.race = (list: unknown[]) => new S((res, rej) => {
    for (let i = 0; i < list.length; i++) (S.resolve as (v: unknown) => { then: (a: Cb, b: Cb) => void })(list[i]).then(res, rej);
  });
  return P;
}
// finally on Office's Promise too (older office.js builds lack it).
const PP = (W.Promise as { prototype: Record<string, unknown> }).prototype;
if (PP && !PP["finally"]) {
  PP["finally"] = function (this: { then: (a: (v: unknown) => unknown, b: (e: unknown) => unknown) => unknown }, f: () => void) {
    return this.then((v) => {
      f();
      return v;
    }, (e) => {
      f();
      throw e;
    });
  };
}

// ── Object ────────────────────────────────────────────────────────────────
define(Object, "assign", function (target: Record<string, unknown>, ...sources: Array<Record<string, unknown> | null | undefined>) {
  for (let i = 0; i < sources.length; i++) {
    const s = sources[i];
    if (s) for (const k in s) if (Object.prototype.hasOwnProperty.call(s, k)) target[k] = s[k];
  }
  return target;
} as Fn);
define(Object, "values", function (o: Record<string, unknown>) {
  const out: unknown[] = [];
  for (const k in o) if (Object.prototype.hasOwnProperty.call(o, k)) out.push(o[k]);
  return out;
} as Fn);
define(Object, "entries", function (o: Record<string, unknown>) {
  const out: Array<[string, unknown]> = [];
  for (const k in o) if (Object.prototype.hasOwnProperty.call(o, k)) out.push([k, o[k]]);
  return out;
} as Fn);
define(Object, "fromEntries", function (list: Array<[string, unknown]>) {
  const out: Record<string, unknown> = {};
  for (let i = 0; i < list.length; i++) out[(list[i] as [string, unknown])[0]] = (list[i] as [string, unknown])[1];
  return out;
} as Fn);

// ── Number ────────────────────────────────────────────────────────────────
define(Number, "isFinite", function (v: unknown) {
  return typeof v === "number" && isFinite(v);
} as Fn);
define(Number, "isNaN", function (v: unknown) {
  return typeof v === "number" && v !== v;
} as Fn);
define(Number, "isInteger", function (v: unknown) {
  return typeof v === "number" && isFinite(v) && Math.floor(v) === v;
} as Fn);
define(Math, "trunc", function (v: number) {
  return v < 0 ? Math.ceil(v) : Math.floor(v);
} as Fn);
define(Math, "sign", function (v: number) {
  return v > 0 ? 1 : v < 0 ? -1 : v;
} as Fn);

// ── Array ─────────────────────────────────────────────────────────────────
define(Array, "from", function (src: { length: number }, fn?: (v: unknown, i: number) => unknown) {
  const out: unknown[] = [];
  if (typeof src === "string") src = (src as string).split("");
  const list = src as unknown as Record<number, unknown>;
  for (let i = 0; i < src.length; i++) out.push(fn ? fn(list[i], i) : list[i]);
  return out;
} as Fn);
define(Array, "of", function (...items: unknown[]) {
  return items;
} as Fn);
const AP = Array.prototype;
define(AP, "find", function (this: unknown[], fn: (v: unknown, i: number, a: unknown[]) => boolean, that?: unknown) {
  for (let i = 0; i < this.length; i++) if (fn.call(that, this[i], i, this)) return this[i];
  return undefined;
} as Fn);
define(AP, "findIndex", function (this: unknown[], fn: (v: unknown, i: number, a: unknown[]) => boolean, that?: unknown) {
  for (let i = 0; i < this.length; i++) if (fn.call(that, this[i], i, this)) return i;
  return -1;
} as Fn);
define(AP, "findLast", function (this: unknown[], fn: (v: unknown, i: number, a: unknown[]) => boolean) {
  for (let i = this.length - 1; i >= 0; i--) if (fn(this[i], i, this)) return this[i];
  return undefined;
} as Fn);
define(AP, "includes", function (this: unknown[], v: unknown, from?: number) {
  for (let i = from || 0; i < this.length; i++) if (this[i] === v || (v !== v && this[i] !== this[i])) return true;
  return false;
} as Fn);
define(AP, "fill", function (this: unknown[], v: unknown, start?: number, end?: number) {
  const n = this.length;
  let s = start === undefined ? 0 : start < 0 ? Math.max(n + start, 0) : Math.min(start, n);
  const e = end === undefined ? n : end < 0 ? Math.max(n + end, 0) : Math.min(end, n);
  for (; s < e; s++) this[s] = v;
  return this;
} as Fn);
define(AP, "flat", function (this: unknown[], depth?: number) {
  const d = depth === undefined ? 1 : depth;
  const out: unknown[] = [];
  const walk = (list: unknown[], left: number) => {
    for (let i = 0; i < list.length; i++) {
      const v = list[i];
      if (left > 0 && Object.prototype.toString.call(v) === "[object Array]") walk(v as unknown[], left - 1);
      else out.push(v);
    }
  };
  walk(this, d);
  return out;
} as Fn);
define(AP, "flatMap", function (this: unknown[], fn: (v: unknown, i: number, a: unknown[]) => unknown, that?: unknown) {
  const out: unknown[] = [];
  for (let i = 0; i < this.length; i++) {
    const v = fn.call(that, this[i], i, this);
    if (Object.prototype.toString.call(v) === "[object Array]") for (let k = 0; k < (v as unknown[]).length; k++) out.push((v as unknown[])[k]);
    else out.push(v);
  }
  return out;
} as Fn);
define(AP, "at", function (this: unknown[], i: number) {
  const k = i < 0 ? this.length + i : i;
  return this[k];
} as Fn);

// ── String ────────────────────────────────────────────────────────────────
const SP = String.prototype;
define(SP, "includes", function (this: string, s: string, from?: number) {
  return this.indexOf(s, from || 0) !== -1;
} as Fn);
define(SP, "startsWith", function (this: string, s: string, at?: number) {
  const p = at || 0;
  return this.substr(p, s.length) === s;
} as Fn);
define(SP, "endsWith", function (this: string, s: string, len?: number) {
  const end = len === undefined || len > this.length ? this.length : len;
  return this.substring(end - s.length, end) === s;
} as Fn);
define(SP, "repeat", function (this: string, n: number) {
  let out = "";
  for (let i = 0; i < n; i++) out += this;
  return out;
} as Fn);
const pad = (s: string, n: number, fill: string | undefined, start: boolean) => {
  const f = fill === undefined ? " " : String(fill);
  if (s.length >= n || !f) return s;
  let p = "";
  while (p.length < n - s.length) p += f;
  p = p.slice(0, n - s.length);
  return start ? p + s : s + p;
};
define(SP, "padStart", function (this: string, n: number, fill?: string) {
  return pad(String(this), n, fill, true);
} as Fn);
define(SP, "padEnd", function (this: string, n: number, fill?: string) {
  return pad(String(this), n, fill, false);
} as Fn);
define(SP, "trimStart", function (this: string) {
  return String(this).replace(/^[\s\uFEFF\xA0]+/, "");
} as Fn);
define(SP, "trimEnd", function (this: string) {
  return String(this).replace(/[\s\uFEFF\xA0]+$/, "");
} as Fn);
define(SP, "at", function (this: string, i: number) {
  const k = i < 0 ? this.length + i : i;
  return this.charAt(k) || undefined;
} as Fn);

// ── TextEncoder / TextDecoder (UTF-8 only) ───────────────────────────────────
// The main app's .docx builder (src/modules/templates/docx/zip.ts) and mail merge use them.
const G = window as unknown as Record<string, unknown>;
if (typeof G.TextEncoder !== "function") {
  G.TextEncoder = function TextEncoder(this: { encoding: string }) {
    this.encoding = "utf-8";
  };
  (G.TextEncoder as { prototype: Record<string, unknown> }).prototype.encode = function (s?: string): Uint8Array {
    const str = s === undefined ? "" : String(s);
    const out: number[] = [];
    for (let i = 0; i < str.length; i++) {
      let cp = str.charCodeAt(i);
      if (cp >= 0xd800 && cp < 0xdc00 && i + 1 < str.length) {
        const lo = str.charCodeAt(i + 1);
        if (lo >= 0xdc00 && lo < 0xe000) {
          cp = 0x10000 + ((cp - 0xd800) << 10) + (lo - 0xdc00);
          i++;
        }
      }
      if (cp < 0x80) out.push(cp);
      else if (cp < 0x800) out.push(0xc0 | (cp >> 6), 0x80 | (cp & 63));
      else if (cp < 0x10000) out.push(0xe0 | (cp >> 12), 0x80 | ((cp >> 6) & 63), 0x80 | (cp & 63));
      else out.push(0xf0 | (cp >> 18), 0x80 | ((cp >> 12) & 63), 0x80 | ((cp >> 6) & 63), 0x80 | (cp & 63));
    }
    return new Uint8Array(out);
  };
}
if (typeof G.TextDecoder !== "function") {
  G.TextDecoder = function TextDecoder(this: { encoding: string }) {
    this.encoding = "utf-8";
  };
  (G.TextDecoder as { prototype: Record<string, unknown> }).prototype.decode = function (data?: ArrayBufferView | ArrayBuffer): string {
    if (!data) return "";
    const bytes = data instanceof Uint8Array ? data : "buffer" in data ? new Uint8Array(data.buffer, data.byteOffset, data.byteLength) : new Uint8Array(data);
    return utf8(bytes);
  };
}
