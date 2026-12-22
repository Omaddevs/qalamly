// The main app's stylesheets (src/styles/qalam.css, donate.css) made readable to Internet Explorer 11,
// for the Office 2016/2019 pane (src/legacy). The pane writes the same markup and class names as the
// React views, so one stylesheet gives both the same look: a change to the main app's CSS reaches
// the old pane at the next build, with nothing written twice.
//
// IE11 lacks CSS variables, `gap`, CSS grid (as written today) and a few newer properties and
// selectors. This rewrites them:
// - var(--x) → the value from :root; a variable set by a modifier class (.c-uz { --lc: … }) becomes
//   one rule per modifier, for the element itself and for its descendants;
// - gap → margins between the children (rows, columns, or both when the flex box wraps), added to the
//   children's own margins as gap would be (ownMargins below);
// - display: grid → flexbox: one column, equal columns (wrapping, with widths), or fixed tracks;
//   place-items: center → centred flex;
// - ::placeholder also as :-ms-input-placeholder, :focus-visible as :focus;
// - colours, inset and the like lowered by Lightning CSS for IE11.
// Rules for bare elements (html, body, button…) are left out: the pane has its own resets.
//
//   import { legacyCss } from "./legacy-css.mjs"; legacyCss(["src/styles/qalam.css", …]) → string

import { readFileSync } from "node:fs";
import postcss from "postcss";
import { transform } from "lightningcss";

const VAR = /var\(\s*(--[\w-]+)\s*(?:,\s*([^()]*(?:\([^()]*\)[^()]*)*))?\)/;

/** Split on commas that are not inside parentheses (selector lists, value lists). */
function splitTop(s, sep = ",") {
  const out = [];
  let depth = 0;
  let cur = "";
  for (const ch of s) {
    if (ch === "(" || ch === "[") depth++;
    if (ch === ")" || ch === "]") depth--;
    if (ch === sep && depth === 0) {
      out.push(cur.trim());
      cur = "";
    } else cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}
/** Split on whitespace outside parentheses (track lists). */
function words(s) {
  const out = [];
  let depth = 0;
  let cur = "";
  for (const ch of s.trim()) {
    if (ch === "(") depth++;
    if (ch === ")") depth--;
    if (/\s/.test(ch) && depth === 0) {
      if (cur) out.push(cur);
      cur = "";
    } else cur += ch;
  }
  if (cur) out.push(cur);
  return out;
}

/** A selector for bare elements only (html, body, button:hover, *, ::selection): left out. */
const bareElement = (sel) => !/[.#[]/.test(sel.replace(/:not\([^)]*\)/g, ""));

/** Put a compound (".c-uz") on the subject of a selector: ".a .b::before" → ".a .b.c-uz::before". */
function attach(sel, compound) {
  const m = /(::?[\w-]+(\([^)]*\))?)*$/.exec(sel);
  const pseudo = m && m[0] && /::|:(before|after|placeholder)/.test(m[0]) ? m[0] : "";
  const base = pseudo ? sel.slice(0, sel.length - pseudo.length) : sel;
  return base + compound + pseudo;
}

function rootVars(root) {
  const vars = {};
  root.walkRules((r) => {
    if (r.selector.trim() !== ":root") return;
    r.walkDecls(/^--/, (d) => {
      vars[d.prop] = d.value;
    });
  });
  // Variables made of variables.
  for (let pass = 0; pass < 5; pass++) for (const k of Object.keys(vars)) vars[k] = resolve(vars[k], vars, {});
  return vars;
}

/** Every var() replaced from the given scopes (local first); unknown ones take their fallback. */
function resolve(value, vars, local, missing) {
  let v = value;
  for (let i = 0; i < 20 && VAR.test(v); i++) {
    v = v.replace(VAR, (_m, name, fallback) => {
      if (name in local) return local[name];
      if (name in vars) return vars[name];
      if (missing) missing.add(name);
      return fallback !== undefined ? fallback.trim() : "";
    });
  }
  return v;
}

/** Local variables (set by modifier rules, not :root): name → [{ selector, value }]. */
function localVars(root) {
  const defs = {};
  root.walkRules((r) => {
    if (r.selector.trim() === ":root" || r.parent?.type === "atrule" && /keyframes/.test(r.parent.name)) return;
    r.walkDecls(/^--/, (d) => {
      (defs[d.prop] ||= []).push({ selector: r.selector, value: d.value });
    });
  });
  return defs;
}

/** Rules that set a gap for a box whose direction another class gives (".tr-card.fm-card"). */
const COLUMN = [".fm-card", ".hist"];
/** Column boxes any view's parts stand in; other boxes only hold parts of their own family (.fm-…). */
const COMMON = [".tr", ".tr-card", ".tc", ".sp"];

const numPx = (v) => (/^-?\d*\.?\d+px$/.test(v || "") ? parseFloat(v) : /^0$/.test(v || "") ? 0 : null);
const oneClass = (sel) => /^\.[\w-]+$/.test(sel);

/**
 * A child's own margin must not cancel the gap made of margins. Zero sides of "margin" on a single
 * class go (the elements' defaults are reset once, at the top); other top margins are returned, to be
 * added to the gap: [{ sel: ".fm-note", top: -4 }].
 */
function ownMargins(root) {
  const tops = [];
  root.walkRules((r) => {
    if (r.parent?.type === "atrule") return;
    const sels = splitTop(r.selector);
    if (!sels.every(oneClass)) return;
    const d = r.nodes.find((n) => n.type === "decl" && n.prop === "margin");
    const sides = {};
    if (d) {
      const w = words(d.value);
      const v = [w[0], w[1] ?? w[0], w[2] ?? w[0], w[3] ?? w[1] ?? w[0]];
      ["top", "right", "bottom", "left"].forEach((side, i) => {
        sides[side] = v[i];
        if (numPx(v[i]) !== 0) d.before(postcss.decl({ prop: `margin-${side}`, value: v[i], important: d.important }));
      });
      d.remove();
    }
    r.walkDecls("margin-top", (x) => {
      sides.top = x.value;
    });
    const top = numPx(sides.top);
    if (top) for (const s of sels) tops.push({ sel: s, top });
    if (!r.nodes.length) r.remove();
  });
  return tops;
}

/** ".tr-card > * + .fm-note": the gap plus the part's own margin. */
function gapWithOwn(sels, gap, tops) {
  const g = numPx(gap);
  const out = [];
  if (g === null) return out;
  for (const t of tops) {
    const family = t.sel.split("-")[0];
    const from = sels.filter((s) => oneClass(s) && (COMMON.includes(s) || s.split("-")[0] === family));
    if (from.length) out.push(postcss.rule({ selector: from.map((s) => `${s} > * + ${t.sel}`).join(",\n"), nodes: [postcss.decl({ prop: "margin-top", value: `${g + t.top}px` })] }));
  }
  return out;
}

const px = (v) => (v === undefined || v === "" ? "0" : v);

/** Margins standing in for gap. */
function gapRules(rule, sels, dir, wrap, rowGap, colGap) {
  const list = (suffix) => sels.map((s) => s + suffix).join(",\n");
  const out = [];
  if (wrap) {
    if (colGap !== "0") out.push(postcss.rule({ selector: list(" > *"), nodes: [postcss.decl({ prop: "margin-right", value: colGap })] }));
    // Nothing follows the last one: its gap must not push it onto the next line.
    if (colGap !== "0") out.push(postcss.rule({ selector: list(" > *:last-child"), nodes: [postcss.decl({ prop: "margin-right", value: "0" })] }));
    if (rowGap !== "0") out.push(postcss.rule({ selector: list(" > *"), nodes: [postcss.decl({ prop: "margin-bottom", value: rowGap })] }));
  } else if (dir === "column") {
    if (rowGap !== "0") out.push(postcss.rule({ selector: list(" > * + *"), nodes: [postcss.decl({ prop: "margin-top", value: rowGap })] }));
  } else if (colGap !== "0") {
    out.push(postcss.rule({ selector: list(" > * + *"), nodes: [postcss.decl({ prop: "margin-left", value: colGap })] }));
  }
  return out;
}

/** A grid track as flex: "1fr" grows, "auto" fits its content, a length stays that wide. */
function trackFlex(track) {
  const mm = /^minmax\(\s*([^,]+?)\s*,\s*(.+)\)$/.exec(track.trim());
  const t = (mm ? mm[2] : track).trim();
  // minmax(92px, …): the track is never narrower than its minimum.
  const least = mm && /^\d+(\.\d+)?px$/.test(mm[1]) ? mm[1] : null;
  if (/fr$/.test(t)) return { flex: `${parseFloat(t) || 1} 1 0%`, minWidth: least || "0" };
  if (t === "auto" || t === "max-content" || t === "min-content") return least ? { flex: "0 0 auto", minWidth: least } : { flex: "0 0 auto" };
  return { flex: `0 0 ${t}`, width: t };
}

function expandRepeat(tracks) {
  const out = [];
  for (const t of words(tracks)) {
    const m = /^repeat\(\s*(\d+)\s*,\s*(.+)\)$/.exec(t);
    if (m) for (let i = 0; i < Number(m[1]); i++) out.push(...words(m[2]));
    else if (/^repeat\(/.test(t)) return null; // auto-fill / auto-fit: no fixed count
    else out.push(t);
  }
  return out;
}

function convert(root, report, shared) {
  const vars = { ...shared.vars, ...rootVars(root) };
  const locals = { ...shared.locals, ...localVars(root) };

  root.walkAtRules((a) => {
    if (a.name === "font-face" || a.name === "import" || a.name === "property" || a.name === "layer" || a.name === "supports" || a.name === "container") a.remove();
  });

  // Selectors: no bare elements, no Fluent internals; IE11's spelling of newer pseudo-classes.
  root.walkRules((r) => {
    if (r.parent?.type === "atrule" && /keyframes/.test(r.parent.name)) return;
    if (r.selector.trim() === ":root") return r.remove();
    let sels = splitTop(r.selector).filter((s) => !bareElement(s) && !/\.fui-|:has\(|:is\(|:where\(/.test(s));
    sels = sels.map((s) => s.replace(/:focus-visible/g, ":focus"));
    if (!sels.length) return r.remove();
    const placeholders = sels.filter((s) => /::placeholder/.test(s));
    r.selector = sels.join(",\n");
    if (placeholders.length) {
      // IE11 drops a whole rule with a selector it can't read: its own spelling goes in a rule of its own.
      const ms = r.clone({ selector: placeholders.map((s) => s.replace(/::placeholder/g, ":-ms-input-placeholder")).join(",\n") });
      r.after(ms);
    }
  });

  // Variables. A declaration using a local variable becomes one rule per modifier that sets it.
  root.walkRules((r) => {
    if (r.parent?.type === "atrule" && /keyframes/.test(r.parent.name)) {
      r.walkDecls((d) => {
        if (VAR.test(d.value)) d.value = resolve(d.value, vars, {});
      });
      return;
    }
    const own = {};
    r.walkDecls(/^--/, (d) => {
      own[d.prop] = resolve(d.value, vars, {});
    });
    const extra = [];
    r.walkDecls((d) => {
      if (d.prop.startsWith("--") || !VAR.test(d.value)) return;
      const missing = new Set();
      const plain = resolve(d.value, vars, own, missing);
      const local = [...missing].filter((n) => locals[n]);
      for (const name of local) {
        for (const def of locals[name]) {
          const value = resolve(d.value, vars, { ...own, [name]: resolve(def.value, vars, {}) });
          const sels = [];
          for (const s of splitTop(r.selector)) {
            for (const ds of splitTop(def.selector)) {
              if (ds === s) continue;
              sels.push(attach(s, ds), `${ds} ${s}`);
            }
          }
          if (sels.length) extra.push(postcss.rule({ selector: [...new Set(sels)].join(",\n"), nodes: [postcss.decl({ prop: d.prop, value, important: d.important })] }));
        }
      }
      for (const n of missing) if (!locals[n]) report.add(`unknown variable ${n}`);
      if (plain.trim()) d.value = plain;
      else d.remove();
    });
    r.walkDecls(/^--/, (d) => d.remove());
    let at = r;
    for (const e of extra) {
      at.after(e);
      at = e;
    }
    if (!r.nodes.length) r.remove();
  });

  const tops = ownMargins(root);
  // Pseudo-elements that are flex children: ":before" with content, in the flow.
  const before = new Set();
  root.walkRules((r) => {
    if (!/::?before$/.test(r.selector) || !r.nodes.some((n) => n.prop === "content") || r.nodes.some((n) => n.prop === "position" && n.value === "absolute")) return;
    before.add(r.selector.replace(/::?before$/, ""));
  });

  // Grid → flex, then gap → margins.
  const declsOf = (r) => Object.fromEntries(r.nodes.filter((n) => n.type === "decl").map((d) => [d.prop, d.value.trim()]));
  root.walkRules((r) => {
    if (r.parent?.type === "atrule" && /keyframes/.test(r.parent.name)) return;
    const d = declsOf(r);
    const sels = splitTop(r.selector);
    const display = d.display;
    const set = (prop, value) => {
      const old = r.nodes.find((n) => n.type === "decl" && n.prop === prop);
      if (old) old.value = value;
      else r.append({ prop, value });
    };
    const drop = (...props) => r.walkDecls((x) => {
      if (props.includes(x.prop)) x.remove();
    });
    const after = [];
    let rowGap = d["row-gap"];
    let colGap = d["column-gap"];
    if (d.gap) {
      const [a, b] = words(d.gap);
      rowGap = rowGap ?? a;
      colGap = colGap ?? b ?? a;
    }
    rowGap = px(rowGap);
    colGap = px(colGap);
    const hasGap = rowGap !== "0" || colGap !== "0";
    const inColumn = /column/.test(d["flex-direction"] || d["flex-flow"] || "") || sels.every((x) => COLUMN.includes(x));
    if (hasGap && !inColumn && before.has(r.selector)) after.push(postcss.rule({ selector: `${r.selector}::before`, nodes: [postcss.decl({ prop: "margin-right", value: colGap })] }));
    // The last line's bottom margin (wrapping boxes) is taken back from the box, unless it shows its own edge.
    const takeBack = () => {
      const g = numPx(rowGap);
      if (!g || d.border || d.background || d["background-color"] || d["margin-bottom"]) return;
      // margin: T R B: a bottom of its own is kept, less the line's.
      const m = d.margin ? words(d.margin) : ["0"];
      const own = m.length > 2 ? m[2] : m[0];
      const b = own === "0" ? 0 : numPx(own);
      if (b === null || Number.isNaN(b) || b === undefined) return;
      r.append(postcss.decl({ prop: "margin-bottom", value: `${b - g}px` }));
    };

    if (display === "grid" || display === "inline-grid") {
      set("display", display === "grid" ? "flex" : "inline-flex");
      const tracks = d["grid-template-columns"] ? expandRepeat(d["grid-template-columns"]) : [];
      const center = d["place-items"] && /center/.test(d["place-items"]);
      if (center) {
        set("align-items", "center");
        set("justify-content", "center");
      } else if (d["align-items"] === undefined && d["place-items"]) {
        set("align-items", words(d["place-items"])[0] === "start" ? "flex-start" : words(d["place-items"])[0] === "end" ? "flex-end" : words(d["place-items"])[0]);
      }
      if (d["justify-items"] === "center" || d["justify-content"] === "center") set("justify-content", "center");
      if (tracks === null) {
        // auto-fill/auto-fit minmax(M, 1fr): as many columns as fit. The pane is the window, and the
        // box sits about 60px narrower (the view's padding), so the count comes from media queries.
        set("flex-wrap", "wrap");
        takeBack();
        if (!center) set("align-items", d["align-items"] || "stretch");
        const m = /minmax\(\s*(\d+)px/.exec(d["grid-template-columns"]);
        const min = m ? Number(m[1]) : 160;
        const g = parseFloat(colGap) || 0;
        const all = (suffix) => sels.map((s) => s + suffix).join(",\n");
        const col = (n) => [
          postcss.decl({ prop: "width", value: n === 1 ? "100%" : `calc((100% - ${(n - 1) * g}px) / ${n} - .02px)` }),
          postcss.decl({ prop: "margin-right", value: `${g}px` }),
        ];
        after.push(postcss.rule({ selector: all(" > *"), nodes: [
          postcss.decl({ prop: "flex", value: "0 0 auto" }), postcss.decl({ prop: "box-sizing", value: "border-box" }), postcss.decl({ prop: "margin-bottom", value: rowGap }),
        ] }));
        for (let n = 1; n <= 4; n++) {
          const from = n === 1 ? 0 : n * min + (n - 1) * g + 60;
          const to = (n + 1) * min + n * g + 60 - 1;
          const media = postcss.atRule({ name: "media", params: n === 1 ? `(max-width: ${to}px)` : n === 4 ? `(min-width: ${from}px)` : `(min-width: ${from}px) and (max-width: ${to}px)` });
          media.append(postcss.rule({ selector: all(" > *"), nodes: col(n) }));
          media.append(postcss.rule({ selector: all(` > *:nth-child(${n}n)`), nodes: [postcss.decl({ prop: "margin-right", value: "0" })] }));
          after.push(media);
        }
      } else if (tracks.length <= 1 && !center) {
        set("flex-direction", "column");
        if (tracks.length === 1) after.push(postcss.rule({ selector: sels.map((s) => s + " > *").join(",\n"), nodes: [postcss.decl({ prop: "flex-shrink", value: "0" })] }));
        if (hasGap) after.push(...gapRules(r, sels, "column", false, rowGap, colGap), ...gapWithOwn(sels, rowGap, tops));
      } else if (tracks.length > 1) {
        const equal = tracks.every((t) => trackFlex(t).flex === trackFlex(tracks[0]).flex) && /fr/.test(tracks[0]);
        if (equal) {
          // n equal columns: a wrapping row of fixed widths.
          const n = tracks.length;
          set("flex-wrap", "wrap");
          takeBack();
          if (!center) set("align-items", d["align-items"] || "stretch");
          const width = colGap === "0" ? `${(100 / n).toFixed(4)}%` : `calc((100% - ${n - 1} * ${colGap}) / ${n} - .02px)`;
          after.push(postcss.rule({ selector: sels.map((s) => s + " > *").join(",\n"), nodes: [
            postcss.decl({ prop: "flex", value: "0 0 auto" }), postcss.decl({ prop: "width", value: width }), postcss.decl({ prop: "box-sizing", value: "border-box" }),
            postcss.decl({ prop: "margin-right", value: colGap }), postcss.decl({ prop: "margin-bottom", value: rowGap }),
          ] }));
          after.push(postcss.rule({ selector: sels.map((s) => `${s} > *:nth-child(${n}n)`).join(",\n"), nodes: [postcss.decl({ prop: "margin-right", value: "0" })] }));
        } else {
          // fixed tracks: a row, each child sized like its track
          set("flex-wrap", "nowrap");
          tracks.forEach((t, i) => {
            const f = trackFlex(t);
            const nodes = [postcss.decl({ prop: "flex", value: f.flex })];
            if (f.minWidth) nodes.push(postcss.decl({ prop: "min-width", value: f.minWidth }));
            if (f.width) nodes.push(postcss.decl({ prop: "width", value: f.width }));
            after.push(postcss.rule({ selector: sels.map((s) => `${s} > *:nth-child(${i + 1})`).join(",\n"), nodes }));
          });
          if (hasGap) after.push(...gapRules(r, sels, "row", false, rowGap, colGap));
        }
      } else if (hasGap) {
        after.push(...gapRules(r, sels, "row", false, rowGap, colGap));
      }
      if (d["grid-template-areas"]) report.add(`grid-template-areas not converted: ${sels[0]}`);
      drop("grid-template-columns", "grid-template-rows", "grid-auto-flow", "grid-auto-rows", "grid-auto-columns", "place-items", "justify-items", "grid-template-areas", "gap", "row-gap", "column-gap");
    } else if (hasGap) {
      const dir = inColumn ? "column" : "row";
      const wrap = /(^|\s)wrap/.test(d["flex-wrap"] || d["flex-flow"] || "");
      after.push(...gapRules(r, sels, dir, wrap, rowGap, colGap));
      if (dir === "column" && !wrap) after.push(...gapWithOwn(sels, rowGap, tops));
      if (wrap) takeBack();
      drop("gap", "row-gap", "column-gap");
    }
    if (d["grid-column"] && /(1\s*\/\s*-1|span\s+\d+|1\s*\/\s*span)/.test(d["grid-column"])) {
      set("width", "100%");
      set("flex-basis", "100%");
      set("margin-right", "0");
    }
    if (d["place-items"] && display !== "grid" && display !== "inline-grid") {
      const v = words(d["place-items"])[0];
      if (!d["align-items"]) set("align-items", v === "start" ? "flex-start" : v === "end" ? "flex-end" : v);
      drop("place-items");
    }
    let at = r;
    for (const e of after) {
      at.after(e);
      at = e;
    }
  });
}

/**
 * The pane draws a page anew on every change, where React keeps its elements: an entrance animation
 * would play again each time. Main.ts marks such a redraw with .ql-still, which switches off every
 * animation that plays once (the endless ones go on).
 */
function still(css) {
  const root = postcss.parse(css);
  const sels = new Set();
  root.walkDecls(/^animation$/, (d) => {
    if (/infinite|none/.test(d.value) || (d.parent.parent && /keyframes/.test(d.parent.parent.name || ""))) return;
    for (const s of d.parent.selectors) sels.add(`.ql-still ${s}`);
  });
  return sels.size ? `${css}\n${[...sels].map((x) => `${x}{animation:none!important}`).join("\n")}\n` : css;
}

/**
 * Logical sides (margin-inline-start, inset-inline-end…) as physical ones. The pane is left to right
 * only (uz, ru, en). Left to Lightning CSS they become `:not(:is(:lang(ar)…))` rules, which IE11
 * drops whole, so `margin-inline-start: auto` (a button pushed to the right) was lost there.
 */
function physical(root) {
  const side = { start: "left", end: "right" };
  root.walkDecls(/^(text-align|float|clear)$/, (d) => {
    d.value = d.value.replace(/\bstart\b/, "left").replace(/\bend\b/, "right");
  });
  root.walkDecls(/^(margin|padding|inset|border)-inline(-(start|end))?(-(width|style|color))?$/, (d) => {
    const m = /^(margin|padding|inset|border)-inline(?:-(start|end))?(-(?:width|style|color))?$/.exec(d.prop);
    if (!m) return;
    const [, box, which, rest = ""] = m;
    const prop = (s) => (box === "inset" ? s : `${box}-${s}${rest}`);
    if (which) {
      d.prop = prop(side[which]);
      return;
    }
    const [a, b = a] = box === "border" ? [d.value, d.value] : words(d.value);
    d.cloneBefore({ prop: prop("left"), value: a });
    d.cloneBefore({ prop: prop("right"), value: b });
    d.remove();
  });
}

/** The stylesheets as one IE11-readable stylesheet. report gets what could not be converted. */
export function legacyCss(files, report = new Set()) {
  // Variables from every file first: donate.css uses qalam.css's palette.
  const roots = files.map((f) => postcss.parse(readFileSync(f, "utf8"), { from: f }));
  for (const root of roots) physical(root);
  const shared = { vars: {}, locals: {} };
  for (const root of roots) {
    Object.assign(shared.vars, rootVars(root));
    Object.assign(shared.locals, localVars(root));
  }
  let out = "p,h1,h2,h3,h4,h5,ul,ol,dl,dd,figure,blockquote,fieldset{margin:0}\n";
  for (const root of roots) {
    convert(root, report, shared);
    out += root.toString() + "\n";
  }
  out = still(out);
  const { code } = transform({
    filename: "qalamly-legacy.css",
    code: Buffer.from(out),
    minify: true,
    errorRecovery: true,
    targets: { ie: 11 << 16 },
  });
  // Lightning CSS writes Edge's ::-ms-input-placeholder; IE11 reads only :-ms-input-placeholder and
  // drops the rule otherwise.
  return code.toString().replace(/::-ms-input-placeholder/g, ":-ms-input-placeholder");
}
