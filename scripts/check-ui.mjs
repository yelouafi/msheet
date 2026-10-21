import {existsSync, readFileSync, readdirSync, writeFileSync} from "node:fs";
import {basename, join, relative} from "node:path";
import {pathToFileURL} from "node:url";

// UI drift check (docs/ui-shell.md, "Drift checks"), run as a ratchet.
//
// Scans non-test .ts/.tsx files under apps/msheet/src/ui (skipping __tests__ directories and *.test.* files).
// Matching is textual: each rule is a regex over source lines; lines whose trimmed text starts with `//`, `/*` or
// `*` are treated as comments and skipped. Rules, counted per file (one count per occurrence):
//   raw-color                Tailwind palette color classes (bg-gray-300, hover:text-blue-600, border-b-gray-200),
//                            bg/text/border-white|black, arbitrary hex classes (bg-[#fff]) and quoted hex colors
//                            ("#1a73e8" in class strings or style objects)
//   arbitrary-type           text-[<n>px|rem|pt]
//   arbitrary-z              z-[...] and numeric z-<n> (z-(--layer-...) is the allowed form)
//   arbitrary-radius-shadow  rounded-[...] (including side/corner forms) and shadow-[...]
//   backdrop                 a line holding both `fixed` and `inset-0` class tokens (hand-written backdrop)
//   dialog-role              role="dialog" / role: "dialog" (or alertdialog) and aria-modal
//   details-menu             <details elements
//   icon-import              imports of an icon library (@tabler/icons-react, lucide-react, react-icons, ...)
//   language-context         createContext in a *-ui-language.tsx file, or any createContext<DisplayLanguageSetting>
// Exempt: apps/msheet/src/ui/kit/** and apps/msheet/src/ui/controls/** (all rules); apps/msheet/src/ui/icons.tsx
// (icon-import only).
//
// Baseline: scripts/check-ui-baseline.json, {"<repo-relative file>": {"<rule>": count}}. The check fails when a
// file/rule count exceeds its baseline (a file missing from the baseline has a baseline of zero) and notes when
// counts are lower. `--write-baseline` rewrites the baseline from the tree and drops entries that reached zero; it
// refuses to raise a count or add an entry unless `--allow-raise` is also passed. Raising the baseline needs owner
// approval: only the owner passes --allow-raise.

export const rules = ["raw-color", "arbitrary-type", "arbitrary-z", "arbitrary-radius-shadow", "backdrop", "dialog-role", "details-menu", "icon-import", "language-context"];

export const scanDir = "apps/msheet/src/ui";
export const baselineFile = "scripts/check-ui-baseline.json";

const PALETTE = "slate|gray|zinc|neutral|stone|red|orange|amber|yellow|lime|green|emerald|teal|cyan|sky|blue|indigo|violet|purple|fuchsia|pink|rose";
const COLOR_PREFIX = "bg|text|border(?:-[xytrbse])?|ring|outline|fill|stroke|divide|accent|from|to|via|shadow|placeholder|caret|decoration";
const ICON_LIBS = "@tabler/icons-react|lucide-react|react-icons|@heroicons/react|@radix-ui/react-icons|@phosphor-icons/react|react-feather";
const B = "(?<![\\w-])"; // token start
const E = "(?![\\w-])"; // token end

const patterns = {
  "raw-color": [
    new RegExp(`${B}(?:${COLOR_PREFIX})-(?:${PALETTE})-\\d{2,3}${E}`, "g"),
    new RegExp(`${B}(?:bg|text|border(?:-[xytrbse])?)-(?:white|black)${E}`, "g"),
    /-\[#[0-9a-fA-F]{3,8}\]/g,
    /(["'`])#[0-9a-fA-F]{3,8}\1/g,
  ],
  "arbitrary-type": [new RegExp(`${B}text-\\[\\d*\\.?\\d+(?:px|rem|pt)\\]`, "g")],
  "arbitrary-z": [new RegExp(`${B}-?z-\\[[^\\]]*\\]`, "g"), new RegExp(`${B}-?z-\\d+${E}`, "g")],
  "arbitrary-radius-shadow": [new RegExp(`${B}(?:rounded(?:-(?:[trbl]|[se]|tl|tr|bl|br|ss|se|es|ee))?|shadow)-\\[`, "g")],
  "dialog-role": [/role\s*(?:=\s*\{?|:\s*)["'](?:alert)?dialog["']/g, /aria-modal/g, /ariaModal/g],
  "details-menu": [/<details(?![\w-])/g],
  "icon-import": [new RegExp(`(?:from\\s*|import\\s*\\(?\\s*|require\\s*\\(\\s*)["'](?:${ICON_LIBS})(?:/[^"']*)?["']`, "g")],
};
const backdropFixed = new RegExp(`${B}fixed${E}`);
const backdropInset = new RegExp(`${B}inset-0(?![\\w.-])`);

const isComment = line => /^\s*(?:\/\/|\/\*|\*)/.test(line);

/** Violations in one file's source: {rule: [line numbers, one per occurrence]}, empty rules omitted. */
export function scanSource(file, text) {
  const found = {};
  const add = (rule, line) => (found[rule] ??= []).push(line);
  const languageFile = /-ui-language\.tsx$/.test(basename(file));
  text.split(/\r?\n/).forEach((line, index) => {
    if (isComment(line)) return;
    const lineNo = index + 1;
    for (const [rule, regexes] of Object.entries(patterns)) {
      for (const regex of regexes) for (const _ of line.matchAll(regex)) add(rule, lineNo);
    }
    if (backdropFixed.test(line) && backdropInset.test(line)) add("backdrop", lineNo);
    const contexts = languageFile ? line.matchAll(/createContext\s*[<(]/g) : line.matchAll(/createContext\s*<\s*DisplayLanguageSetting\b/g);
    for (const _ of contexts) add("language-context", lineNo);
  });
  for (const lines of Object.values(found)) lines.sort((a, b) => a - b);
  return found;
}

export const isScannedFile = file => file.startsWith(`${scanDir}/`) && /\.tsx?$/.test(file) && !/\.d\.ts$/.test(file) && !/(^|\/)__tests__\//.test(file) && !/\.test\./.test(basename(file));

export function isExempt(file, rule) {
  if (file.startsWith(`${scanDir}/kit/`) || file.startsWith(`${scanDir}/controls/`)) return true;
  return rule === "icon-import" && file === `${scanDir}/icons.tsx`;
}

function listFiles(root, dir) {
  const abs = join(root, dir);
  if (!existsSync(abs)) return [];
  const out = [];
  for (const entry of readdirSync(abs, {withFileTypes: true})) {
    const rel = `${dir}/${entry.name}`;
    if (entry.isDirectory()) out.push(...listFiles(root, rel));
    else if (entry.isFile()) out.push(rel);
  }
  return out;
}

/** Current violations under root: {file: {rule: [line numbers]}}, exempt and empty entries omitted. */
export function collect(root) {
  const result = {};
  for (const file of listFiles(root, scanDir).filter(isScannedFile).sort()) {
    const found = scanSource(file, readFileSync(join(root, file), "utf8"));
    for (const rule of Object.keys(found).sort()) {
      if (isExempt(file, rule)) continue;
      (result[file] ??= {})[rule] = found[rule];
    }
  }
  return result;
}

const sorted = object => Object.fromEntries(Object.keys(object).sort().map(key => [key, object[key]]));
export const toCounts = violations => sorted(Object.fromEntries(Object.entries(violations).map(([file, byRule]) => [file, sorted(Object.fromEntries(Object.entries(byRule).map(([rule, lines]) => [rule, lines.length])))])));

/** Compare current violations with a baseline of counts. */
export function compare(violations, baseline) {
  const raised = [];
  const lowered = [];
  const keys = new Set();
  for (const [file, byRule] of Object.entries(violations)) for (const rule of Object.keys(byRule)) keys.add(`${file}\0${rule}`);
  for (const [file, byRule] of Object.entries(baseline)) for (const rule of Object.keys(byRule)) keys.add(`${file}\0${rule}`);
  for (const key of [...keys].sort()) {
    const [file, rule] = key.split("\0");
    const lines = violations[file]?.[rule] ?? [];
    const allowed = baseline[file]?.[rule] ?? 0;
    const entry = {file, rule, count: lines.length, baseline: allowed, lines};
    if (lines.length > allowed) raised.push(entry);
    else if (lines.length < allowed) lowered.push(entry);
  }
  return {raised, lowered};
}

const describe = ({file, rule, count, baseline, lines}) => `  ${file}  ${rule}: ${count} > baseline ${baseline} (lines ${lines.slice(0, 5).join(", ")}${lines.length > 5 ? ", ..." : ""})`;

/** Run the check. Returns {code, output}; writes the baseline only for --write-baseline. */
export function run({root, argv = []}) {
  const baselinePath = join(root, baselineFile);
  const baseline = existsSync(baselinePath) ? JSON.parse(readFileSync(baselinePath, "utf8")) : {};
  const violations = collect(root);
  const {raised, lowered} = compare(violations, baseline);
  const out = [];
  if (argv.includes("--write-baseline")) {
    if (raised.length && !argv.includes("--allow-raise")) {
      out.push(`check:ui: refusing to raise the baseline (owner approval needed; pass --allow-raise):`, ...raised.map(describe));
      return {code: 1, output: out.join("\n")};
    }
    writeFileSync(baselinePath, `${JSON.stringify(toCounts(violations), null, 2)}\n`);
    out.push(`check:ui: wrote ${relative(root, baselinePath)} (${raised.length} raised, ${lowered.length} lowered)`);
    return {code: 0, output: out.join("\n")};
  }
  if (raised.length) {
    out.push(`check:ui: ${raised.length} UI drift violation(s) above baseline (docs/ui-shell.md, "Design system"):`, ...raised.map(describe));
    return {code: 1, output: out.join("\n")};
  }
  out.push("check:ui: ok");
  if (lowered.length) out.push(`check:ui: ${lowered.length} count(s) are below the baseline; lower it with \`npm run check:ui -- --write-baseline\`.`);
  return {code: 0, output: out.join("\n")};
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? "").href) {
  const {root} = await import("./workspaces.mjs");
  const {code, output} = run({root, argv: process.argv.slice(2)});
  (code ? console.error : console.log)(output);
  process.exit(code);
}
