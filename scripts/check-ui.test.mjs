import test from "node:test";
import assert from "node:assert/strict";
import {mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {dirname, join} from "node:path";
import {collect, run, scanSource} from "./check-ui.mjs";

const UI = "apps/msheet/src/ui";
const scan = (code, file = `${UI}/Feature.tsx`) => Object.fromEntries(Object.entries(scanSource(file, code)).map(([rule, lines]) => [rule, lines.join(",")]));

function tree(files, baseline) {
  const root = mkdtempSync(join(tmpdir(), "check-ui-"));
  for (const [file, text] of Object.entries(files)) {
    mkdirSync(dirname(join(root, file)), {recursive: true});
    writeFileSync(join(root, file), text);
  }
  if (baseline) {
    mkdirSync(join(root, "scripts"), {recursive: true});
    writeFileSync(join(root, "scripts/check-ui-baseline.json"), JSON.stringify(baseline));
  }
  return root;
}
const readBaseline = root => JSON.parse(readFileSync(join(root, "scripts/check-ui-baseline.json"), "utf8"));
const withTree = (files, baseline, body) => {
  const root = tree(files, baseline);
  try { body(root); } finally { rmSync(root, {recursive: true, force: true}); }
};

test("raw-color flags palette classes, white/black, arbitrary and quoted hex", () => {
  assert.deepEqual(scan(`<div className="bg-gray-50 hover:text-blue-600 border-b-gray-200 ring-red-500/40" />`), {"raw-color": "1,1,1,1"});
  assert.deepEqual(scan(`<div className="bg-white text-black border-white/50" />`), {"raw-color": "1,1,1"});
  assert.deepEqual(scan(`const a = "text-[#1a73e8]";\nconst s = {color: "#fff"};`), {"raw-color": "1,2"});
});
test("raw-color ignores semantic tokens and near-misses", () => {
  assert.deepEqual(scan(`<div className="bg-surface-muted text-fg-muted border-border-strong bg-accent text-accent-fg ring-focus" />`), {});
  assert.deepEqual(scan(`const x = "debug-gray-300 bg-gray-1 text-white-ish"; const id = "#section-1"; const url = "a#fff";`), {});
});
test("arbitrary-type flags px/rem/pt sizes only", () => {
  assert.deepEqual(scan(`<p className="text-[11px] text-[0.8rem] text-[9pt]" />`), {"arbitrary-type": "1,1,1"});
  assert.deepEqual(scan(`<p className="text-body text-caption text-xs text-[var(--x)]" />`), {});
});
test("arbitrary-z flags z-[...] and numeric z-<n>, not the layer form", () => {
  assert.deepEqual(scan(`<div className="z-[125] -z-10 z-50" />`), {"arbitrary-z": "1,1,1"});
  assert.deepEqual(scan(`<div className="z-(--layer-modal) z-auto size-z-10" />`), {});
});
test("arbitrary-radius-shadow flags rounded-[...] and shadow-[...]", () => {
  assert.deepEqual(scan(`<div className="rounded-[3px] rounded-tl-[2px] shadow-[0_1px_2px_black]" />`), {"arbitrary-radius-shadow": "1,1,1"});
  assert.deepEqual(scan(`<div className="rounded-control rounded-popover shadow-popover shadow-dialog rounded" />`), {});
});
test("backdrop flags a line with fixed and inset-0 in any order", () => {
  assert.deepEqual(scan(`<div className="fixed inset-0 bg-black/20" />\n<div className="inset-0 z-(--layer-modal) fixed" />`), {"backdrop": "1,2", "raw-color": "1"});
  assert.deepEqual(scan(`<div className="fixed top-0" />\n<div className="absolute inset-0" />\n<div className="fixed inset-0.5" />`), {});
});
test("dialog-role flags role dialog and aria-modal", () => {
  assert.deepEqual(scan(`<div role="dialog" aria-modal="true" />\nconst p = {role: "alertdialog"};\n<div role={"dialog"} />`), {"dialog-role": "1,1,2,3"});
  assert.deepEqual(scan(`<div role="menu" aria-label="dialog" />`), {});
});
test("details-menu flags <details elements only", () => {
  assert.deepEqual(scan(`<details className="relative">\n<summary />\n</details>`), {"details-menu": "1"});
  assert.deepEqual(scan(`<detailsPanel />\nconst details = 1;`), {});
});
test("icon-import flags icon libraries, not other packages", () => {
  assert.deepEqual(scan(`import {IconX} from "@tabler/icons-react";\nimport {Y} from 'lucide-react';\nconst m = import("react-icons/fa");`), {"icon-import": "1,2,3"});
  assert.deepEqual(scan(`import {Icon} from "./icons";\nimport x from "@msheet/session";`), {});
});
test("language-context flags createContext in *-ui-language.tsx and DisplayLanguageSetting contexts", () => {
  assert.deepEqual(scan(`export const C = createContext<Strings>(en);`, `${UI}/chart-ui-language.tsx`), {"language-context": "1"});
  assert.deepEqual(scan(`const L = createContext<DisplayLanguageSetting>("en");`), {"language-context": "1"});
  assert.deepEqual(scan(`const S = createContext<Selection | null>(null);`), {});
});
test("comment lines are ignored", () => {
  assert.deepEqual(scan(`// bg-gray-300 z-50\n/* role="dialog" */\n * <details>`), {});
});

test("kit/ and controls/ are exempt, icons.tsx only for icon-import, tests are skipped", () => {
  withTree({
    [`${UI}/kit/Button.tsx`]: `<b className="bg-gray-50 z-10" />`,
    [`${UI}/controls/ReferenceField.tsx`]: `<div role="dialog" />`,
    [`${UI}/icons.tsx`]: `import {IconX} from "@tabler/icons-react";\n<i className="text-gray-500" />`,
    [`${UI}/app-menu-icons.tsx`]: `import {IconY} from "@tabler/icons-react";`,
    [`${UI}/__tests__/A.test.tsx`]: `<b className="bg-gray-50" />`,
    [`${UI}/B.dom.test.tsx`]: `<b className="bg-gray-50" />`,
    [`${UI}/style.css`]: `.a { color: #fff; }`,
  }, undefined, root => {
    assert.deepEqual(collect(root), {
      [`${UI}/app-menu-icons.tsx`]: {"icon-import": [1]},
      [`${UI}/icons.tsx`]: {"raw-color": [2]},
    });
  });
});

const feature = `${UI}/Feature.tsx`;
test("equal counts pass without a note", () => {
  withTree({[feature]: `<div className="bg-gray-50 text-gray-500" />`}, {[feature]: {"raw-color": 2}}, root => {
    assert.deepEqual(run({root}), {code: 0, output: "check:ui: ok"});
  });
});
test("a raised count fails with file, rule, counts and lines", () => {
  withTree({[feature]: `<div className="bg-gray-50" />\n<p className="text-gray-500 z-10" />`}, {[feature]: {"raw-color": 1, "arbitrary-z": 1}}, root => {
    const {code, output} = run({root});
    assert.equal(code, 1);
    assert.deepEqual(output.split("\n").slice(1), [`  ${feature}  raw-color: 2 > baseline 1 (lines 1, 2)`]);
  });
});
test("a new file with a violation fails", () => {
  withTree({[feature]: `<div className="bg-gray-50" />`, [`${UI}/New.tsx`]: `<div role="dialog" />`}, {[feature]: {"raw-color": 1}}, root => {
    const {code, output} = run({root});
    assert.equal(code, 1);
    assert.deepEqual(output.split("\n").slice(1), [`  ${UI}/New.tsx  dialog-role: 1 > baseline 0 (lines 1)`]);
  });
});
test("a lower count passes with a note that the baseline can be lowered", () => {
  withTree({[feature]: `<div className="bg-gray-50" />`}, {[feature]: {"raw-color": 3}, [`${UI}/Gone.tsx`]: {"backdrop": 1}}, root => {
    assert.deepEqual(run({root}), {code: 0, output: "check:ui: ok\ncheck:ui: 2 count(s) are below the baseline; lower it with `npm run check:ui -- --write-baseline`."});
  });
});
test("--write-baseline refuses to raise or add entries without --allow-raise", () => {
  const baseline = {[feature]: {"raw-color": 1}};
  withTree({[feature]: `<div className="bg-gray-50 text-gray-500 z-10" />`}, baseline, root => {
    const {code, output} = run({root, argv: ["--write-baseline"]});
    assert.equal(code, 1);
    assert.deepEqual(output.split("\n").slice(1), [`  ${feature}  arbitrary-z: 1 > baseline 0 (lines 1)`, `  ${feature}  raw-color: 2 > baseline 1 (lines 1, 1)`]);
    assert.deepEqual(readBaseline(root), baseline);
    assert.equal(run({root, argv: ["--write-baseline", "--allow-raise"]}).code, 0);
    assert.deepEqual(readBaseline(root), {[feature]: {"arbitrary-z": 1, "raw-color": 2}});
  });
});
test("--write-baseline lowers counts, drops zero entries and sorts keys", () => {
  withTree({[`${UI}/Z.tsx`]: `<div className="z-10 bg-gray-50" />`, [feature]: `<div />`},
    {[feature]: {"raw-color": 2}, [`${UI}/Z.tsx`]: {"raw-color": 1, "arbitrary-z": 4, "backdrop": 1}}, root => {
      assert.equal(run({root, argv: ["--write-baseline"]}).code, 0);
      const text = readFileSync(join(root, "scripts/check-ui-baseline.json"), "utf8");
      assert.equal(text, `${JSON.stringify({[`${UI}/Z.tsx`]: {"arbitrary-z": 1, "raw-color": 1}}, null, 2)}\n`);
    });
});
