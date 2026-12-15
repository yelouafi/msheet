import test from "node:test";
import assert from "node:assert/strict";
import {importerGraph, relatedTests, relativeImports, resolveImport, selectTests, selectTestsWithFallback} from "./mutation/related-tests.mjs";
import {mutationExitCode, parseHunkRanges, parseMutationArgs, realMutantCount, runMutation} from "./mutation.mjs";
import {countStatuses, formatSurvivor, groupByWorkspace, survivorsFromReport} from "./mutation/report.mjs";

const files = {
  "/p/src/target.ts": "export const a = 1;",
  "/p/src/user.ts": "import {a} from './target.js';",
  "/p/src/__tests__/user.test.ts": "import {x} from '../user';",
  "/p/src/__tests__/direct.test.ts": "import {a} from '../target';",
  "/p/src/index.ts": "export * from './target';",
  "/p/src/__tests__/barrel.test.ts": "import * as all from '../index';",
  "/p/src/__tests__/unrelated.test.ts": "import {y} from '../other';",
  "/p/src/other.ts": "export const y = 2;",
};
const graph = importerGraph(files, file => file in files);

test("extracts relative static, dynamic and re-export imports", () => {
  assert.deepEqual(relativeImports("import a from './a'; export * from '../b'; await import('./c'); import d from 'pkg';"), ["./a", "../b", "./c"]);
});
test("resolves .js specifiers and directory indexes", () => {
  assert.equal(resolveImport("/p/src/user.ts", "./target.js", file => file in files), "/p/src/target.ts");
  assert.equal(resolveImport("/p/src/__tests__/b.test.ts", "..", file => file === "/p/src/index.ts"), "/p/src/index.ts");
});
test("selects tests that import the target directly or transitively", () => {
  assert.deepEqual(selectTests(graph, ["/p/src/target.ts"]), ["/p/src/__tests__/direct.test.ts", "/p/src/__tests__/user.test.ts"]);
});
test("never selects capacity regressions named *.large.test.ts", () => {
  const sources = {"/p/src/target.ts": "", "/p/src/__tests__/a.test.ts": "import '../target';", "/p/src/__tests__/big.large.test.ts": "import '../target';"};
  assert.deepEqual(selectTests(importerGraph(sources, file => file in sources), ["/p/src/target.ts"]), ["/p/src/__tests__/a.test.ts"]);
});
test("strict selection stops at barrel files instead of selecting every test", () => {
  assert.ok(!selectTests(graph, ["/p/src/target.ts"]).includes("/p/src/__tests__/barrel.test.ts"));
  assert.deepEqual(selectTestsWithFallback(graph, "/p/src/target.ts"), {tests: ["/p/src/__tests__/direct.test.ts", "/p/src/__tests__/user.test.ts"], viaBarrel: false});
});
test("falls back to following barrels when strict selection finds nothing", () => {
  const barrelOnly = importerGraph({
    "/p/src/window.ts": "export const w = 1;",
    "/p/src/index.ts": "export * from './window';",
    "/p/src/__tests__/entry.test.ts": "import {w} from '../index';",
  }, () => true);
  assert.deepEqual(selectTestsWithFallback(barrelOnly, "/p/src/window.ts"), {tests: ["/p/src/__tests__/entry.test.ts"], viaBarrel: true});
});
test("grid-layout window-layout.ts is found through its package entry point", () => {
  const pkg = new URL("../packages/grid-layout", import.meta.url).pathname;
  const {byTarget, viaBarrel} = relatedTests(pkg, ["src/window-layout.ts"]);
  assert.ok(byTarget["src/window-layout.ts"].includes("src/__tests__/window-layout.test.ts"));
  assert.deepEqual(viaBarrel, ["src/window-layout.ts"]);
});
test("a target without importing tests selects none", () => {
  assert.deepEqual(selectTests(graph, ["/p/src/other.ts"]), ["/p/src/__tests__/unrelated.test.ts"]);
  assert.deepEqual(selectTests(graph, ["/p/src/__tests__/nope.ts"]), []);
});

test("groups repo files by workspace with package-relative paths", () => {
  const workspaces = [{name: "@a/core", dir: "packages/core"}, {name: "@a/app", dir: "apps/app"}];
  const {groups, unowned} = groupByWorkspace(workspaces, ["packages/core/src/a.ts", "packages/core/src/b.ts", "apps/app/src/c.tsx", "tools/x.ts"]);
  assert.deepEqual(groups.get("@a/core").files, ["src/a.ts", "src/b.ts"]);
  assert.deepEqual(groups.get("@a/app").files, ["src/c.tsx"]);
  assert.deepEqual(unowned, ["tools/x.ts"]);
});

const report = {files: {"src/a.ts": {
  source: "const x = a > b;\nconst y = 1;",
  mutants: [
    {mutatorName: "EqualityOperator", replacement: "a >= b", status: "Survived", location: {start: {line: 1, column: 11}, end: {line: 1, column: 16}}},
    {mutatorName: "NumericLiteral", replacement: "2", status: "NoCoverage", location: {start: {line: 2, column: 11}, end: {line: 2, column: 12}}},
    {mutatorName: "EqualityOperator", replacement: "a < b", status: "Killed", location: {start: {line: 1, column: 11}, end: {line: 1, column: 16}}},
  ],
}}};
test("lists survived and uncovered mutants only, in file:line order", () => {
  const rows = survivorsFromReport(report, "packages/p/");
  assert.deepEqual(rows.map(formatSurvivor), [
    "packages/p/src/a.ts:1  EqualityOperator  a > b → a >= b",
    "packages/p/src/a.ts:2  NumericLiteral  1 → 2  [no coverage]",
  ]);
  assert.deepEqual(countStatuses(report), {Survived: 1, NoCoverage: 1, Killed: 1});
});

test("parses repeatable --allow-untested, --base and positional files", () => {
  assert.deepEqual(parseMutationArgs(["--base", "main", "--allow-untested", "a.ts", "b.ts", "--allow-untested", "c.ts"]), {base: "main", allowUntested: ["a.ts", "c.ts"], budgetMinutes: 15, wholeFiles: false, selectionOnly: false, files: ["b.ts"]});
  assert.throws(() => parseMutationArgs(["--allow-untested"]), /requires a file/);
});
test("ignored-only mutants do not count as real mutants", () => {
  assert.equal(realMutantCount({mutants: [{status: "Ignored"}, {status: "Ignored"}]}), 0);
  assert.equal(realMutantCount({mutants: [{status: "Ignored"}, {status: "Killed"}]}), 1);
  assert.equal(realMutantCount(undefined), 0);
});

// runMutation with every effect stubbed.
const workspaces = [{name: "@msheet/pkg", dir: "packages/pkg"}];
const mutant = (status, line = 1) => ({mutatorName: "M", replacement: "x", status, location: {start: {line, column: 1}, end: {line, column: 2}}});
const fileReport = (...statuses) => ({source: "a\nb\nc\nd", mutants: statuses.map((status, i) => mutant(status, i + 1))});
function stubbed({related, report, strykerStatus = 0}) {
  const lines = [], ran = [];
  return {lines, ran, effects: {
    log: line => lines.push(line),
    readWorkspaces: () => ({workspaces}),
    changedFiles: () => [],
    exists: () => true,
    relatedTests: (pkgDir, files) => ({byTarget: Object.fromEntries(files.map(file => [file, related[file] ?? []])), viaBarrel: []}),
    writeConfig: () => {},
    removeReport: () => {},
    readReport: () => report,
    runStryker: (config, cwd, tests) => { ran.push(tests); return strykerStatus; },
    concurrency: 2,
  }};
}
test("runMutation reports survivors without failing the exit code", async () => {
  const {effects, lines} = stubbed({related: {"src/a.ts": ["src/a.test.ts"]}, report: {files: {"src/a.ts": fileReport("Killed", "Survived")}}});
  const result = await runMutation(["packages/pkg/src/a.ts"], effects);
  assert.equal(result.survivors.length, 1);
  assert.equal(mutationExitCode(result), 0);
  assert.ok(lines.some(line => line.startsWith("Survivors (1)")));
});
test("runMutation says no survivors only for files that generated mutants", async () => {
  const clean = stubbed({related: {"src/a.ts": ["t"]}, report: {files: {"src/a.ts": fileReport("Killed")}}});
  await runMutation(["packages/pkg/src/a.ts"], clean.effects);
  assert.ok(clean.lines.some(line => line.startsWith("No survivors")));
  for (const files of [{}, {"src/a.ts": fileReport("Ignored", "Ignored")}]) {
    const empty = stubbed({related: {"src/a.ts": ["t"]}, report: {files}});
    const result = await runMutation(["packages/pkg/src/a.ts"], empty.effects);
    assert.deepEqual(result.noMutants, ["packages/pkg/src/a.ts"]);
    assert.ok(!empty.lines.some(line => line.startsWith("No survivors")));
    assert.ok(empty.lines.some(line => line.includes("no mutants generated")));
    assert.equal(mutationExitCode(result), 0);
  }
});
test("runMutation is INCOMPLETE (non-zero) for changed sources without related tests", async () => {
  const {effects, lines, ran} = stubbed({related: {"src/a.ts": ["t"]}, report: {files: {"src/a.ts": fileReport("Killed")}}});
  const result = await runMutation(["packages/pkg/src/a.ts", "packages/pkg/src/b.ts"], effects);
  assert.deepEqual(result.noRelatedTests, ["packages/pkg/src/b.ts"]);
  assert.equal(mutationExitCode(result), 1);
  assert.ok(lines.some(line => line.startsWith("INCOMPLETE: untested changed source")));
  assert.deepEqual(ran, [["t"]]);
});
test("--allow-untested clears INCOMPLETE and is listed", async () => {
  const {effects, lines} = stubbed({related: {}, report: undefined});
  const result = await runMutation(["--allow-untested", "packages/pkg/src/types.ts", "packages/pkg/src/types.ts"], effects);
  assert.deepEqual(result.allowedUntested, ["packages/pkg/src/types.ts"]);
  assert.equal(mutationExitCode(result), 0);
  assert.ok(lines.some(line => line.startsWith("Allowed untested")));
});
test("runMutation fails when Stryker fails or writes no report", async () => {
  for (const stub of [{strykerStatus: 1, report: {files: {}}}, {strykerStatus: 0, report: undefined}]) {
    const {effects} = stubbed({related: {"src/a.ts": ["t"]}, ...stub});
    const result = await runMutation(["packages/pkg/src/a.ts"], effects);
    assert.deepEqual(result.failed, ["@msheet/pkg"]);
    assert.equal(mutationExitCode(result), 1);
  }
});
test("runMutation skips deleted source files without calling Stryker", async () => {
  const {effects, ran} = stubbed({related: {}, report: undefined});
  const result = await runMutation(["packages/pkg/src/gone.ts"], {...effects, exists: () => false});
  assert.deepEqual(result.skipped, ["packages/pkg/src/gone.ts"]);
  assert.equal(ran.length, 0);
  assert.equal(mutationExitCode(result), 0);
});

test("changed-line ranges come from the new-file side of each hunk, merged when adjacent", () => {
  const diff = "@@ -3,0 +4,2 @@\n+a\n+b\n@@ -10 +12 @@\n-x\n+y\n@@ -11,2 +13,0 @@\n-z\n@@ -20,1 +14,3 @@\n";
  assert.deepEqual(parseHunkRanges(diff), [[4, 5], [12, 12], [14, 16]]);
  assert.deepEqual(parseHunkRanges("@@ -1 +12 @@\n@@ -2,0 +13,2 @@\n"), [[12, 14]]);
  assert.deepEqual(parseHunkRanges(""), []);
});

test("budget and scope flags parse; a negative budget is refused", () => {
  assert.deepEqual(parseMutationArgs(["--budget-minutes", "0", "--whole-files", "a.ts"]).budgetMinutes, 0);
  assert.equal(parseMutationArgs(["--whole-files"]).wholeFiles, true);
  assert.throws(() => parseMutationArgs(["--budget-minutes", "-1"]));
});

test("changed files mutate only their changed lines; a run over budget is incomplete", async () => {
  const configs = [];
  const result = await runMutation([], {log: () => {},
    readWorkspaces: () => ({workspaces: [{name: "@msheet/p", dir: "packages/p"}]}),
    changedFiles: () => ["packages/p/src/a.ts", "packages/p/src/gone.ts"],
    exists: () => true, hasRuntimeCode: () => true,
    changedLineRanges: (base, file) => file.endsWith("a.ts") ? [[3, 4], [9, 9]] : [],
    relatedTests: (dir, files) => ({byTarget: Object.fromEntries(files.map(f => [f, ["src/__tests__/a.test.ts"]]))}),
    writeConfig: (file, config) => configs.push(config), removeReport: () => {},
    runStryker: async () => "over-budget", readReport: () => undefined, concurrency: 1});
  assert.deepEqual(configs[0].mutate, ["src/a.ts:3-4", "src/a.ts:9-9"]);
  assert.deepEqual(result.noMutants, ["packages/p/src/gone.ts"]);
  assert.deepEqual(result.overBudget, ["@msheet/p"]);
  assert.equal(mutationExitCode(result), 1);
});

test("--selection-only reports untested changed source without running Stryker", async () => {
  const result = await runMutation(["--selection-only"], {log: () => {},
    readWorkspaces: () => ({workspaces: [{name: "@msheet/p", dir: "packages/p"}]}),
    changedFiles: () => ["packages/p/src/a.ts", "packages/p/src/b.ts"],
    exists: () => true, hasRuntimeCode: () => true, changedLineRanges: () => [[1, 1]],
    relatedTests: (dir, files) => ({byTarget: {"src/a.ts": ["src/__tests__/a.test.ts"], "src/b.ts": []}}),
    writeConfig: () => { throw Error("must not configure Stryker"); }, removeReport: () => {},
    runStryker: () => { throw Error("must not run Stryker"); }, readReport: () => undefined, concurrency: 1});
  assert.deepEqual(result.noRelatedTests, ["packages/p/src/b.ts"]);
  assert.equal(result.ran, 0);
  assert.equal(mutationExitCode(result), 1);
});
