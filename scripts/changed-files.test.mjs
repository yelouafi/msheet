import test from "node:test";
import assert from "node:assert/strict";
import {spawnSync} from "node:child_process";
import {mkdirSync, mkdtempSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {changedFiles, isGlobalConfigFile, isLintableTestFile, isSourceFile, isTestFile, ownerWorkspace, parseBaseFlag} from "./changed-files.mjs";

const workspaces = [{name: "@a/app", dir: "apps/app"}, {name: "@a/core", dir: "packages/core"}, {name: "@a/core-extra", dir: "packages/core-extra"}];

test("maps a changed file to the workspace that owns it", () => {
  assert.equal(ownerWorkspace(workspaces, "packages/core/src/x.ts")?.name, "@a/core");
  assert.equal(ownerWorkspace(workspaces, "packages/core-extra/src/x.ts")?.name, "@a/core-extra");
  assert.equal(ownerWorkspace(workspaces, "scripts/x.mjs"), undefined);
});
test("prefers the deepest matching workspace directory", () => {
  const nested = [...workspaces, {name: "@a/inner", dir: "packages/core/inner"}];
  assert.equal(ownerWorkspace(nested, "packages/core/inner/src/x.ts")?.name, "@a/inner");
});
test("selects only production sources under src for mutation", () => {
  assert.equal(isSourceFile("packages/session/src/a.ts"), true);
  assert.equal(isSourceFile("apps/msheet/src/ui/B.tsx"), true);
  assert.equal(isSourceFile("packages/session/src/__tests__/a.test.ts"), false);
  assert.equal(isSourceFile("packages/session/src/__tests__/setup.ts"), false);
  assert.equal(isSourceFile("packages/session/src/types.d.ts"), false);
  assert.equal(isSourceFile("packages/session/vitest.config.ts"), false);
  assert.equal(isSourceFile("scripts/a.mjs"), false);
});
test("lints test files except the bun webview scenario wrappers", () => {
  assert.equal(isTestFile("packages/a/src/__tests__/x.test.ts"), true);
  assert.equal(isLintableTestFile("packages/a/src/__tests__/x.test.ts"), true);
  assert.equal(isLintableTestFile("apps/msheet/tests/webview/x.test.ts"), false);
  assert.equal(isLintableTestFile("packages/a/src/x.ts"), false);
});
test("--base requires a ref", () => {
  assert.equal(parseBaseFlag(["--base", "main"]), "main");
  assert.equal(parseBaseFlag(["a.ts"]), undefined);
  assert.throws(() => parseBaseFlag(["--base"]), /requires a ref/);
});

test("root manifests, lockfile, tsconfig and base vitest/vite configs are global", () => {
  for (const file of ["package.json", "package-lock.json", "tsconfig.json", "tsconfig.base.json", "vitest.config.ts", "vitest.workspace.mts", "vite.config.ts"]) assert.equal(isGlobalConfigFile(file), true, file);
  for (const file of ["packages/a/package.json", "packages/a/tsconfig.json", "apps/msheet/vite.config.ts", "scripts/x.mjs", "docs/package.json"]) assert.equal(isGlobalConfigFile(file), false, file);
});

test("changedFiles reports modified, added, untracked and deleted paths", () => {
  const dir = mkdtempSync(join(tmpdir(), "changed-files-"));
  try {
    const git = (...args) => { const r = spawnSync("git", args, {cwd: dir, encoding: "utf8"}); assert.equal(r.status, 0, r.stderr); return r.stdout; };
    git("init", "-q");
    git("config", "user.email", "t@example.com"); git("config", "user.name", "t");
    mkdirSync(join(dir, "packages/a/src"), {recursive: true});
    for (const name of ["kept", "modified", "deleted"]) writeFileSync(join(dir, `packages/a/src/${name}.ts`), `export const ${name} = 1;\n`);
    git("add", "."); git("commit", "-q", "-m", "init");
    writeFileSync(join(dir, "packages/a/src/modified.ts"), "export const modified = 2;\n");
    rmSync(join(dir, "packages/a/src/deleted.ts"));
    writeFileSync(join(dir, "packages/a/src/added.ts"), "export const added = 1;\n"); git("add", "packages/a/src/added.ts");
    writeFileSync(join(dir, "packages/a/src/untracked.ts"), "export const untracked = 1;\n");
    const {base, files} = changedFiles("HEAD", dir);
    assert.equal(base, "HEAD");
    assert.deepEqual(files, ["packages/a/src/added.ts", "packages/a/src/deleted.ts", "packages/a/src/modified.ts", "packages/a/src/untracked.ts"]);
    // a deleted path still maps to its workspace
    assert.equal(ownerWorkspace([{name: "@a/a", dir: "packages/a"}], "packages/a/src/deleted.ts")?.name, "@a/a");
  } finally { rmSync(dir, {recursive: true, force: true}); }
});
