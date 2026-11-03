import test from "node:test";
import {spawnSync} from "node:child_process";
import {mkdirSync, mkdtempSync, rmSync, writeFileSync} from "node:fs";
import {tmpdir} from "node:os";
import path from "node:path";
import {fileURLToPath} from "node:url";
import assert from "node:assert/strict";
import {beforeGridUsableFiles, lazySurfaceFailures, lazySurfaceLeaks, measureJavaScript} from "./check-build-budgets.mjs";

const manifest = {
  "index.html": {file: "assets/entry-a.js", isEntry: true,
    imports: ["_static.js", "_preload.js"],
    dynamicImports: ["src/mount-workbook-workspace.tsx", "src/lazy.ts"]},
  "_static.js": {file: "assets/static-b.js", imports: ["_shared.js"]},
  "_preload.js": {file: "assets/preload-c.js"},
  "src/mount-workbook-workspace.tsx": {file: "assets/workspace-d.js", isDynamicEntry: true,
    imports: ["_workspace-dep.js", "_shared.js"], dynamicImports: ["src/lazy.ts"]},
  "_workspace-dep.js": {file: "assets/workspace-dep-e.js", imports: ["_shared.js"]},
  "_shared.js": {file: "assets/shared-f.js", imports: ["_static.js"]},
  "src/lazy.ts": {file: "assets/lazy-g.js", isDynamicEntry: true},
};

test("before-grid closure includes entry preloads and workspace static dependencies once", () => {
  assert.deepEqual(beforeGridUsableFiles(manifest), [
    "assets/entry-a.js", "assets/preload-c.js", "assets/shared-f.js",
    "assets/static-b.js", "assets/workspace-d.js", "assets/workspace-dep-e.js",
  ]);
});

test("all-JS measurement includes unrelated lazy chunks and workers absent from the manifest", () => {
  const assets = [
    {name: "entry-a.js", bytes: 100, gzipBytes: 10},
    {name: "preload-c.js", bytes: 200, gzipBytes: 20},
    {name: "static-b.js", bytes: 300, gzipBytes: 30},
    {name: "workspace-d.js", bytes: 400, gzipBytes: 40},
    {name: "workspace-dep-e.js", bytes: 500, gzipBytes: 50},
    {name: "shared-f.js", bytes: 600, gzipBytes: 60},
    {name: "lazy-g.js", bytes: 700, gzipBytes: 70},
    {name: "worker-h.js", bytes: 800, gzipBytes: 80},
  ];
  assert.deepEqual(measureJavaScript(manifest, assets), {
    javascriptBytes: 3_600, javascriptGzipBytes: 360, beforeGridUsableGzipBytes: 210,
  });
});

test("missing workspace, static manifest dependencies or emitted assets fail the measurement", () => {
  const missingWorkspace = {...manifest};
  delete missingWorkspace["src/mount-workbook-workspace.tsx"];
  assert.throws(() => beforeGridUsableFiles(missingWorkspace), /Missing manifest chunk: src\/mount-workbook-workspace.tsx/);
  const missingDependency = {...manifest};
  delete missingDependency["_shared.js"];
  assert.throws(() => beforeGridUsableFiles(missingDependency), /Missing manifest chunk: _shared.js/);
  assert.throws(() => measureJavaScript(manifest, []), /Missing JavaScript asset: assets\/entry-a.js/);
});

const surfaceManifest = {
  "index.html": {file: "assets/entry.js", isEntry: true, dynamicImports: ["src/mount-workbook-workspace.tsx"]},
  "src/mount-workbook-workspace.tsx": {file: "assets/workspace.js", isDynamicEntry: true, imports: ["_shared.js"],
    dynamicImports: ["src/ui/workspace-lazy-surfaces.ts"]},
  "_shared.js": {file: "assets/shared.js"},
  "src/ui/workspace-lazy-surfaces.ts": {file: "assets/surfaces.js", isDynamicEntry: true, imports: ["_shared.js"]},
};
const app = "/repo/apps/msheet/src";
function surfaceInventory({dialogChunk = "assets/surfaces.js", eagerDialog = false} = {}) {
  return {
    chunks: [
      {fileName: "assets/entry.js", modules: [{id: `${app}/main.tsx`}]},
      {fileName: "assets/workspace.js", modules: [{id: `${app}/mount-workbook-workspace.tsx`}, {id: `${app}/ui/WorkbookWorkspace.tsx`}]},
      {fileName: "assets/shared.js", modules: [{id: `${app}/ui/kit/Button.tsx`}]},
      {fileName: dialogChunk, modules: [{id: `${app}/ui/SettingsDialog.tsx`}, {id: `${app}/ui/SettingsView.tsx`}]},
    ],
    modules: [
      {id: `${app}/main.tsx`, imports: []},
      {id: `${app}/mount-workbook-workspace.tsx`, imports: [`${app}/ui/WorkbookWorkspace.tsx`]},
      {id: `${app}/ui/WorkbookWorkspace.tsx`, imports: [`${app}/ui/kit/Button.tsx`, ...eagerDialog ? [`${app}/ui/SettingsDialog.tsx`] : []],
        dynamicImports: [`${app}/ui/workspace-lazy-surfaces.ts`]},
      // The barrel renders no code, so no chunk lists it; the full module list still has its imports.
      {id: `${app}/ui/workspace-lazy-surfaces.ts`, imports: [`${app}/ui/SettingsDialog.tsx`]},
      {id: `${app}/ui/SettingsDialog.tsx`, imports: [`${app}/ui/SettingsView.tsx`, `${app}/ui/kit/Button.tsx`]},
      {id: `${app}/ui/SettingsView.tsx`, imports: []},
      {id: `${app}/ui/kit/Button.tsx`, imports: []},
    ],
  };
}

test("lazy workspace surfaces: modules only the barrel reaches stay out of before-grid chunks", () => {
  assert.deepEqual(lazySurfaceLeaks(surfaceManifest, surfaceInventory()), {exclusiveModules: 2, eagerSurfaces: [], leaks: [], lazyDependencies: []});
  assert.deepEqual(lazySurfaceLeaks(surfaceManifest, surfaceInventory({dialogChunk: "assets/shared.js"})).leaks.sort(), [
    `${app}/ui/SettingsDialog.tsx (assets/shared.js)`, `${app}/ui/SettingsView.tsx (assets/shared.js)`,
  ]);
});

test("lazy workspace surfaces: a module another retried lazy chunk shares may load before the grid", () => {
  const inventory = surfaceInventory({dialogChunk: "assets/shared.js"});
  const withPanel = {...inventory, modules: [...inventory.modules,
    {id: `${app}/ui/WorkbookNamedRangePanel.tsx`, imports: [`${app}/ui/SettingsView.tsx`]}]};
  assert.deepEqual(lazySurfaceLeaks(surfaceManifest, withPanel).leaks, [`${app}/ui/SettingsDialog.tsx (assets/shared.js)`]);
});

test("lazy workspace surfaces: an eager import of a surface is reported and its modules are no longer lazy-only", () => {
  assert.deepEqual(lazySurfaceLeaks(surfaceManifest, surfaceInventory({eagerDialog: true})),
    {exclusiveModules: 0, eagerSurfaces: [`${app}/ui/SettingsDialog.tsx`], leaks: [], lazyDependencies: []});
});

test("lazy workspace surfaces: leaks, eager surfaces and an empty barrel each fail the budget", () => {
  assert.deepEqual(lazySurfaceFailures(lazySurfaceLeaks(surfaceManifest, surfaceInventory())), []);
  assert.deepEqual(lazySurfaceFailures(lazySurfaceLeaks(surfaceManifest, surfaceInventory({dialogChunk: "assets/shared.js"}))).sort(), [
    `Lazy workspace surface module ships before the grid is usable: ${app}/ui/SettingsDialog.tsx (assets/shared.js)`,
    `Lazy workspace surface module ships before the grid is usable: ${app}/ui/SettingsView.tsx (assets/shared.js)`,
  ]);
  assert.deepEqual(lazySurfaceFailures(lazySurfaceLeaks(surfaceManifest, surfaceInventory({eagerDialog: true}))), [
    "Lazy workspace surfaces: the barrel reaches no lazy-only module.", `Lazy workspace surface imported eagerly: ${app}/ui/SettingsDialog.tsx`,
  ]);
  const inventory = surfaceInventory();
  const emptyBarrel = {...inventory, modules: inventory.modules.map(module => module.id.endsWith("workspace-lazy-surfaces.ts") ? {...module, imports: []} : module)};
  assert.deepEqual(lazySurfaceFailures(lazySurfaceLeaks(surfaceManifest, emptyBarrel)), ["Lazy workspace surfaces: the barrel reaches no lazy-only module."]);
});

test("lazy workspace surfaces: a dependency of a retried chunk that is not loaded before the grid fails the budget", () => {
  const manifest = {...surfaceManifest, "_lazy-shared.js": {file: "assets/lazy-shared.js"},
    "src/ui/workspace-lazy-surfaces.ts": {...surfaceManifest["src/ui/workspace-lazy-surfaces.ts"], imports: ["_shared.js", "_lazy-shared.js"]}};
  const result = lazySurfaceLeaks(manifest, surfaceInventory());
  assert.deepEqual(result.lazyDependencies, ["assets/lazy-shared.js"]);
  const panel = {...surfaceManifest, "_lazy-shared.js": {file: "assets/lazy-shared.js"},
    "src/ui/WorkbookNamedRangePanel.tsx": {file: "assets/names.js", isDynamicEntry: true, imports: ["_shared.js", "_lazy-shared.js"]}};
  assert.deepEqual(lazySurfaceLeaks(panel, surfaceInventory()).lazyDependencies, ["assets/lazy-shared.js"]);
  assert.deepEqual(lazySurfaceFailures(result),
    ["A retried lazy chunk depends on a chunk that is not loaded before the grid (a retry cannot refetch it): assets/lazy-shared.js"]);
});

test("lazy workspace surfaces: a missing barrel or root fails the check", () => {
  const inventory = surfaceInventory();
  assert.throws(() => lazySurfaceLeaks(surfaceManifest, {...inventory, modules: inventory.modules.filter(module => !module.id.endsWith("workspace-lazy-surfaces.ts"))}),
    /Expected one apps\/msheet\/src\/ui\/workspace-lazy-surfaces.ts module in the inventory, found 0/);
  assert.throws(() => lazySurfaceLeaks(surfaceManifest, {...inventory, modules: inventory.modules.filter(module => !module.id.endsWith("main.tsx"))}),
    /Expected one apps\/msheet\/src\/main.tsx module/);
});

// The command itself: a build whose bundles fit every byte budget still fails when a lazy surface leaks.
function runBudgetCommand(inventory) {
  const root = mkdtempSync(path.join(tmpdir(), "msheet-budgets-")), dist = path.join(root, "apps/msheet/dist");
  try {
    mkdirSync(path.join(dist, "assets"), {recursive: true});
    mkdirSync(path.join(dist, ".vite"), {recursive: true});
    for (const file of ["entry.js", "workspace.js", "shared.js", "surfaces.js"]) writeFileSync(path.join(dist, "assets", file), "export {};\n");
    writeFileSync(path.join(dist, ".vite/manifest.json"), JSON.stringify(surfaceManifest));
    writeFileSync(path.join(dist, "runtime-module-inventory.json"), JSON.stringify(inventory));
    return spawnSync(process.execPath, [fileURLToPath(new URL("./check-build-budgets.mjs", import.meta.url))], {cwd: root, encoding: "utf8"});
  } finally {rmSync(root, {recursive: true, force: true});}
}

test("the budget command fails on a lazy surface leak and passes without one", () => {
  const clean = runBudgetCommand(surfaceInventory());
  assert.equal(clean.status, 0, clean.stderr);
  assert.match(clean.stdout, /Production bundle budget passed\./);
  const leaking = runBudgetCommand(surfaceInventory({dialogChunk: "assets/shared.js"}));
  assert.notEqual(leaking.status, 0);
  assert.match(leaking.stderr, /Lazy workspace surface module ships before the grid is usable: \/repo\/apps\/msheet\/src\/ui\/SettingsDialog\.tsx \(assets\/shared\.js\)/);
});
