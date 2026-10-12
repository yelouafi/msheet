import test from "node:test";
import assert from "node:assert/strict";
import {beforeGridUsableFiles, measureJavaScript} from "./check-build-budgets.mjs";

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
