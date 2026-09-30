import {test} from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import {auditLegacyWorkbookImports} from "./audit-legacy-workbook-imports.mjs";

function fixture(t, files) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "msheet-retirement-"));
  t.after(() => fs.rmSync(root, {recursive: true, force: true}));
  for (const dir of ["apps", "packages"]) fs.mkdirSync(path.join(root, dir));
  for (const [name, text] of Object.entries(files)) {
    const file = path.join(root, name);
    fs.mkdirSync(path.dirname(file), {recursive: true});
    fs.writeFileSync(file, text);
  }
  return root;
}

test("allows replacement imports and historical mentions without treating strings as consumers", t => {
  const root = fixture(t, {"apps/app.ts": `
    import {createWorkbookRuntime} from "@msheet/workbook-runtime";
    // Previous import from "@msheet/workbook" is retired.
    const documentation = "@msheet/workbook";
  `});
  const report = auditLegacyWorkbookImports(root);
  assert.deepEqual(report.imports, []);
  assert.deepEqual(report.manifests, []);
  assert.deepEqual(report.retiredPaths, []);
});

test("finds value, type, reexport and deferred consumers, including tests", t => {
  const root = fixture(t, {"packages/session/src/__tests__/consumer.ts": `
    import {SpreadsheetEngine} from "@msheet/workbook";
    import type {WorkbookDocument} from "@msheet/workbook";
    export * from "@msheet/workbook/internal";
    type Old = import("@msheet/workbook").WorkbookDocument;
    import OldEngine = require("@msheet/workbook");
    const deferred = import("@msheet/workbook");
    const common = require("@msheet/workbook");
  `});
  const report = auditLegacyWorkbookImports(root);
  assert.equal(report.imports.length, 7);
  assert.ok(report.imports.every(entry => entry.responsibility === "test-oracle-or-fixture"));
  assert.deepEqual(report.imports.map(entry => entry.syntax), ["import", "import", "export", "import-type", "import-equals", "dynamic-import-or-require", "dynamic-import-or-require"]);
  assert.deepEqual(report.imports[1].bindings, [{name: "WorkbookDocument", kind: "type"}]);
});

test("detects a restored implementation even without imports or a package manifest", t => {
  const root = fixture(t, {"packages/workbook/src/engine.ts": "export class SpreadsheetEngine {}"});
  const report = auditLegacyWorkbookImports(root);
  assert.deepEqual(report.imports, []);
  assert.deepEqual(report.manifests, []);
  assert.deepEqual(report.retiredPaths, ["packages/workbook"]);
});

test("detects relocated legacy package identity and all dependency sections", t => {
  const root = fixture(t, {
    "packages/renamed/package.json": JSON.stringify({name: "@msheet/workbook"}),
    "apps/msheet/package.json": JSON.stringify({name: "@msheet/app", ...Object.fromEntries(
      ["dependencies", "devDependencies", "peerDependencies", "optionalDependencies"].map(section => [section, {"@msheet/workbook": "1.0.0"}]))}),
  });
  const report = auditLegacyWorkbookImports(root);
  assert.deepEqual(report.manifests.map(entry => entry.section).sort(), ["dependencies", "devDependencies", "name", "optionalDependencies", "peerDependencies"]);
  assert.deepEqual(report.retiredPaths, []);
});
