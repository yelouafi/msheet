import {test} from "node:test";
import assert from "node:assert/strict";
import path from "node:path";
import {publicationBoundaryIssues} from "./workbook-publication-boundary.mjs";
const root = path.resolve("/tmp/publication-boundary-fixture");
const file = path.join(root, "packages/workbook-runtime/src/prepare-example.ts");

test("allows the coordinator and type-only version/history dependencies", () => {
  assert.deepEqual(publicationBoundaryIssues(root, path.join(root, "packages/workbook-runtime/src/internal/command-coordinator.ts"), 'import {VersionStore} from "./version-store";'), []);
  assert.deepEqual(publicationBoundaryIssues(root, file, `
    import type {Version} from "./internal/version-store";
    import {type Commit, type ReversibleChange} from "./internal/version-store";
    export type {Version} from "./internal/version-store";
    export {type Commit} from "./internal/version-store";
    type Version = import("./internal/version-store").Version;
    // import {VersionStore} from "./internal/version-store";
    const description = 'import("./internal/version-store")';
  `), []);
});

for (const source of [
  'import {VersionStore as Store} from "./internal/version-store";',
  'import {type Version, VersionStore} from "./internal/version-store.ts";',
  'import * as store from "./internal/version-store.js";',
  'import "./internal/version-store";',
  'export {VersionStore} from "./internal/version-store";',
  'export * from "./internal/version-store";',
  'const store = await import("./internal/version-store");',
  'const store = require("./internal/version-store");',
  'import Store = require("./internal/version-store");',
  'import {VersionStore} from "@msheet/workbook-runtime/internal/version-store";',
]) test(`rejects publication authority outside the coordinator: ${source}`, () => {
  const issues = publicationBoundaryIssues(root, file, source);
  assert.equal(issues.length, 1);
  assert.match(issues[0], /only the command coordinator/);
});
