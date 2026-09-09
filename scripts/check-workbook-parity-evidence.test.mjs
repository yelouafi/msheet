import {test} from "node:test";
import assert from "node:assert/strict";
import {createHash} from "node:crypto";
import {checkParityEvidence} from "./check-workbook-parity-evidence.mjs";
import {auditWorkbookParity} from "./audit-workbook-parity.mjs";
const ref = (file, title) => ({file, title, sourceSha256: "file-hash", bodySha256: "body-hash"});
const files = (...refs) => refs.map(ref => ({file: ref.file, sourceSha256: ref.sourceSha256, tests: [ref]}));
const old = ref("legacy", "keeps content"), replacement = ref("runtime", "keeps content");
const entry = () => ({legacy: old, replacement: [replacement], disposition: "equivalent", assertions: "Asserts retained content", helpers: []});
const check = entries => checkParityEvidence(files(old, ref("other", "still open")), files(replacement), {version: 1, entries}, () => "helper");
test("keeps unmapped baseline obligations visible", () => {
  assert.deepEqual(check([entry()]), {reviewed: 1, total: 2, remaining: [{file: "other", title: "still open"}]});
});
test("rejects changed or missing assertions, source fixtures and duplicate credit", () => {
  for (const property of ["title", "file", "sourceSha256", "bodySha256"]) {
    for (const side of ["legacy", "replacement"]) {
      const value = entry();
      if (side === "legacy") value.legacy = {...old, [property]: "changed"};
      else value.replacement = [{...replacement, [property]: "changed"}];
      assert.throws(() => check([value]), /Unknown|Changed/);
    }
  }
  assert.throws(() => check([entry(), entry()]), /Duplicate/);
  assert.throws(() => check([{...entry(), assertions: ""}]), /Missing review/);
  assert.throws(() => check([{...entry(), replacement: []}]), /Missing review/);
});
test("invalidates reviewed evidence when an imported helper changes", () => {
  const helper = {file: "helper", review: "Owns the JSON fixture", sourceSha256: createHash("sha256").update("helper").digest("hex")};
  assert.equal(check([{...entry(), helpers: [helper]}]).reviewed, 1);
  assert.throws(() => check([{...entry(), helpers: [{...helper, sourceSha256: "changed"}]}]), /Changed helper/);
});

test("inventories migrated domain helpers without admitting legacy workbook tests as replacements", () => {
  const {baseline, replacement} = auditWorkbookParity();
  for (const directory of ["packages/workbook-runtime/src/", "packages/core/src/", "packages/pivot/src/", "packages/data-validation/src/"])
    assert.ok(replacement.some(file => file.file.startsWith(directory)));
  const paths = replacement.map(file => file.file);
  assert.equal(new Set(paths).size, paths.length);
  assert.ok(replacement.every(file => !file.file.startsWith("packages/workbook/")));
  assert.ok(baseline.every(file => file.file.startsWith("packages/workbook/")));
});
