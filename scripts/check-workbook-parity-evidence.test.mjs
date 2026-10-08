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

test("retired source archive preserves baseline identities and rejects corrupt bytes", async () => {
  const {readFileSync} = await import("node:fs");
  const {decodeRetiredWorkbookSources, retiredWorkbookSources} = await import("./retired-workbook-sources.mjs");
  const frozen = JSON.parse(readFileSync(new URL("../docs/workbook-legacy-test-baseline.json", import.meta.url), "utf8"));
  for (const file of frozen.files) {
    const text = retiredWorkbookSources.get(file.file);
    assert.equal(typeof text, "string", file.file);
    assert.equal(createHash("sha256").update(text).digest("hex"), file.sourceSha256, file.file);
  }
  const bytes = Buffer.from("original");
  const file = {path: "packages/workbook/original.ts", base64: bytes.toString("base64"), sha256: createHash("sha256").update(bytes).digest("hex")};
  const archive = {version: 1, encoding: "base64", files: [file]};
  assert.equal(decodeRetiredWorkbookSources(archive).get(file.path), "original");
  assert.throws(() => decodeRetiredWorkbookSources({...archive, files: [{...file, base64: Buffer.from("changed").toString("base64")}]}), /Corrupt/);
  assert.throws(() => decodeRetiredWorkbookSources({...archive, files: [file, file]}), /duplicate/);
});
