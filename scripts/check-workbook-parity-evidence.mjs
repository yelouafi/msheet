import {retiredWorkbookSources} from "./retired-workbook-sources.mjs";
import fs from "node:fs";
import path from "node:path";
import {fileURLToPath} from "node:url";
import {createHash} from "node:crypto";
import {auditWorkbookParity} from "./audit-workbook-parity.mjs";
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const read = file => JSON.parse(fs.readFileSync(path.join(root, file), "utf8"));
const key = ref => `${ref.file}\0${ref.title}\0${ref.bodySha256}`;
function index(files) {
  const result = new Map();
  for (const file of files) for (const test of file.tests) {
    const ref = {...test, file: file.file, sourceSha256: file.sourceSha256};
    if (result.has(key(ref))) throw Error(`Ambiguous test title: ${file.file}: ${test.title}`);
    result.set(key(ref), ref);
  }
  return result;
}
export function checkParityEvidence(baseline, replacement, evidence, readSource) {
  const legacy = index(baseline), current = index(replacement), reviewed = new Set();
  if (evidence.version !== 1 || !Array.isArray(evidence.entries)) throw Error("Invalid evidence schema");
  function verify(ref, lookup) {
    const actual = lookup.get(key(ref));
    if (!actual) throw Error(`Unknown evidence reference: ${ref.file}: ${ref.title}`);
    if (ref.bodySha256 !== actual.bodySha256 || ref.sourceSha256 !== actual.sourceSha256)
      throw Error(`Changed evidence requires review: ${ref.file}: ${ref.title}`);
  }
  for (const entry of evidence.entries) {
    verify(entry.legacy, legacy);
    if (reviewed.has(key(entry.legacy))) throw Error(`Duplicate legacy mapping: ${entry.legacy.title}`);
    if (!["equivalent", "api-migration"].includes(entry.disposition) || typeof entry.assertions !== "string" || !entry.assertions.trim()
      || !Array.isArray(entry.replacement) || !entry.replacement.length || !Array.isArray(entry.helpers))
      throw Error(`Missing review: ${entry.legacy.title}`);
    for (const ref of entry.replacement) verify(ref, current);
    for (const helper of entry.helpers) {
      if (typeof helper.review !== "string" || !helper.review.trim()) throw Error(`Missing helper review: ${helper.file}`);
      if (createHash("sha256").update(readSource(helper.file)).digest("hex") !== helper.sourceSha256)
        throw Error(`Changed helper requires review: ${helper.file}`);
    }
    reviewed.add(key(entry.legacy));
  }
  return {reviewed: reviewed.size, total: legacy.size,
    remaining: [...legacy.values()].filter(ref => !reviewed.has(key(ref))).map(({file, title}) => ({file, title}))};
}
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const result = checkParityEvidence(read("docs/workbook-legacy-test-baseline.json").files,
    auditWorkbookParity().replacement, read("docs/workbook-runtime-parity-evidence.json"),
    file => retiredWorkbookSources.get(file) ?? fs.readFileSync(path.join(root, file)));
  console.log(process.argv.includes("--json") ? JSON.stringify(result, null, 2)
    : `Workbook parity evidence: ${result.reviewed}/${result.total} reviewed; ${result.remaining.length} remain open.`);
  if (process.argv.includes("--require-complete") && result.remaining.length) process.exitCode = 1;
}
