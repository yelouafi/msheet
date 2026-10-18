import assert from "node:assert/strict";
import {mkdir, writeFile} from "node:fs/promises";
import {resolve} from "node:path";

const here = import.meta.dir, root = resolve(here, "../../../../..");
const output = resolve(root, ".tmp/calculated-representation");
await mkdir(output, {recursive: true});
const run = (cmd, timeout = 180_000) => {
  const result = Bun.spawnSync({cmd, cwd: root, stdout: "pipe", stderr: "pipe", timeout});
  const stdout = new TextDecoder().decode(result.stdout).trim();
  const stderr = new TextDecoder().decode(result.stderr).trim();
  if (result.exitCode !== 0) throw Error(`${cmd.join(" ")} failed:\n${stderr}\n${stdout}`);
  return stdout;
};
for (const target of ["browser", "node"])
  for (const diagnostic of ["plain", "diagnostic"])
    for (const mode of ["packed", "reference"])
      run([process.execPath, resolve(here, "build.mjs"), mode, target, diagnostic]);

const browser = [], nodeTiming = [], nodeMemory = [], largeMemory = [], nodeDiagnostic = [], browserDiagnostic = [];
const order = ["packed", "reference", "reference", "packed", "packed", "reference"];
function browserRun(mode, scenario, diagnostic = "plain") {
  const bundle = resolve(output, `${mode}-browser-${diagnostic}.js`);
  return JSON.parse(run([process.execPath, resolve(here, "run-browser.mjs"), bundle, scenario]));
}
function nodeRun(mode, observation, diagnostic = "plain", rows = 100000) {
  const bundle = resolve(output, `${mode}-node-${diagnostic}.js`);
  return JSON.parse(run(["node", ...(observation === "memory" ? ["--expose-gc"] : []),
    bundle, String(rows), observation], 240_000));
}
for (const scenario of ["distinct", "overlap", "repeated"]) {
  let expected;
  for (const mode of order) {
    const result = browserRun(mode, scenario);
    expected ??= result.sha256;
    assert.equal(result.sha256, expected, `${scenario}: browser semantics differ`);
    browser.push(result);
    console.log(JSON.stringify({stage: "browser", scenario, mode, ms: result.ms}));
  }
}
for (const mode of ["packed", "reference"]) {
  const result = browserRun(mode, "distinct", "diagnostic");
  assert.equal(result.sha256, browser.find(item => item.scenario === "distinct").sha256);
  browserDiagnostic.push(result);
}
let nodeSemantics;
let timingRuns = 0;
for (const mode of order) {
  if (timingRuns++) await Bun.sleep(20_000);
  const result = nodeRun(mode, "timing");
  const semantic = [result.initialFingerprint, result.finalFingerprint,
    result.documentDigest, result.phases.at(-1).value];
  nodeSemantics ??= JSON.stringify(semantic);
  assert.equal(JSON.stringify(semantic), nodeSemantics, "Large workbook semantics differ.");
  nodeTiming.push(result);
  console.log(JSON.stringify({stage: "node-timing", mode,
    firstFormulaMs: result.phases.find(phase => phase.name === "formula-0").ms,
    fullMs: result.phases.find(phase => phase.name === "full-recalculation").ms}));
}
for (const mode of order) {
  const result = nodeRun(mode, "memory");
  assert.equal(JSON.stringify([result.initialFingerprint, result.finalFingerprint, result.documentDigest,
    result.phases.find(phase => phase.name === "resource-limit").value]), nodeSemantics);
  nodeMemory.push(result);
  console.log(JSON.stringify({stage: "node-memory", mode, retained: result.withoutHistory.heapUsed,
    withHistory: result.withHistory.heapUsed, peakRss: result.finalMemory.peakRss}));
}
let largeSemantics;
let largeRuns = 0;
for (const mode of ["packed", "reference"]) {
  if (largeRuns++) await Bun.sleep(20_000);
  const result = nodeRun(mode, "memory", "plain", 250000);
  const semantic = JSON.stringify([result.initialFingerprint, result.finalFingerprint,
    result.documentDigest, result.phases.find(phase => phase.name === "resource-limit").value]);
  largeSemantics ??= semantic;
  assert.equal(semantic, largeSemantics, "Large-capacity workbook semantics differ.");
  largeMemory.push(result);
  console.log(JSON.stringify({stage: "large-memory", mode, retained: result.withoutHistory.heapUsed,
    withHistory: result.withHistory.heapUsed, peakRss: result.finalMemory.peakRss}));
}
let diagnosticRuns = 0;
for (const mode of ["packed", "reference"]) {
  if (diagnosticRuns++) await Bun.sleep(20_000);
  const result = nodeRun(mode, "timing", "diagnostic");
  assert.equal(JSON.stringify([result.initialFingerprint, result.finalFingerprint, result.documentDigest,
    result.phases.at(-1).value]), nodeSemantics);
  const total = name => result.phases.reduce((sum, phase) => sum + (phase.counters?.[name] ?? 0), 0);
  assert(total(`${mode}SealCalls`) > 0);
  assert(total(`${mode}FullReads`) + total(`${mode}FieldReads`) > 0);
  nodeDiagnostic.push(result);
}
for (const [name, values] of Object.entries({browser, browserDiagnostic, nodeTiming, nodeMemory, largeMemory, nodeDiagnostic}))
  await writeFile(resolve(output, `${name}.jsonl`), values.map(value => JSON.stringify(value)).join("\n") + "\n");
console.log(JSON.stringify({complete: true, output, browser: browser.length,
  nodeTiming: nodeTiming.length, nodeMemory: nodeMemory.length,
  largeMemory: largeMemory.length, diagnostics: 4}));
