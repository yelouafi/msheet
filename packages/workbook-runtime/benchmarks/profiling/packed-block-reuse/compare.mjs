import assert from "node:assert/strict";
import {mkdir, writeFile} from "node:fs/promises";
import {resolve} from "node:path";

const [profile] = process.argv.slice(2);
assert(["mixed", "numeric"].includes(profile));
const root = resolve(import.meta.dir, "../../../../.."), output = resolve(root, ".tmp/packed-block-reuse");
await mkdir(output, {recursive: true});
const samples = [], order = ["baseline", "candidate", "candidate", "baseline", "baseline", "candidate"];
const median = values => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)];
let expected;
for (const [index, mode] of order.entries()) {
  if (index) await Bun.sleep(20_000);
  const result = Bun.spawnSync({cmd: ["node", resolve(output, `${mode}.js`), profile, "timing", "100000"],
    cwd: root, stdout: "pipe", stderr: "pipe", timeout: 300_000});
  const stdout = new TextDecoder().decode(result.stdout).trim();
  const stderr = new TextDecoder().decode(result.stderr).trim();
  if (result.exitCode !== 0) throw Error(`${mode} run ${index + 1} failed:\n${stderr}\n${stdout}`);
  const sample = JSON.parse(stdout);
  const signature = JSON.stringify([sample.initialFingerprint, sample.finalFingerprint, sample.rows,
    sample.cols, sample.formulas, sample.heapLimit]);
  expected ??= signature;
  assert.equal(signature, expected, "Paired command result mismatch");
  samples.push({mode, ...sample});
  console.log(JSON.stringify({run: index + 1, mode, profile,
    constructionMs: sample.constructionMs,
    dispersedMs: sample.phases.find(phase => phase.name === "dispersed-edit").ms,
    bulkMs: sample.phases.find(phase => phase.name === "bulk-value-change").ms,
    recalcMs: sample.phases.find(phase => phase.name === "full-recalculation").ms}));
}
await writeFile(resolve(output, `${profile}-timing.jsonl`), samples.map(sample => JSON.stringify(sample)).join("\n") + "\n");
for (const name of ["single-edit", "clustered-edit", "dispersed-edit", "bulk-value-change", "full-recalculation"]) {
  const readings = Object.fromEntries(["baseline", "candidate"].map(mode => [mode,
    samples.filter(sample => sample.mode === mode).map(sample => sample.phases.find(phase => phase.name === name).ms)]));
  console.log(JSON.stringify({profile, phase: name, readings,
    medians: Object.fromEntries(Object.entries(readings).map(([mode, values]) => [mode, median(values)]))}));
}
