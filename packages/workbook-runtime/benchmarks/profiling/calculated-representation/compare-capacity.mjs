import assert from "node:assert/strict";
import {mkdir, writeFile} from "node:fs/promises";
import {resolve} from "node:path";

const here = import.meta.dir, root = resolve(here, "../../../../..");
const output = resolve(root, ".tmp/calculated-representation");
const rows = Number(process.argv[2] ?? "100000");
assert(Number.isInteger(rows) && rows >= 1000 && rows <= 100000);
const smoke = rows < 100000;
await mkdir(output, {recursive: true});
const run = (cmd, timeout = 600_000) => {
  const result = Bun.spawnSync({cmd, cwd: root, stdout: "pipe", stderr: "pipe", timeout});
  const stdout = new TextDecoder().decode(result.stdout).trim();
  const stderr = new TextDecoder().decode(result.stderr).trim();
  if (result.exitCode !== 0) throw Error(`${cmd.join(" ")} failed (exit ${result.exitCode}):\n${stderr}\n${stdout}`);
  return {value: JSON.parse(stdout), stderr};
};
for (const representation of ["packed", "reference"])
  run([process.execPath, resolve(here, "build.mjs"), representation, "capacity", "plain"]);

function invoke(representation, profile, stage, observation, index) {
  const bundle = resolve(output, `${representation}-capacity-plain.js`);
  const result = run(["node", ...(observation === "memory" ? ["--expose-gc"] : []),
    bundle, profile, stage, String(rows), observation]);
  const stem = `capacity-${representation}-${profile}-${stage}-${observation}-${rows}-${index}`;
  return Promise.all([
    writeFile(resolve(output, `${stem}.json`), JSON.stringify(result.value) + "\n"),
    writeFile(resolve(output, `${stem}.stderr`), result.stderr + "\n"),
  ]).then(() => result.value);
}

for (const profile of ["all-formula", "numeric-heavy"]) {
  const timing = [];
  let expected;
  for (const [index, representation] of ["packed", "reference", "reference", "packed", "packed", "reference"].entries()) {
    if (index && !smoke) await Bun.sleep(20_000);
    const result = await invoke(representation, profile, "operating", "timing", index + 1);
    const semantic = JSON.stringify([result.initialFingerprint, result.finalFingerprint,
      result.cells, result.formulas, result.phases.map(phase => [phase.name, phase.editedCells, phase.affectedFormulas])]);
    expected ??= semantic;
    assert.equal(semantic, expected, `${profile}: calculated results, dependencies or affected counts differ`);
    timing.push(result);
    console.log(JSON.stringify({profile, stage: "timing", representation, index: index + 1,
      constructionMs: result.construction.totalMs, bulkMs: result.phases.find(phase => phase.name === "bulk-value-change").ms}));
  }
  const retained = [];
  for (const representation of ["packed", "reference"]) {
    const result = await invoke(representation, profile, "operating", "memory", 1);
    assert.equal(JSON.stringify([result.initialFingerprint, result.finalFingerprint, result.cells, result.formulas]),
      JSON.stringify([timing[0].initialFingerprint, timing[0].finalFingerprint, timing[0].cells, timing[0].formulas]));
    retained.push(result);
    console.log(JSON.stringify({profile, stage: "retained", representation,
      withHistory: result.withHistory.heapUsed, withoutHistory: result.withoutHistory.heapUsed,
      operatingPeakRss: result.operatingPeakRss}));
  }
  const io = [];
  for (const representation of ["packed", "reference"]) {
    const exported = await invoke(representation, profile, "io-export", "timing", 1);
    const reloaded = await invoke(representation, profile, "io-reload", "timing", 1);
    assert.equal(exported.sourceDigest, reloaded.reopenedDigest);
    io.push({exported, reloaded});
    console.log(JSON.stringify({profile, stage: "io", representation,
      exportPeakRss: exported.exportPeakRss, reloadPeakRss: reloaded.reloadPeakRss,
      compressedBytes: exported.compressedBytes, jsonBytes: exported.jsonBytes}));
  }
  assert.equal(io[0].exported.sourceDigest, io[1].exported.sourceDigest, `${profile}: native documents differ`);
  await writeFile(resolve(output, `capacity-${profile}-${rows}.jsonl`),
    [...timing, ...retained, ...io.flatMap(item => [item.exported, item.reloaded])]
      .map(item => JSON.stringify(item)).join("\n") + "\n");
}
console.log(JSON.stringify({complete: true, rows, output}));
