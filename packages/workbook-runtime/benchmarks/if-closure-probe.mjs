import assert from "node:assert/strict";
import {resolve} from "node:path";

const root = resolve(import.meta.dir, "../../..");
const source = resolve(root, "packages/workbook-runtime/src/features/calculation.ts");
const entry = resolve(root, "packages/workbook-runtime/benchmarks/if-closure-workload.ts");
const outdir = resolve(root, ".tmp/if-closure-probe");
const original = await Bun.file(source).text();
const marker = "const context = makeContext(location);";
assert.equal(original.split(marker).length, 2, "Calculation probe insertion point changed.");
const injected = original.replace(marker, `${marker}\n          if (globalThis.__ifClosureProbe) return globalThis.__ifClosureProbe(location, context);`);

for (const variant of ["baseline", "closure"]) {
  const result = await Bun.build({entrypoints: [entry], outdir: resolve(outdir, variant), target: "bun",
    naming: "workload.js", plugins: variant === "baseline" ? [] : [{name: "if-closure-probe", setup(build) {
      build.onLoad({filter: /calculation\.ts$/}, async args => ({contents: args.path === source ? injected : await Bun.file(args.path).text(), loader: "ts"}));
    }}]});
  if (!result.success) throw Error(`Failed to build ${variant}: ${result.logs.map(log => log.message).join("; ")}`);
}

const count = Number(process.env.IF_PROBE_COUNT ?? 1000);
const warmups = Number(process.env.IF_PROBE_WARMUPS ?? 2);
const iterations = Number(process.env.IF_PROBE_ITERATIONS ?? 5);
const rounds = Number(process.env.IF_PROBE_ROUNDS ?? 2);
const results = [];
for (const shape of ["stable", "switch"]) for (let round = 0; round < rounds; round++) {
  for (const variant of round % 2 ? ["closure", "baseline"] : ["baseline", "closure"]) {
    const run = Bun.spawnSync([process.execPath, resolve(outdir, variant, "workload.js")], {
      cwd: root, env: {...process.env, IF_PROBE_VARIANT: variant, IF_PROBE_SHAPE: shape,
        IF_PROBE_COUNT: String(count), IF_PROBE_WARMUPS: String(warmups), IF_PROBE_ITERATIONS: String(iterations)},
    });
    if (run.exitCode !== 0) throw Error(`${variant}/${shape} failed: ${run.stderr.toString()}${run.stdout.toString()}`);
    results.push({round, ...JSON.parse(run.stdout.toString())});
  }
}
for (const shape of ["stable", "switch"]) for (let round = 0; round < rounds; round++) {
  const pair = results.filter(result => result.shape === shape && result.round === round);
  assert.equal(pair.length, 2);
  assert.deepEqual(pair[0].traces, pair[1].traces);
}
console.log(JSON.stringify({scope: "public execute in separate Bun processes; benchmark-only source injection; scalar IF shape only; full result, complete dependency and stamp checks outside edit timers", count, warmups, iterations, rounds, results}, null, 2));
