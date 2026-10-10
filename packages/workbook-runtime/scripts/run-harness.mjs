// Runs the seeded differential command-sequence harness with a wider seed set.
//   npm --workspace @msheet/workbook-runtime run test:harness -- --seeds 200
//   npm --workspace @msheet/workbook-runtime run test:harness -- --seed 17   (replay one seed)
import {spawnSync} from "node:child_process";
import {dirname, resolve} from "node:path";
import {fileURLToPath} from "node:url";

const args = process.argv.slice(2), env = {...process.env};
const value = name => { const i = args.indexOf(name); return i >= 0 ? args[i + 1] : undefined; };
const seeds = value("--seeds"), seed = value("--seed");
if (seed !== undefined) {
  if (!/^\d+$/.test(seed)) { console.error("--seed expects a non-negative integer"); process.exit(2); }
  env.HARNESS_SEED = seed;
} else env.HARNESS_SEEDS = seeds ?? "200";
if (seeds !== undefined && !/^[1-9]\d*$/.test(seeds)) { console.error("--seeds expects a positive integer"); process.exit(2); }

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const result = spawnSync("npx", ["vitest", "run", "src/__tests__/differential-command-sequence.test.ts"], {cwd: root, env, stdio: "inherit"});
process.exit(result.status ?? 1);
