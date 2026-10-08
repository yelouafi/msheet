import {spawnSync} from "node:child_process";
import {fileURLToPath} from "node:url";
import path from "node:path";

const root = fileURLToPath(new URL("../", import.meta.url));
const vitest = path.join(root, "node_modules/vitest/vitest.mjs");
console.info("Display benchmark environment", JSON.stringify({node: process.version, executable: process.execPath}));
const args = process.argv.slice(2);
if (!args.includes("--run")) args.unshift("--run");
// Keep microbenchmarks isolated and use this process's actual Node executable.
// Forward filters and reporting arguments to every owning package.
for (const [workspace, benchmark] of [
  ["session", "display-format"],
  ["formula", "display-format-compiler"],
  ["renderer", "overflow-clip"],
]) {
  const result = spawnSync(process.execPath, [vitest, "bench", `benchmarks/${benchmark}.bench.ts`, ...args], {
    cwd: path.join(root, "packages", workspace), stdio: "inherit",
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
}
